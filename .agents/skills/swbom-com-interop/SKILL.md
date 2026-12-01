---
name: swbom-com-interop
description: >-
  SolidWorks 2024 out-of-process COM automation and multi-instance Excel COM
  Interop rules for SwExcelBomChecker. Load when implementing or modifying
  ActiveSolidWorksConnector, SwAssemblyReader, Single-Instance window activation,
  ExcelInstanceEnumerator, ActiveExcelReader, or 3D component selection.
---

# SolidWorks 2024 & Excel COM Interop Rules

Follow every constraint below from [`1234.md`](../../../1234.md) and [`4321.md`](../../../4321.md).

---

## 1. SolidWorks 2024 Out-of-Process COM (`ActiveSolidWorksConnector` & App Lifecycle)

1. **Single-Instance Startup**:
   - Guard startup in `App.xaml.cs` with a named `Mutex`.
   - If another instance of `SwExcelBomChecker.exe` is already running, locate its window (`FindWindow` / process `MainWindowHandle`) and bring it to foreground (`ShowWindow(SW_RESTORE)` + `SetForegroundWindow`), then exit the second process immediately.
2. **Connection (`ActiveSolidWorksConnector`)**:
   - Connect to the running SolidWorks process via `Marshal.GetActiveObject("SldWorks.Application")` cast to `ISldWorks`.
   - Handle COM errors with clear Russian messages:
     - `MK_E_UNAVAILABLE` (`0x800401E3`) / not running -> *«SolidWorks 2024 не запущен. Откройте сборку в SolidWorks и нажмите "Обновить"»*.
     - Access denied / UAC elevation mismatch (`E_ACCESSDENIED` `0x80070005`) -> *«Не удалось подключиться к SolidWorks. Убедитесь, что SolidWorks и программа сверки запущены от одного пользователя (без прав администратора)»*.
     - No active document or `GetType() != (int)swDocumentTypes_e.swDocASSEMBLY` -> *«В SolidWorks не открыта сборка»*.
   - Provide a **«Обновить»** button in `MainWindow` to reconnect / re-read the active assembly, and a **«Поверх всех окон»** (`Topmost`, default `true`) toggle.
3. **STA Threading & Cleanup**:
   - Run all SolidWorks COM calls (reading assembly, 3D selection) on the WPF STA UI thread while showing `Cursors.Wait`. Keep `Task.Run(...)` away from SolidWorks COM calls to avoid cross-thread COM marshaling instability.
   - On exit (`MainWindow.Closed` / `Application.Exit`), release the `ISldWorks` RCW via `Marshal.ReleaseComObject`. **Never** call `ExitApp()`.

---

## 2. `SwAssemblyReader` Traversal & Out-of-Process Caching

1. **Per-Pass Metadata Cache (Mandatory for Out-of-Process Performance)**:
   - Create a local `Dictionary<string, ComponentMetadata>` per assembly read pass.
   - Key: `"{PathName.ToLowerInvariant()}|{ReferencedConfiguration}"`. For virtual components (`comp.IsVirtual == true`), key by `comp.Name2` with the trailing instance index (`-<number>`) stripped.
   - Cache `ComponentMetadata`: resolved comparison key, resolved `ItemCategory`, and subassembly `BomChildrenOption`.
   - Each unique part/subassembly configuration reads `IModelDoc2` and custom properties **once** per pass; duplicate instances (e.g., 250 identical screws) resolve from the dictionary.
2. **Tree Traversal (`IConfiguration.GetRootComponent3(true)` -> recursive `GetChildren()`)**:
   - Skip suppressed components (`comp.IsSuppressed()`).
   - Skip envelope components (`comp.IsEnvelope()`).
   - Skip `comp.ExcludeFromBOM == true` when the `Учитывать ExcludeFromBOM` option is enabled (default `true`).
   - Support depth option: all levels (default) vs. top-level only.
3. **`ChildComponentDisplayInBOM` (`BomChildrenOption`) without Double Counting**:
   - Read `ChildComponentDisplayInBOM` on the subassembly's active/referenced configuration (`comp.ReferencedConfiguration`):
     - `swChildComponentInBOMOption_Show`: include the subassembly itself (if Assembly filter is enabled) **and** recurse into its children.
     - `swChildComponentInBOMOption_Hide`: include the subassembly as a single item and **do not** recurse into its children.
     - `swChildComponentInBOMOption_Promote`: skip the subassembly itself and recurse into its children.
   - `GetChildren()` already yields every physical component occurrence individually — **never** multiply child counts by parent subassembly count.
4. **Lightweight & Virtual Components**:
   - **Lightweight**: `comp.GetModelDoc2()` can return `null` on active lightweight components (`swComponentLightweight` / `swComponentFullyLightweight`). Guard against `NullReferenceException`: fall back to `comp.GetPathName()` for the key/category and record a status warning (*«В сборке есть сокращённые компоненты — свойства могут быть не прочитаны»*).
   - **Virtual (`comp.IsVirtual`)**: strip the `^AssemblyName` suffix when deriving filename-based keys.
5. **Key & Category Resolution**:
   - Key cascade (configurable): active configuration custom properties -> file custom properties in priority order (`Наименование`, `Обозначение`, `Description`, `PartNo`), then filename without extension (or configuration name if configured). Include a direct "Filename without extension" override toggle.
   - Category cascade: custom property (`Раздел`, `Тип связи`, `Категория`, `VGB_Plan_Group`, configurable) -> fallback by `.SLDASM` (`Assembly`), `IsToolboxPart` or path keywords (`Toolbox`, `Комплектующие`, `Крепеж`, `DIN`, `ISO` -> `Purchased`), else `.SLDPRT` (`Detail`).
   - Store `Name2` / component identifiers per grouped `BomItem` to support selecting all 3D instances on double-click / button click.

---

## 3. Multi-Instance Excel COM Interop (`ExcelInstanceEnumerator` & `ActiveExcelReader`)

1. **Discovering All Open Workbooks**:
   - Never rely solely on `Marshal.GetActiveObject("Excel.Application")` (misses separate `excel.exe /x` processes).
   - Enumerate all running Excel windows (`EXCEL7` via WinAPI `EnumWindows`/`EnumChildWindows` + `AccessibleObjectFromWindow` with `OBJID_NATIVEOM`) and/or `IRunningObjectTable` using late-binding (`dynamic`) so it is Office-version independent.
   - Filter out `PERSONAL.XLSB`, add-ins (`.xlam`, `.xla`, `IsAddin == true`), and workbooks with zero visible windows. Deduplicate workbooks that have multiple view windows open.
2. **Workbook Picker Rules**:
   - `0` open visible workbooks -> show Russian prompt and abort cleanly.
   - `1` open visible workbook -> compare immediately using its active sheet.
   - `2+` open visible workbooks -> open modal `WorkbookPickerWindow` (`Owner = MainWindow`), showing filename, active sheet, folder/path, sheet dropdown, double-click confirm, Refresh, Cancel, and remembering the last selected workbook in-session.
3. **Reading Sheet Data**:
   - Read in a single COM call: `object[,] values = (object[,])usedRange.Value2;` (never read cell-by-cell, never read `.Formula` / `.FormulaLocal`).
   - Inspect calculation mode (`xlCalculationManual`); if manual, surface a non-blocking status warning without altering user Excel settings.
   - Catch `COMException` for `RPC_E_CALL_REJECTED` (`0x80010001`) when the user is actively editing a cell and prompt them in Russian to exit cell edit mode.
4. **Two-Dot Rule & COM Lifetime (Prevent Hanging `EXCEL.EXE`)**:
   - Store **every** intermediate COM reference (`app`, `workbooks`, `workbook`, `windows`, `sheets`, `sheet`, `usedRange`, etc.) in its own local variable — zero chained calls like `wb.Sheets[1].UsedRange.Value2`.
   - Release all local COM objects in reverse creation order inside `finally` (`if (obj != null && Marshal.IsComObject(obj)) Marshal.ReleaseComObject(obj);`).
   - Run the COM-touching method in a dedicated helper and immediately call `GC.Collect(); GC.WaitForPendingFinalizers();` right after returning to the caller.
   - **Never** modify, save, close user workbooks, or call `excelApp.Quit()`.
