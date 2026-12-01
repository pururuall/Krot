# AGENTS.md — SwExcelBomChecker

Portable **x64 WPF desktop application (`.exe`, .NET Framework 4.8)** that compares an active **SolidWorks 2024** assembly BOM against an **already-open Microsoft Excel** workbook (across one or multiple `EXCEL.EXE` processes), launched from the SolidWorks ribbon via a VBA macro without administrator rights.

---

## 1. Specification Precedence & Workspace Map

Multiple design documents exist in the repository root. Follow this strict override order (newest architectural decisions take precedence):

| Priority | File | Role & Scope |
| :--- | :--- | :--- |
| **1 (Highest)** | [`4321.md`](4321.md) | **Architecture pivot**: replaces COM Add-in DLL (`RegAsm`, `SwAddIn.cs`, `swpublished.dll`) with a portable WPF `.exe`, out-of-process `Marshal.GetActiveObject`, Single-Instance Mutex, `SwAssemblyReader` metadata cache, and `scripts/LaunchSwExcelBomChecker.bas`. |
| **2** | [`1234.md`](1234.md) | **COM & traversal constraints**: Excel Two-Dot Rule + `GC.Collect()`, `ChildComponentDisplayInBOM` without double-counting, `IsEnvelope()`, `Lightweight` fallback, virtual `^` suffix stripping. *(Ignore its `RegAsm` and `no App.xaml / ElementHost` sections—superseded by `4321.md`.)* |
| **3** | [`swexcelbomchecker_antigravity.md`](swexcelbomchecker_antigravity.md) | **Core functional spec**: directory layout, Excel column rules (`A`/`H`/`I`/`J`, never compare by `B`), formula handling, `StringNormalizer`, `BomComparisonEngine`, WPF UI, CSV export, unit tests. |
| **4 (QA)** | [`swexcelbomchecker.md`](swexcelbomchecker.md) | **Verification checklist**: end-to-end test scenarios. *(Replace section 1 RegAsm/Add-in checks with portable `.exe` + VBA macro launch checks from `4321.md`.)* |
| *(Duplicate)* | `gemini-code-1796140937387.md` | Byte-identical copy of `swexcelbomchecker_antigravity.md` — no need to read separately. |
| *(Asset)* | `Gemini_Generated_Image_ta2a3ita2a3ita2a.jpg` | Reference image asset in root — inspect before modifying or overwriting. |

---

## 2. Verified Environment & Available Tools

Do **not** assume `dotnet` CLI is available — verify before choosing build syntax or commands:

- **`dotnet` CLI / .NET SDK (`Microsoft.NET.Sdk`)**: **Not installed** on this workstation.
- **MSBuild (VS 2022 Build Tools 17.14.60, x64)**:
  `C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\amd64\MSBuild.exe`
- **Test runner (`vstest.console.exe`)**:
  `C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\Common7\IDE\Extensions\TestPlatform\vstest.console.exe`
- **.NET Framework 4.8 Runtime & WPF assemblies**: Installed (`Release 534296` / `C:\Windows\Microsoft.NET\Framework64\v4.0.30319`). Note: `C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\` has no local `v4.8` targeting pack — handle via NuGet `Microsoft.NETFramework.ReferenceAssemblies.net48` or explicit MSBuild/framework path configuration (see [`swbom-build-and-test`](.agents/skills/swbom-build-and-test/SKILL.md)).
- **SolidWorks 2024 API Interops**:
  `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll` and `SolidWorks.Interop.swconst.dll` (`SLDWORKS.exe` installed).
- **Microsoft Excel**: `C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE`
- **VCS & Shell**: `git` (`C:\Program Files\Git\cmd\git.exe`), PowerShell.

---

## 3. Non-Negotiable Architecture & Coding Rules

1. **Pure testable core**: Keep `StringNormalizer`, `ExcelValueParser`, `BomComparisonEngine`, `CsvReportExporter`, models, and settings decoupled from SolidWorks/Excel COM behind `ISwAssemblyReader` and `IExcelReader` so unit tests run completely offline without SW or Excel.
2. **No admin rights required**: Output a self-contained portable `Release | x64` folder (`SwExcelBomChecker.exe` + dependencies) and `scripts/LaunchSwExcelBomChecker.bas`. Never write to `HKLM` or require `RegAsm`.
3. **Out-of-process COM discipline**:
   - **SolidWorks**: Connect via `Marshal.GetActiveObject("SldWorks.Application")`; cache component metadata per traversal pass (`SwAssemblyReader`); run SW API calls on an STA thread with `Cursors.Wait`; release COM refs on exit without calling `ExitApp()`.
   - **Excel**: Enumerate all visible workbooks across all `EXCEL.EXE` instances (`EXCEL7` / ROT); read sheets in one bulk `(object[,])usedRange.Value2` call; obey the **Two-Dot Rule** and release every intermediate COM object in `finally`, followed by `GC.Collect(); GC.WaitForPendingFinalizers();`. Never modify, save, close, or `Quit()` user workbooks.
4. **Comparison contract**: Match strictly on normalized Excel **Column A** (`Обозначение`), filter by **Column H** (`Тип связи`), sum **Column I** (`Кол-во`), and report **Column J** (`ЕИ`). **Column B** (`Наименование`) is display-only reference text and must never affect matching.
5. **User-facing language & errors**: All UI text, status warnings, CSV headers, and COM/runtime error messages must be clear, actionable Russian.

---

## 4. Specialized Guides (Load on Demand)

Read the relevant workspace skill before implementing or verifying its subsystem:

- **Building, `.csproj` setup, NuGet, running tests, packaging portable `.exe`**:
  [`.agents/skills/swbom-build-and-test/SKILL.md`](.agents/skills/swbom-build-and-test/SKILL.md)
- **SolidWorks 2024 traversal, out-of-process COM caching, Single-Instance Mutex, Excel multi-process COM & leak prevention**:
  [`.agents/skills/swbom-com-interop/SKILL.md`](.agents/skills/swbom-com-interop/SKILL.md)
- **Column mapping, formula/error parsing, `StringNormalizer`, comparison engine, WPF UI, CSV export, unit tests & QA**:
  [`.agents/skills/swbom-domain-and-qa/SKILL.md`](.agents/skills/swbom-domain-and-qa/SKILL.md)
