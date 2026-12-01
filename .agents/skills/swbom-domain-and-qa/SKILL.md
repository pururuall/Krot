---
name: swbom-domain-and-qa
description: >-
  BOM column contract, Excel formula/COM-error parsing, StringNormalizer,
  BomComparisonEngine, WPF UI views/ViewModels, CSV export, unit tests, and QA
  verification for SwExcelBomChecker. Load when implementing or testing domain
  models, Excel value parsing, normalization, comparison logic, WPF UI, CSV
  export, or running the verification checklist.
---

# Domain Logic, WPF UI & QA (`SwExcelBomChecker`)

Full behavioral details live in [`swexcelbomchecker_antigravity.md`](../../../swexcelbomchecker_antigravity.md) (sections 4, 6, 7, 8) and [`swexcelbomchecker.md`](../../../swexcelbomchecker.md).

---

## 1. Excel Sheet Mapping & Parsing Rules

- **Header detection**: Auto-detect header row (`Обозначение` in col `A` or `Тип связи` in col `H`), with manual start-row override in settings.
- **Column contract** (columns configurable in settings, defaults below):
  - **Column `A` (`Обозначение`)**: **Sole comparison key**. Read strictly `Value2`:
    - Numeric `double` -> `((double)val).ToString("0.###############", CultureInfo.CurrentCulture)` (no scientific notation).
    - COM error (`val is int err && err <= -2146826200`) -> skip key and log row number warning in status bar/log.
    - Empty/whitespace -> skip row.
  - **Column `B` (`Наименование`)**: Reference display column **only** — must **never** participate in matching or affect `ComparisonStatus`.
  - **Column `H` (`Тип связи`)**: Case-insensitive `.Trim().ToLowerInvariant()` mapped to `ItemCategory` via configurable keyword dictionary (`деталь` -> `Detail`; `комплектующие`/`комплектующее`/`прочие изделия`/`стандартные изделия` -> `Purchased`; `сборочная единица`/`сборка`/`сб. единица`/`узел` -> `Assembly`).
  - **Column `I` (`Кол-во в спецификации`)**: Positive int/decimal quantity. If COM error (`#ЗНАЧ!`, etc.) or invalid/empty, do **not** throw: set `HasQuantityError = true`, store error detail, and keep the item for name-only matching.
  - **Column `J` (`ЕИ`)**: Unit of measure (`шт`, `м`, etc.). Flag `м` (погонаж) in comment and status.
- **Duplicate aggregation**:
  - Group filtered Excel rows by normalized Column `A` key.
  - Sum valid numeric Column `I` values.
  - If any row in the group has `HasQuantityError`, mark the grouped `BomItem` with `HasQuantityError = true` and state in comment how many rows were valid vs. errored.

---

## 2. Normalization & Comparison (`StringNormalizer`, `BomComparisonEngine`)

1. **`StringNormalizer`**:
   - Replace `\u00A0`, `\t`, `\r`, `\n` with `' '`, collapse repeated spaces to one, `Trim()`.
   - Normalize `ё` -> `е`.
   - Apply case-folding when "Игнорировать регистр" is enabled (default `true`).
   - When "Унифицировать кириллицу/латиницу" is enabled (default `true`), map visually identical characters (`А/A`, `В/B`, `С/C`, `Е/E`, `К/K`, `М/M`, `Н/H`, `О/O`, `Р/P`, `Т/T`, `Х/X`) consistently.
2. **Comparison Statuses (`ComparisonStatus`)**:
   - `Match` (Green): in both SW and Excel, quantities equal (or "Сверять только наименование" mode enabled).
   - `QuantityMismatch` (Orange/Yellow): in both SW and Excel, quantities differ (`SW`, `Excel`, `Разница`).
   - `NameMatchQuantityWarning` (Blue): key matched, but Excel had `#ЗНАЧ!` / quantity error or `ЕИ = м`.
   - `MissingInExcel` (Red): in SW assembly only.
   - `MissingInSolidWorks` (Purple): in Excel sheet only.
3. **Category Filtering & Mismatch Tolerance**:
   - Checkbox filters (`Деталь`, `Сборочная единица`, `Комплектующее`) exclude unchecked categories.
   - When "Игнорировать расхождение категорий при совпадении ключа" is enabled (default `true`), match identical keys across enabled categories (e.g. `Detail` vs `Purchased`) and note the category discrepancy in `Comment`.

---

## 3. WPF UI, Settings & CSV Export

- **Entry & Theme**: Standard `App.xaml` + `App.xaml.cs` (`WinExe` per `4321.md`); keep shared brushes/styles/converters clean and readable for dark/high-contrast engineering UI.
- **`MainWindow`**:
  - Top bar: active SW assembly + configuration, active Excel workbook + sheet, **«Обновить»** button, **«Поверх всех окон»** (`Topmost`) toggle.
  - Filter & action bar: 3 category checkboxes (`Деталь`, `Сборочная единица`, `Комплектующее`), `Сверять только наименование`, large **«Запустить сверку»** button, collapsible `Expander` for persisted settings (`%AppData%\SwExcelBomChecker\settings.json`).
  - Summary badges (`Все`, `Совпало`, `Расхождение кол-ва`, `Только по имени`, `Только в SW`, `Только в Excel`) acting as one-click table filters + search box.
  - `DataGrid` color-coded by status; double-click or **«Выделить в SW»** selects all 3D occurrences in SolidWorks.
  - Bottom bar: **«Экспорт отчёта (CSV)»** (UTF-8 with BOM + `;` delimiter for Russian Excel compatibility) + status bar (timestamp, workbook/sheet, warnings).
- **`WorkbookPickerWindow`**: Modal (`Owner = MainWindow`), columns `Имя файла`, `Активный лист`, `Папка / путь`, sheet `ComboBox`, **«Выбрать и сверить»** (`IsDefault`), **«Обновить список»**, **«Отмена»** (`IsCancel`), double-click confirm.

---

## 4. Unit Tests & QA Verification

- **Unit Tests (`SwExcelBomChecker.Tests`)** must run without SolidWorks or Excel and cover:
  1. `StringNormalizer` (double spaces, `\u00A0`, newlines, case, `ё/е`, Cyrillic/Latin homoglyphs).
  2. `ExcelValueParser` (formula string cleanup, empty formula result `""`, numeric `double`, Excel COM error codes `-2146826273`, `-2146826246`, etc.).
  3. Excel duplicate aggregation (e.g., `12 + 6 + 8 = 26`).
  4. `#ЗНАЧ!` in quantity column and `ЕИ = м` -> `NameMatchQuantityWarning`.
  5. Category checkboxes (`Detail`, `Assembly`, `Purchased`) solo and combined + complete invariance to Column `B` changes.
  6. All 5 `ComparisonStatus` values, category mismatch comment behavior, and "Names only" mode.
- **Manual/Live QA**: Walk through [`swexcelbomchecker.md`](../../../swexcelbomchecker.md) sections 2–5 after builds, adapting section 1 from Add-in/RegAsm to portable `.exe` + `scripts/LaunchSwExcelBomChecker.bas` (`4321.md`), and explicitly checking Task Manager to confirm zero leaked `EXCEL.EXE` background processes.
