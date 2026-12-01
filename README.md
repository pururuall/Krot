# Krot (`SwExcelBomChecker`) `v1.0.0`

<p align="center">
  <img src="design/krot-banner.jpg" alt="Krot — выезжающая панель сверки SolidWorks 2024 и Excel" width="70%">
</p>

Портативная боковая «пилюля» для **Windows 10/11 (x64)**, которая работает без прав администратора поверх **SolidWorks 2024** и **Microsoft Excel**: отслеживает открытые процессы, выезжает при наведении на край выбранного монитора и в один клик сверяет состав 3D-сборки со спецификацией Excel.

Стек: **C# + WPF (.NET Framework 4.8, x64)** (Out-of-Process SolidWorks API, Multi-Instance Excel COM через `EXCEL7` + `UsedRange.Value2`, Win32-монитор статуса без COM-блокировок, системный трей `NotifyIcon` и автообновление через GitHub Releases). Локальные настройки хранятся в `%APPDATA%\SwExcelBomChecker\settings.json`.

Репозиторий: [`pururuall/Krot`](https://github.com/pururuall/Krot).

---

## Возможности v1.0.0

- **Автоскрытие и выезжающая боковая панель (`EdgeDockWindow`).** Пилюля прячется за край выбранного монитора и плавно выезжает при наведении на кромку; в настройках выбирается **монитор**, **левый или правый край**, **высота (10–90%)** и **цвет пилюли** (палитра или свой RGB-цвет с автоконтрастом текста).
- **Индикаторы без нагрузки на COM.** Стопка зелёных шариков показывает число открытых окон Excel (пропорционально), красный/серый шарик — активность SolidWorks. Статусы обновляются через Win32 API без обращения к COM.
- **Сверка сборки и таблиц Excel.** Поиск всех видимых книг across всех процессов `EXCEL.EXE`, выбор книги/листа при 2+ открытых файлах, чтение вычисленных значений `UsedRange.Value2` (включая формулы склейки в столбце `A`), игнорирование справочного столбца `B`, агрегация дублей, обработка `#ЗНАЧ!` и погонажа `м`, нормализация кириллицы/латиницы (`А/A`, `Х/X` и др.).
- **Чистое окно результатов (`ResultsWindow`) и 3D-выделение.** После сверки открывается отдельная цветовая таблица со статусами-бейджами, поиском, экспортом в CSV (UTF-8 с BOM) и выделением деталей в 3D-окне SolidWorks по двойному клику.
- **Настройки в трее и автообновление.** Меню настроек открывается из «Показать скрытые значки» и проверяет новые релизы на GitHub автоматически.

---

## Сборка и тесты (`Release | x64`)

```powershell
$msbuild = "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\amd64\MSBuild.exe"
$vstest  = "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\Common7\IDE\Extensions\TestPlatform\vstest.console.exe"

& $msbuild SwExcelBomChecker.sln /t:Restore /p:Configuration=Release /p:Platform=x64
& $msbuild SwExcelBomChecker.sln /p:Configuration=Release /p:Platform=x64 /m
& $vstest tests\SwExcelBomChecker.Tests\bin\x64\Release\SwExcelBomChecker.Tests.dll /Platform:x64
```

Готовый портативный выпуск собирается в `src\SwExcelBomChecker.App\bin\x64\Release\`.
Также поддерживается запуск с кнопки на ленте SolidWorks 2024 через макрос [`scripts/LaunchSwExcelBomChecker.bas`](scripts/LaunchSwExcelBomChecker.bas).
