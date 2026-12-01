---
name: swbom-build-and-test
description: >-
  Build, restore dependencies, run unit tests, and package the portable x64 WPF
  application for SwExcelBomChecker on this workstation (no dotnet CLI; uses
  VS 2022 Build Tools MSBuild.exe and vstest.console.exe). Load when creating
  or editing .sln/.csproj files, compiling, running tests, or packaging the
  portable release folder and VBA launcher macro.
---

# Build, Test & Portable Packaging (`SwExcelBomChecker`)

## 1. Expected Solution Layout

Follow [`swexcelbomchecker_antigravity.md`](../../../swexcelbomchecker_antigravity.md) updated by [`4321.md`](../../../4321.md):

```text
SwExcelBomChecker/
├── SwExcelBomChecker.sln
├── README.md                                  # Build + no-admin portable deploy + VBA ribbon setup
├── scripts/
│   └── LaunchSwExcelBomChecker.bas            # VBA macro for SolidWorks 2024 CommandManager
├── src/
│   └── SwExcelBomChecker.App/                 # WinExe (.NET Framework 4.8, x64, WPF)
│       ├── SwExcelBomChecker.App.csproj
│       ├── App.xaml / App.xaml.cs
│       ├── Models/
│       ├── Services/
│       │   ├── SolidWorks/                    # ActiveSolidWorksConnector, ISwAssemblyReader, SwAssemblyReader
│       │   ├── Excel/                         # IExcelReader, ExcelInstanceEnumerator, ActiveExcelReader
│       │   ├── Comparison/                    # StringNormalizer, BomComparisonEngine
│       │   ├── Export/                        # CsvReportExporter
│       │   └── SettingsService.cs
│       ├── UI/                                # MainWindow, WorkbookPickerWindow, ViewModels/
│       └── Resources/Icons/
└── tests/
    └── SwExcelBomChecker.Tests/               # Unit tests runnable without SolidWorks/Excel
```

Do **not** create `SwAddIn.cs`, `register_addin.bat`, `unregister_addin.bat`, or reference `SolidWorks.Interop.swpublished.dll` (superseded by `4321.md`).

---

## 2. Project Configuration Constraints (`.csproj`)

1. **Tooling reality**:
   - `dotnet` CLI and `Microsoft.NET.Sdk` are **not** installed on this machine.
   - Use **classic MSBuild `.csproj`** format (`ToolsVersion="15.0"`, importing `Microsoft.CSharp.targets` and `Microsoft.WinFx.targets` via `$(MSBuildToolsPath)`), or verify any restore/build path works directly with VS 2022 Build Tools `MSBuild.exe`.
2. **Mandatory App settings**:
   - `<OutputType>WinExe</OutputType>`
   - `<TargetFrameworkVersion>v4.8</TargetFrameworkVersion>`
   - `<PlatformTarget>x64</PlatformTarget>` (and matching `x64` / `Any CPU` solution configurations so `SwExcelBomChecker.App` compiles strictly as 64-bit).
   - `<AssemblyName>SwExcelBomChecker</AssemblyName>` (produces `SwExcelBomChecker.exe`).
3. **SolidWorks Interop references**:
   - Reference `SolidWorks.Interop.sldworks.dll` and `SolidWorks.Interop.swconst.dll` with `HintPath` `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\...`.
   - Set `<Private>True</Private>` if copying interops locally for portability, or verify `EmbedInteropTypes` vs runtime availability on target machines without SW API GAC registration (test running `SwExcelBomChecker.exe` from a standalone folder).
4. **Targeting Pack (`v4.8`) note**:
   - `C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8` is not pre-installed in Program Files on this host.
   - Either restore/reference `Microsoft.NETFramework.ReferenceAssemblies.net48` (or inspect `FrameworkPathOverride` against `C:\Windows\Microsoft.NET\Framework64\v4.0.30319`) and verify a zero-warning, zero-error build with `MSBuild.exe`.

---

## 3. Build & Test Commands (Verified Paths)

Use VS 2022 Build Tools directly from PowerShell:

```powershell
$msbuild = "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\amd64\MSBuild.exe"
$vstest  = "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\Common7\IDE\Extensions\TestPlatform\vstest.console.exe"
```

1. **Restore & Build**:
   ```powershell
   & $msbuild SwExcelBomChecker.sln /p:Configuration=Release /p:Platform=x64 /m
   ```
   *(If using `PackageReference` or `packages.config`, ensure NuGet restore succeeds first — e.g. `/t:Restore` or downloaded `nuget.exe` — before running the build.)*
2. **Run Unit Tests**:
   ```powershell
   & $vstest tests\SwExcelBomChecker.Tests\bin\x64\Release\SwExcelBomChecker.Tests.dll /Platform:x64
   ```
   *(Adjust output path if the test project targets `AnyCPU` or `bin\Release`.)*
3. **Verify Portable Output**:
   - Confirm `SwExcelBomChecker.exe` and all required runtime DLLs exist in the output folder and launch cleanly without admin privileges.
   - Verify `scripts/LaunchSwExcelBomChecker.bas` matches [`4321.md`](../../../4321.md) and `README.md` documents the `Release | x64` portable copy + SolidWorks macro button setup.
