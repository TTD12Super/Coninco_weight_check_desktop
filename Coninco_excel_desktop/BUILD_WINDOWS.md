# Build Windows installer

This repository builds a 64-bit Windows desktop application with a Tauri UI
and a bundled Python engine. The end user receives one installer and does not
need Python, Node.js, Rust, pandas, openpyxl, xlrd or Visual Studio installed.

The build keeps every application feature, but produces only one NSIS
installer. It does not embed the large offline WebView2 package; a small
WebView2 bootstrapper installs WebView2 only when the target machine is
missing it.

## Requirements for the build machine

Use Windows 10 or Windows 11 64-bit with Internet access for the first build.
Install:

- Python 3.12
- Node.js 24 LTS
- Rust stable MSVC
- Visual Studio Build Tools with **Desktop development with C++** and Windows SDK
- WebView2 Runtime, optional because the installer can bootstrap it

Verify the tools in a new PowerShell window:

```powershell
python --version
node --version
npm --version
rustc --version
cargo --version
```

## Build locally on Windows

Clone the repository and run PowerShell from the repository root:

```powershell
cd C:\Projects\Coninco_weight_check_desktop
Set-ExecutionPolicy -Scope Process Bypass
cd desktop-app
npm ci
& .\scripts\build-engine.ps1
```

The script creates `python-engine\.venv`, installs the Python build
dependencies, and creates the bundled sidecar:

```text
desktop-app\src-tauri\engine\excel-auditor-engine.exe
```

Verify that the sidecar exists:

```powershell
Test-Path .\src-tauri\engine\excel-auditor-engine.exe
```

Run the Python tests before packaging:

```powershell
$env:PYTHONPATH = "..\python-engine\src"
& "..\python-engine\.venv\Scripts\python.exe" -m unittest discover `
  -s ..\python-engine\tests -p "test_*.py" -v
```

Run the desktop app during development:

```powershell
npm run tauri:dev
```

Test the complete workflow:

1. Select a formula reference workbook and its worksheet.
2. Select a contractor `.xls` or `.xlsx` workbook and its worksheet.
3. Press **RUN AUDIT**.
4. Open **Archive → VIEW COMPARISON**.
5. Download the processed workbook and check the inserted K/S/SCC/STA columns.
6. Open the downloaded workbook in Excel to inspect comments on mismatched cells.

Create the lightweight Windows installer:

```powershell
npm run tauri:build -- --bundles nsis
```

The installer is created at:

```text
desktop-app\src-tauri\target\release\bundle\nsis\
```

The file normally has this name:

```text
CONINCO Excel Auditor_0.2.0_x64-setup.exe
```

This NSIS file is the only file needed by an end user. The installer includes
the React/Tauri desktop UI, the Python engine, workbook readers, formula
catalog workflow, AST comparison, Excel export, comments, archive and SQLite
storage.

## Build from GitHub Actions

The workflow is `.github/workflows/build-windows.yml`.

- A push to `main` starts the workflow automatically.
- It can also be started from **GitHub → Actions → Build Windows desktop → Run workflow**.
- The workflow uses Node.js 24, builds the Python sidecar, runs the Python tests,
  creates only the NSIS installer, and uploads it as the artifact
  `coninco-excel-auditor-windows`.

To download it:

1. Open the completed workflow run.
2. Scroll to **Artifacts**.
3. Download `coninco-excel-auditor-windows.zip`.
4. Extract it and run the `*-setup.exe` file.

## Why the package is smaller

The Python engine is required for the workbook and formula features, so it is
still bundled. The size reduction comes from two safe packaging choices:

- only the NSIS installer is built and uploaded; the duplicate MSI is skipped;
- the WebView2 bootstrapper is embedded instead of the approximately 127 MB
  offline WebView2 installer.

If a target computer has no WebView2, the first installation needs Internet
access. Windows 10 and Windows 11 machines commonly already have WebView2.

## Common problems

### `excel-auditor-engine.exe` is missing

Run the engine build again from `desktop-app`:

```powershell
& .\scripts\build-engine.ps1
Test-Path .\src-tauri\engine\excel-auditor-engine.exe
```

### `npm` or `python` is not recognized

Install Node.js or Python, enable **Add Python to PATH** during Python setup,
then open a new PowerShell window.

### Linker or MSVC error

Open Visual Studio Installer and add **Desktop development with C++** plus the
Windows SDK.

### WebView2 error after installation

Connect the machine to the Internet and run the installer again. If the
machine must work completely offline, it needs a separate offline WebView2
deployment; that option increases the installer size substantially.

### GitHub artifact is still large

Confirm the workflow is using `npm run tauri:build -- --bundles nsis` and that
`tauri.conf.json` contains `embedBootstrapper`, not `offlineInstaller`.
