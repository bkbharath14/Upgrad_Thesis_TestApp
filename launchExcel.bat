@echo off
REM This batch file first attempts to launch Microsoft Excel if it's not running,
REM and then calls a function from a compiled VB.NET assembly to interact with it.

setlocal

REM ======================================================================
REM === SECTION 1: LAUNCH EXCEL (OPTIONAL) ===
REM ======================================================================
REM This part is for convenience. It's recommended to have Excel open manually
REM to ensure the program can find the correct active instance.
REM Check if Excel is typically installed in the default Program Files (x86) directory.
REM This path might vary depending on the Excel version and installation.
set "EXCEL_PATH=C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE"
set "EXCEL_PROCESS=EXCEL.EXE"

REM Use 'tasklist' to check if Excel is already running.
tasklist /nh /fi "imagename eq %EXCEL_PROCESS%" | findstr /i "%EXCEL_PROCESS%" >nul
if not errorlevel 1 (
    echo Excel is already running. Skipping launch.
) else (
    echo Excel is not running. Attempting to launch it...
    start "" "%EXCEL_PATH%"
    echo Waiting 5 seconds for Excel to open...
    timeout /t 5 >nul
)

echo.
REM ======================================================================
REM === SECTION 2: EXECUTE VB.NET CODE VIA POWERSHELL ===
REM ======================================================================
REM This section uses PowerShell to load your compiled VB.NET DLL and execute the function.
REM
REM FIX: The original GetType call was incorrect. The correct class name is "TestForThesis.TestExcelWorkBook"
REM because the project name acts as a default namespace.

set "DLL_PATH=C:\Users\BQ0046\source\repos\TestForThesis\TestForThesis\bin\Debug\TestForThesis.dll"

echo Loading and executing VB.NET function...
C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ^
    "$dllPath = '%DLL_PATH%';" ^
    "if (-not (Test-Path $dllPath)) { Write-Host 'Error: Assembly not found at '$dllPath; exit; };" ^
    "$assembly = [System.Reflection.Assembly]::LoadFile($dllPath);" ^
    "$excelType = $assembly.GetType('TestForThesis.TestExcelWorkBook');" ^
    "if (-not $excelType) { Write-Host 'Error: Type TestForThesis.TestExcelWorkBook not found in assembly.'; exit; };" ^
    "$instance = [System.Activator]::CreateInstance($excelType);" ^
    "$result = $instance.TestingXLWB();" ^
    "Write-Host 'Result from VB.NET function: '$result;"

echo.
echo Script finished.
endlocal
pause
