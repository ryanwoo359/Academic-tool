@echo off
REM Build the "UCSF Tool" installer on Windows.
REM Needs: Node.js and Rust (https://rustup.rs).
REM Usage (from the project folder):  scripts\build_windows.bat
setlocal
cd /d "%~dp0\.."

call npm install --no-audit --no-fund || goto :error

echo Testing...
call npm run test:ui || goto :error
pushd src-tauri
cargo test --quiet || (popd & goto :error)
popd

echo Building the desktop app...
REM builds the screens first (npm run build:ui)
call npx tauri build --bundles nsis || goto :error

echo Checking the built app...
start "" /wait "src-tauri\target\release\ucsf-tool.exe" --self-test
if errorlevel 1 goto :error

if not exist dist mkdir dist
copy /y "src-tauri\target\release\bundle\nsis\*-setup.exe" "dist\UCSF-Tool-setup.exe" >nul || goto :error
echo.
echo Built: dist\UCSF-Tool-setup.exe
exit /b 0

:error
echo Build failed.
exit /b 1
