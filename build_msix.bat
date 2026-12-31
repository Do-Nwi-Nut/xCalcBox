@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [1/3] PyInstaller --onedir 빌드...
python -m PyInstaller xCalcbox.spec --clean --noconfirm
if errorlevel 1 exit /b 1

echo [2/3] MSIX 스테이징 폴더 준비...
if exist "msix\pkg" rmdir /s /q "msix\pkg"
mkdir "msix\pkg"
xcopy /e /i /y "dist\xCalcbox" "msix\pkg\xCalcbox" > nul
xcopy /e /i /y "msix\Assets" "msix\pkg\Assets" > nul
copy /y "msix\AppxManifest.xml" "msix\pkg\AppxManifest.xml" > nul

echo [3/3] makeappx.exe로 .msix 패키징...
"C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64\makeappx.exe" pack /d "msix\pkg" /p "dist\xCalcbox_1.0.0.0_x64.msix" /o
if errorlevel 1 exit /b 1

echo 완료: dist\xCalcbox_1.0.0.0_x64.msix
