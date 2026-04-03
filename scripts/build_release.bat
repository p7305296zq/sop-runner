@echo off
setlocal

REM 1) 先安装依赖
REM pip install -r requirements.txt
REM pip install pyinstaller

REM 2) 打包单文件 exe
pyinstaller --noconfirm --clean --onefile --windowed --name SOPRunner sop_runner_with_updater.py

REM 3) 打包完成后，dist\SOPRunner.exe 可再用 Inno Setup / NSIS 制作为安装包
REM 4) 将安装包命名为 SOPRunner_Setup.exe
REM 5) 上传到 GitHub Releases，并打 Tag，例如 v1.0.1

echo Done.
pause
