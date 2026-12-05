@echo off
REM 清理之前的 build 和 dist 文件夹
rmdir /s /q build
rmdir /s /q dist

REM 使用 PyInstaller 打包-F -w
REM pyinstaller -F -w --add-data="001.jpg;." agcnew.py
pyinstaller --onefile  --noconsole  pfr.py

pause