@echo off
rem Double-click to start xGenDoc. You can also drag a .docx file onto this file.
cd /d "%~dp0"
start "" pythonw "%~dp0xgendoc.py" %*
