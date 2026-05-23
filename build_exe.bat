@echo off
echo Installing PyInstaller...
pip install pyinstaller -q

echo Building exe...
pyinstaller --onefile --noconsole ^
  --hidden-import=win32print ^
  --hidden-import=win32api ^
  --hidden-import=win32con ^
  --hidden-import=win32security ^
  --hidden-import=pywintypes ^
  --name "LabelPrinter" ^
  server.py

echo.
echo Done! Your exe is in the dist\ folder.
echo Copy dist\LabelPrinter.exe AND your .env file to the other PC.
pause
