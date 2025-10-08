@echo off
echo ========================================
echo HTML to PowerPoint Converter - Setup
echo ========================================
echo.
echo Installing required dependencies...
echo.

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

echo.
echo ========================================
echo Installation complete!
echo ========================================
echo.
echo You can now run the converter using:
echo   python html_to_ppt.py input.html output.pptx
echo.
echo Or use the GUI version:
echo   python html_to_ppt_gui.py
echo.
pause
