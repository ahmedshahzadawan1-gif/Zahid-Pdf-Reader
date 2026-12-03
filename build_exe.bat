@echo off
echo === Zahid Pdf Reader - build ===
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --onedir --windowed --name "Zahid Pdf Reader" --icon assets\icon.ico ^
  --add-data "assets;assets" --collect-all fitz --collect-all pymupdf --collect-all pdf2docx ^
  --collect-all pptx --collect-all docx --collect-all qtawesome --collect-all rapidocr_onnxruntime --collect-all onnxruntime ^
  --hidden-import win32com.client --hidden-import pythoncom ^
  --hidden-import pyttsx3.drivers --hidden-import pyttsx3.drivers.sapi5 main.py
echo.
echo Done: dist\Zahid Pdf Reader\Zahid Pdf Reader.exe
pause
