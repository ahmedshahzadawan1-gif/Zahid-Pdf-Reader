@echo off
echo === Zahid Pdf Reader - EXE builder ===
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --onefile --windowed --name "Zahid Pdf Reader" ^
  --collect-all fitz --collect-all pymupdf --collect-all pdf2docx --collect-all pptx --collect-all docx ^
  --hidden-import pyttsx3.drivers --hidden-import pyttsx3.drivers.sapi5 ^
  main.py
echo.
echo Done! EXE yahan hai: dist\Zahid Pdf Reader.exe
pause
