@echo off
echo Installing...
pip install -r requirements.txt
pip install pyinstaller
echo Building EXE...
pyinstaller --onefile --windowed --name SimonPhotoDownloader photos.py
echo Done! Check dist folder.
pause