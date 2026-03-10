# SimilarScan - Windows EXE Setup

## What's in this folder

| File | Purpose |
|------|---------|
| `app.py` | The main Streamlit app |
| `launcher.py` | Launches Streamlit + opens browser |
| `similarscan.spec` | PyInstaller build config |
| `BUILD.bat` | One-click builder — run this! |

---

## How to build the EXE

### Requirements
- Windows 10 or 11
- Python 3.9+ installed from https://python.org  
  ✅ During install, check **"Add Python to PATH"**

### Steps

1. Put all 4 files in the same folder
2. Double-click **BUILD.bat**
3. Wait 2–5 minutes (it installs packages and compiles)
4. When done, find your EXE at: `dist\SimilarScan.exe`

---

## How to use the EXE

1. Double-click `SimilarScan.exe`
2. A terminal window opens (don't close it)
3. Your browser opens automatically at `http://localhost:8501`
4. Upload your Excel file and find duplicates!

---

## Tips

- The first launch may take 5–10 seconds
- Keep the terminal window open while using the app
- To stop: close the terminal window
- The EXE is ~150–250 MB (normal for Python apps)

---

## Sharing with others

Just copy `dist\SimilarScan.exe` to any Windows PC.  
No Python installation needed on the other PC.
