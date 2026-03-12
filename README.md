# SimilarScan

SimilarScan is an Excel fuzzy duplicate finder, designed to analyze rows in your spreadsheets and identify similar or duplicate entries. It comes in two distinct versions:

- **Desktop (CustomTkinter)**: A standalone native Windows application with a modern, dark-mode UI. Located in the `desktop\` folder.
- **Web (Streamlit)**: A browser-based web application with an interactive interface. Located in the `web\` folder.

---

## Desktop Version (`desktop\`)

The desktop version is a lightweight and responsive alternative built using Python's CustomTkinter library.

### How to use directly
1. Open the `desktop` folder.
2. Double-click **`SimilarScan.bat`**.
3. It will automatically check for and install required packages on its first run, then launch the app interface.

### How to build the EXE
1. Open the `desktop` folder.
2. Double-click **`BUILD_EXE.bat`**.
3. Wait a few moments while it installs dependencies and compiles the application.
4. When done, you will find a standalone executable at `desktop\dist\SimilarScan.exe`. You can share this file with anyone; they won't need Python installed.

---

## Web Version (`web\`)

The web version is a robust interface powered by Streamlit that opens seamlessly in your default web browser.

### How to build the EXE
1. Open the `web` folder.
2. Double-click **`BUILD.bat`**.
3. Wait 2–5 minutes. It will install packages and compile everything using PyInstaller.
4. When finished, find the executable at `web\dist\SimilarScan.exe`. 

### How to use the Web EXE
1. Double-click the compiled `SimilarScan.exe`.
2. A terminal window will open (leave it running).
3. Your web browser will automatically open to `http://localhost:8501`.
4. To stop the application, simply close the open terminal window.

---

## Shared Requirements

If you run the apps directly or want to build the executables yourself, you will need:
- Windows 10 or 11
- Python 3.9+ installed from [https://python.org](https://python.org)
  ✅ *During installation, ensure you check **"Add Python to PATH"**.*

*Note: Once built, the .exe files are fully standalone and require no external dependencies or installations.*
