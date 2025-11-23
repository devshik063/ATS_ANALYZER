ATS Resume/Job Description Match Analyzer
========================================

A simple Flask-based web app that extracts text from a resume file and scores it against a pasted job description (ATS-style scoring). This README explains how to set up a virtual environment, install dependencies, and run the app on Windows (PowerShell).

Prerequisites
-------------
- Python 3.10+ installed. On Windows you can use the python.org installer or `winget`.
- A working Internet connection to install packages via pip.

Quick start (PowerShell)
------------------------
Open PowerShell and run the following commands from the project root (where `app.py` and `requirements.txt` live):

1. Change into the project folder (if you're not already there):

```powershell
cd 'C:\ATS-Project'
```

2. Create a virtual environment and activate it:

```powershell
# Create venv
py -3 -m venv .venv

# Allow running activation script in this session (one-time per session)
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process -Force

# Activate the venv (dot + space is important)
. .\.venv\Scripts\Activate.ps1
```

If `py` is not available but `python` is on PATH use `python -m venv .venv` instead of the `py -3 -m venv .venv` command.

3. Update pip and install required packages:

```powershell
python -m pip install --upgrade pip
pip install -r .\requirements.txt
# Flask is required and may not be in requirements.txt; install if needed
pip install flask
```

4. (Optional) Install the optional dependencies used by the app to enable full parsing features:

```powershell
pip install PyPDF2 python-docx rapidfuzz nltk
# If nltk data is needed manually:
python -c "import nltk; nltk.download('stopwords'); nltk.download('punkt')"
```

5. Run the app:

```powershell
python .\app.py
```

You should see output like:

* Running on http://127.0.0.1:5000

Open that URL in your browser to use the UI.

Troubleshooting and notes
-------------------------
- "Python was not found": install Python 3.10+ and either add it to PATH or use the `py` launcher.
- Activation errors (execution policy): run `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process -Force` in PowerShell before activating.
- Missing-dependencies warning in the web UI:
  - The app prints a warning banner when optional libraries (PyPDF2, python-docx, rapidfuzz, nltk) are not installed. Install them with pip (see above) and restart the server.
- If the server shows a syntax error referring to triple-quoted strings or stray backticks: make sure `app.py` contains valid Python (no accidental markdown fences). If you see such an error, re-open the file and remove any stray backticks or code-fence markers.

Stopping the app
-----------------
- Press Ctrl+C in the terminal where the app is running.
- Deactivate the venv when done:

```powershell
Deactivate
# or (PowerShell) just close the terminal tab/session
```

Advanced
--------
- To run using the venv's Python without activating the venv:

```powershell
C:\ATS-Project\.venv\Scripts\python.exe .\app.py
```

- To confirm the optional modules are importable from the venv:

```powershell
C:\ATS-Project\.venv\Scripts\python.exe -c "import importlib; mods=['PyPDF2','docx','rapidfuzz','nltk']; print({m: importlib.util.find_spec(m) is not None for m in mods})"
```

Contact / Next steps
--------------------
If you'd like, I can:
- Restart the Flask server in a terminal here and confirm the missing-deps banner is gone.
- Add a minimal `tests/` folder with a smoke test that checks `/` returns 200.
- Create a small `.env` or config to change the host/port.

Enjoy — open http://127.0.0.1:5000 and test an analysis by uploading a resume and pasting a job description.