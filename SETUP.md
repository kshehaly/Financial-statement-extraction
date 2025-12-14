# Setup Verification Checklist

After cloning the repository, verify your setup:

## ✅ Pre-flight Checks

1. **Python installed?**
   ```cmd
   python --version
   ```
   Should show Python 3.8 or higher.

2. **Virtual environment created?**
   ```cmd
   dir venv
   ```
   If not, run `install_packages.bat`

3. **Packages installed?**
   ```cmd
   .\venv\Scripts\python.exe -m pip list
   ```
   Should show: openai, PyMuPDF, openpyxl

4. **Config file exists?**
   ```cmd
   dir config.txt
   ```
   If not, copy `config_example.txt` to `config.txt` and add your API key.

5. **Template file exists?**
   ```cmd
   dir CGC.xlsx
   ```
   Should be present in the project root.

6. **Files folder exists?**
   ```cmd
   dir Files
   ```
   Should exist (even if empty).

## 🚀 Quick Test

Run a quick test to verify everything works:

```cmd
.\venv\Scripts\python.exe -c "import openai, fitz, openpyxl; print('All packages imported successfully!')"
```

If this works, you're ready to run the analyzer!

