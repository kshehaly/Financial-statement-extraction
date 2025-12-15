@echo off
echo ========================================
echo Setup GitHub Repository
echo Repository Name: Financial statement extraction
echo ========================================
echo.

echo Step 1: Create the repository on GitHub
echo ---------------------------------------
echo 1. Go to: https://github.com/new
echo 2. Repository name: Financial statement extraction
echo 3. Description: Automated financial statement analyzer using OpenAI to fill Excel templates
echo 4. Choose Public or Private
echo 5. DO NOT check "Initialize with README" (we already have files)
echo 6. Click "Create repository"
echo.
pause

echo.
echo Step 2: Enter your GitHub username
echo -----------------------------------
set /p github_username="Enter your GitHub username: "

if "%github_username%"=="" (
    echo Error: Username is required.
    pause
    exit /b 1
)

echo.
echo Step 3: Connecting to GitHub...
echo ---------------------------------------

REM Remove spaces from repo name for URL
set repo_name=Financial-statement-extraction

REM Add remote
git remote remove origin 2>nul
git remote add origin https://github.com/%github_username%/%repo_name%.git

if errorlevel 1 (
    echo Error: Failed to add remote.
    pause
    exit /b 1
)

echo Remote added successfully!
echo.
git remote -v
echo.

echo Step 4: Pushing to GitHub...
echo ---------------------------------------
git push -u origin main

if errorlevel 1 (
    echo.
    echo ========================================
    echo Push failed. Common issues:
    echo ========================================
    echo 1. Repository doesn't exist yet - make sure you created it on GitHub
    echo 2. Authentication required - you may need to use a Personal Access Token
    echo 3. Wrong username or repository name
    echo.
    echo If you need to authenticate:
    echo - Use a Personal Access Token instead of password
    echo - Create one at: https://github.com/settings/tokens
    echo - Select scope: repo (full control)
    echo.
) else (
    echo.
    echo ========================================
    echo SUCCESS! Your code is on GitHub!
    echo ========================================
    echo.
    echo Repository URL:
    echo https://github.com/%github_username%/%repo_name%
    echo.
    echo Don't forget to add CGC.xlsx later:
    echo   1. Close Excel if CGC.xlsx is open
    echo   2. Run: git add CGC.xlsx
    echo   3. Run: git commit -m "Add Excel template"
    echo   4. Run: git push
)

echo.
pause

