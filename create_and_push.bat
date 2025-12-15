@echo off
echo ========================================
echo Create GitHub Repository and Push
echo Repository: Financial statement extraction
echo ========================================
echo.

echo Step 1: Creating repository on GitHub...
echo Opening GitHub in your browser...
echo.

REM Open GitHub new repository page with pre-filled name
start https://github.com/new?name=Financial-statement-extraction^&description=Automated%20financial%20statement%20analyzer%20using%20OpenAI%20to%20fill%20Excel%20templates

echo.
echo ========================================
echo IMPORTANT: Complete these steps in the browser:
echo ========================================
echo 1. Sign in to GitHub (if not already)
echo 2. Repository name should be: Financial statement extraction
echo 3. Choose Public or Private
echo 4. DO NOT check "Initialize with README"
echo 5. DO NOT add .gitignore or license
echo 6. Click "Create repository"
echo.
echo After creating the repository, come back here and press any key...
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

REM Repository name with spaces replaced by hyphens for URL
set repo_name=Financial-statement-extraction

REM Remove existing remote if any
git remote remove origin 2>nul

REM Add remote
git remote add origin https://github.com/%github_username%/%repo_name%.git

if errorlevel 1 (
    echo Error: Failed to add remote.
    pause
    exit /b 1
)

echo Remote added successfully!
echo Repository URL: https://github.com/%github_username%/%repo_name%
echo.

echo Step 4: Pushing code to GitHub...
echo ---------------------------------------
git push -u origin main

if errorlevel 1 (
    echo.
    echo ========================================
    echo Push failed. Possible reasons:
    echo ========================================
    echo 1. Repository not created yet - make sure you clicked "Create repository"
    echo 2. Wrong username - check your GitHub username
    echo 3. Authentication required
    echo.
    echo If authentication is needed:
    echo - GitHub will prompt for username and password
    echo - Use your GitHub username
    echo - For password, use a Personal Access Token (not your GitHub password)
    echo - Create token at: https://github.com/settings/tokens
    echo - Select scope: repo (full control of private repositories)
    echo.
    echo Try pushing again manually:
    echo   git push -u origin main
) else (
    echo.
    echo ========================================
    echo SUCCESS! Your code is on GitHub!
    echo ========================================
    echo.
    echo View your repository:
    echo https://github.com/%github_username%/%repo_name%
    echo.
    echo Next steps:
    echo 1. Close Excel if CGC.xlsx is open
    echo 2. Run: git add CGC.xlsx
    echo 3. Run: git commit -m "Add Excel template"
    echo 4. Run: git push
)

echo.
pause

