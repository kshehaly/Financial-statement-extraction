@echo off
echo ========================================
echo Push to GitHub - Financial Statement Analyzer
echo ========================================
echo.

REM Check if remote is already set
git remote get-url origin >nul 2>&1
if %errorlevel% == 0 (
    echo Remote 'origin' is already configured.
    git remote -v
    echo.
    set /p confirm="Push to existing remote? (y/n): "
    if /i not "%confirm%"=="y" (
        echo Cancelled.
        pause
        exit /b
    )
) else (
    echo No remote repository configured.
    echo.
    echo Please create a repository on GitHub first:
    echo 1. Go to: https://github.com/new
    echo 2. Create a new repository (don't initialize with README)
    echo 3. Copy the repository URL
    echo.
    set /p repo_url="Enter your GitHub repository URL (e.g., https://github.com/username/repo.git): "
    
    if "%repo_url%"=="" (
        echo Error: No URL provided.
        pause
        exit /b 1
    )
    
    echo.
    echo Adding remote repository...
    git remote add origin %repo_url%
    if errorlevel 1 (
        echo Error: Failed to add remote. It may already exist.
        pause
        exit /b 1
    )
    echo Remote added successfully!
    echo.
)

echo.
echo Current branch: 
git branch --show-current

echo.
echo Files to push:
git log --oneline -1

echo.
set /p confirm="Push to GitHub? (y/n): "
if /i not "%confirm%"=="y" (
    echo Cancelled.
    pause
    exit /b
)

echo.
echo Pushing to GitHub...
git push -u origin main

if errorlevel 1 (
    echo.
    echo Error: Push failed. Common issues:
    echo - Authentication required (use Personal Access Token)
    echo - Repository doesn't exist or you don't have access
    echo - Network issues
    echo.
    echo For authentication help, see GITHUB_SETUP.md
) else (
    echo.
    echo ========================================
    echo Success! Your code is on GitHub!
    echo ========================================
    echo.
    echo Don't forget to add CGC.xlsx later:
    echo   1. Close Excel if CGC.xlsx is open
    echo   2. Run: git add CGC.xlsx
    echo   3. Run: git commit -m "Add Excel template"
    echo   4. Run: git push
)

echo.
pause

