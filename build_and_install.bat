@echo off

REM Build the executable and installer, then run the installer



REM Ensure dependencies are installed

py -3 -m pip install --quiet pyperclip ttkbootstrap pyinstaller



REM Build the executable

py -3 -m PyInstaller main.spec



REM Build the installer using Inno Setup

set INNO=C:\Program Files (x86)\Inno Setup 6\ISCC.exe

if exist "%INNO%" (

    "%INNO%" installer.iss

) else (

    echo Inno Setup not found. Please install Inno Setup 6.

    pause

    exit /b 1

)



REM Run the generated installer

if exist BlogPromptSetup.exe (

    BlogPromptSetup.exe

) else (

    echo Installer not created.

    pause

)

