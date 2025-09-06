@echo off
REM HiLabs Hackathon 2025 - Roster Parser Runner
REM Usage: run.bat input.eml "templates/Output Format.xlsx" output.xlsx

if "%~3"=="" (
    echo Usage: %0 ^<eml_file^> ^<template.xlsx^> ^<output.xlsx^>
    echo Example: %0 input/Sample-1.eml "templates/Output Format.xlsx" output/result.xlsx
    exit /b 1
)

echo Running roster parser...
C:\Users\raman\Downloads\Hilabs\.venv\Scripts\python.exe roster_parser.py --eml "%~1" --template "%~2" --out "%~3"

if %errorlevel% equ 0 (
    echo Processing completed successfully!
    echo Output saved to: %~3
) else (
    echo Processing failed with error code %errorlevel%
)
