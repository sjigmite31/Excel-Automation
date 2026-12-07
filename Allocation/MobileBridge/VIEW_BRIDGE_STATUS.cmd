@echo off
if exist "%~dp0Bridge_Status.csv" (start "" "%~dp0Bridge_Status.csv") else (echo Start the bridge once to create its status report. & pause)
