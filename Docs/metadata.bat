@echo off
pushd "%~dp0"
docfx metadata
set "EXIT_CODE=%ERRORLEVEL%"
popd
exit /b %EXIT_CODE%
