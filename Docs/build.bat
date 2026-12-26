@echo off
pushd "%~dp0"
docfx build
set "EXIT_CODE=%ERRORLEVEL%"
popd
exit /b %EXIT_CODE%
