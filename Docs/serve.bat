@echo off
pushd "%~dp0"
docfx serve _site
set "EXIT_CODE=%ERRORLEVEL%"
popd
exit /b %EXIT_CODE%
