@echo off
setlocal DisableDelayedExpansion
pushd "%~dp0" || exit /b 1
where.exe node.exe >nul 2>&1 || goto missing_node
node.exe ".pi\start-web.cjs" %*
set "STATUS=%ERRORLEVEL%"
popd
if not "%STATUS%"=="0" pause
exit /b %STATUS%

:missing_node
>&2 echo Project Bridge: Node.js was not found on PATH.
popd
pause
exit /b 1
