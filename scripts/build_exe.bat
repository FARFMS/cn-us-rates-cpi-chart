@echo off
rem build_exe.bat - one command: data snapshot + csc build -> dist exe
rem Usage (repo root or anywhere): scripts\build_exe.bat [extra args passed to build_exe.py]
rem Author: Wang Hongfeng <wanghongfeng@mozihealthcare.cn> (wanghongfeng@mozihealthcare.cn)
rem NOTE: must be saved with CRLF line endings - cmd.exe misparses LF-only batch files.
setlocal
cd /d "%~dp0.."

set "PY="
where python >nul 2>nul
if not errorlevel 1 set "PY=python"
if not defined PY (
    where py >nul 2>nul
    if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
    where uv >nul 2>nul
    if not errorlevel 1 set "PY=uv run python"
)
if not defined PY (
    echo [build_exe] no python/uv found on PATH 1>&2
    exit /b 1
)
%PY% scripts\build_exe.py %*
exit /b %errorlevel%
