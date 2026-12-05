@echo off
setlocal EnableExtensions
title UZ ALIFBO OFFICE PRO v2.5.1 UNIVERSAL
chcp 65001 >nul

fltmc >nul 2>&1
if not "%errorlevel%"=="0" (
  echo Administrator ruxsati soralmoqda...
  powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)

set "ROOT=%~dp0"
if not exist "%ROOT%Install.ps1" (
  echo XATO: Install.ps1 topilmadi. ZIPni toliq Extract All qiling.
  pause
  exit /b 2
)
if not exist "%ROOT%src\UzAlifboOfficePro.cs" (
  echo XATO: Manba kodi topilmadi.
  pause
  exit /b 2
)

echo ============================================================
echo       UZ ALIFBO OFFICE PRO v2.5.1 UNIVERSAL
echo ============================================================
echo Office arxitekturasi avtomatik aniqlanadi.
echo .NET Framework 4.0 yoki undan yuqori talab qilinadi.
echo.
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%ROOT%Install.ps1"
set "RC=%errorlevel%"
echo.
if not "%RC%"=="0" (
  echo ORNATISHDA XATOLIK. Kod: %RC%
  echo Yuqoridagi xabarni saqlab, texnik yordamga yuboring.
) else (
  echo ORNATISH MUVAFFAQIYATLI YAKUNLANDI.
  echo Office dasturlarini toliq yoping va qayta oching.
)
pause
exit /b %RC%
