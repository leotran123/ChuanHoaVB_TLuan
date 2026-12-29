@echo off
setlocal
title Go cai dat Add-in The thuc van ban
echo ==========================================================
echo    GO CAI DAT ADD-IN THE THUC VAN BAN
echo ==========================================================
echo.

"%SystemRoot%\System32\tasklist.exe" /FI "IMAGENAME eq WINWORD.EXE" 2>nul | "%SystemRoot%\System32\find.exe" /I "WINWORD.EXE" >nul
if not errorlevel 1 goto :busy
"%SystemRoot%\System32\tasklist.exe" /FI "IMAGENAME eq EXCEL.EXE" 2>nul | "%SystemRoot%\System32\find.exe" /I "EXCEL.EXE" >nul
if not errorlevel 1 goto :busy

del /f /q "%APPDATA%\Microsoft\Word\STARTUP\TheThucVanBan.dotm" >nul 2>&1
del /f /q "%APPDATA%\Microsoft\Word\STARTUP\TheThucVanBanDang.dotm" >nul 2>&1
del /f /q "%APPDATA%\Microsoft\Excel\XLSTART\TheThucVanBan_Excel.xlam" >nul 2>&1

echo Da go add-in. Thong tin don vi da nhap van duoc giu lai trong may;
echo neu muon xoa han, chay lenh:  reg delete "HKCU\Software\VB and VBA Program Settings\TheThucVanBan" /f
echo.
pause
exit /b 0

:busy
echo [!] Hay dong tat ca cua so Word va Excel roi chay lai tep nay.
echo.
pause
exit /b 1
