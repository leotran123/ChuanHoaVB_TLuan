@echo off
setlocal
cd /d "%~dp0"
title Cai dat Add-in The thuc van ban
set "SYS=%SystemRoot%\System32"
echo ==========================================================
echo    CAI DAT ADD-IN THE THUC VAN BAN  -  Word va Excel
echo    T'Luan 0903533468 - Phong Kinh te, UBND xa Ia Ly
echo ==========================================================
echo.

rem Rieng add-in ban 2.5.0 tu mo tep nay khi cap nhat va cho dong duoi day: giu lai
echo Dang cai>"dangcai.txt" 2>nul

if not exist "TheThucVanBan.dotm" goto :missing

set "WSTART=%APPDATA%\Microsoft\Word\STARTUP"
set "XSTART=%APPDATA%\Microsoft\Excel\XLSTART"
if not exist "%WSTART%" mkdir "%WSTART%"
if not exist "%XSTART%" mkdir "%XSTART%"

call :chep "TheThucVanBan.dotm" "%WSTART%" WINWORD.EXE Word
if errorlevel 1 goto :fail
echo  - Da cai add-in Word.

rem Go ban build cu cua du an (ten cu)
if exist "%WSTART%\TheThucVanBanDang.dotm" del /f /q "%WSTART%\TheThucVanBanDang.dotm" >nul 2>&1

if not exist "TheThucVanBan_Excel.xlam" goto :done
call :chep "TheThucVanBan_Excel.xlam" "%XSTART%" EXCEL.EXE Excel
if errorlevel 1 goto :fail
echo  - Da cai add-in Excel.

:done
title Cai dat xong
if exist "%WSTART%\ChuanHoa_VanBanDang.dotm" (
    echo.
    echo  [Luu y] May nay con cai mot add-in khac: ChuanHoa_VanBanDang.dotm.
    echo          Hai add-in cung luc se hien 2 tab giong nhau tren Word.
)

echo.
echo Cai dat xong. Mo lai Word de dung tab THE THUC VAN BAN,
echo mo lai Excel de dung tab CHUAN HOA IN.
echo.
echo T'Luan 0903533468 - Phong Kinh te, UBND xa Ia Ly
echo.
call :dong %1
exit /b 0

:missing
echo [!] Khong tim thay TheThucVanBan.dotm. Hay giai nen toan bo tep .zip truoc khi cai.
echo.
call :dong %1
exit /b 1

:fail
title Cai dat chua xong
echo.
echo [!] Cai dat khong thanh cong, ban dang dung van giu nguyen.
echo     Khoi dong lai may roi bam hai lan vao tep CaiDat lan nua.
echo     Van khong duoc: kiem tra quyen ghi thu muc %APPDATA%\Microsoft,
echo     hoac phan mem bao ve may dang chan tep add-in.
echo.
call :dong %1
exit /b 1

rem ---------------------------------------------------------------------------
:dong
if /i "%~1"=="kiemthu" exit /b 0
echo Bam mot phim bat ky de dong cua so nay.
pause >nul
exit /b 0

rem Thay mot tep add-in: %1 = ten tep, %2 = thu muc cai, %3 = chuong trinh, %4 = ten goi
rem Word, Excel dang mo thi giu tep dang dung, khong thay duoc: cho dong het roi lam tiep.
rem Chep san ra thu muc cha roi doi ten vao, de khong bao gio co tep chep do trong thu muc cai.
:chep
set MOI="%~2\..\%~1.moi"
set /a LAN=0, HONG=0
copy /Y "%~1" %MOI% >nul 2>&1
if errorlevel 1 exit /b 1
:thay
move /Y %MOI% "%~2\%~1" >nul 2>&1
if not errorlevel 1 exit /b 0
"%SYS%\tasklist.exe" /FI "IMAGENAME eq %3" 2>nul | "%SYS%\find.exe" /I "%3" >nul
if errorlevel 1 goto :khongmo
set /a LAN+=1
if %LAN%==1 (
    title Dang cho dong %4...
    echo  [DANG CHO] %4 dang mo. Hay LUU van ban, roi DONG HET cac cua so %4.
    echo             Cua so nay se TU CAI tiep, khong can bam gi.
    echo.
)
if %LAN%==40 (
    echo  [Luu y] Da dong het ma van cho thi %4 con chay ngam: khoi dong lai may,
    echo          roi bam hai lan vao tep CaiDat lan nua.
    echo.
)
goto :cho
:khongmo
set /a HONG+=1
if %HONG% LSS 10 goto :cho
del /q %MOI% >nul 2>&1
exit /b 1
:cho
"%SYS%\timeout.exe" /t 3 /nobreak >nul
goto :thay
