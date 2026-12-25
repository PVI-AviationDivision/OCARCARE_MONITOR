@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
set OCAR_DATA=%~dp0..\DuLieu
echo ==============================================
echo   OCARCARE MONITOR - Cap nhat bao cao hang ngay
echo ==============================================
rem ---- tim Python that (lenh "python" co the la loi tat Microsoft Store); tu_dong.py truyen OCAR_PY
set PY=python
python -c "import sys" >nul 2>nul || set PY=py
if defined OCAR_PY set PY="%OCAR_PY%"

rem ---- Den het 30/11/2026: cap nhat ca trang Sales Contest (dung chung du lieu DuLieu\; ket qua chot o DuLieu\input_chot)
set CONTEST=
for /d %%F in ("D:\2. Sales Contest*") do if exist "%%F\OCarCare_Dashboard\update.bat" set "CONTEST=%%F\OCarCare_Dashboard"
for /f %%d in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd')"') do set TODAY=%%d
if %TODAY% LEQ 20261130 if defined CONTEST (
  echo.
  echo ---- [1/2] Trang Sales Contest ----
  call "%CONTEST%\update.bat" auto
  cd /d "%~dp0"
  echo.
  echo ---- [2/2] Trang Monitor ----
)

echo Dong bo voi GitHub...
git pull --rebase --autostash -q origin main
if errorlevel 1 echo [CANH BAO] Chua dong bo duoc voi GitHub - van tiep tuc
echo.

%PY% tools\build_monitor.py
if errorlevel 1 (
  echo.
  echo [LOI] Khong tao duoc du lieu. Kiem tra file trong thu muc DuLieu\
  if "%1"=="" pause
  exit /b 1
)

rem ---- trang gui Zalo mot cham (docs\tin_nhan.html): ma hoa tin nhan noi bo cua ngay
%PY% tools\tin_nhan_web.py

rem ---- tin nhan Zalo: ban noi bo chep vao clipboard, ban nhom chung mo bang Notepad
rem (che do auto - chay theo lich: bo qua, tin nhan do TuDong\tu_dong.py gui cho anh)
if /i "%1"=="auto" goto skipmsg
if exist tin_nhan_noibo.txt powershell -NoProfile -Command "Get-Content -Raw -Encoding UTF8 'tin_nhan_noibo.txt' | Set-Clipboard"
if exist tin_nhan_noibo.txt echo [OK] Tin nhan NHOM NOI BO BH PVI da chep san - mo Zalo nhan Ctrl+V
if exist tin_nhan_chung.txt start "" notepad tin_nhan_chung.txt
if exist tin_nhan_chung.txt echo [OK] Tin nhan NHOM CHUNG (co VPBank/OPES) da mo trong Notepad
:skipmsg
echo.

git add docs tools *.bat README.md .gitignore
git status --short | findstr /i ".xls matkhau data_kiemtra" && (echo [DUNG] Phat hien file khong duoc phep day len! & pause & exit /b 1)
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd_HHmm"') do set TS=%%i
git diff --cached --quiet
if errorlevel 1 git commit -q -m "Cap nhat du lieu %TS%"
rem ---- day len ca ban da commit nhung lan truoc day loi (mang chap chon)
git status -sb | findstr /c:"ahead" >nul
if errorlevel 1 (
  echo Khong co thay doi so voi lan cap nhat truoc.
  goto end
)
git push -q
if errorlevel 1 (
  echo [LOI] Day len GitHub that bai. Kiem tra mang / dang nhap GitHub.
  if "%1"=="" pause
  exit /b 1
)
echo.
echo [OK] Da day len GitHub. Trang se cap nhat sau khoang 1 phut:
echo https://pvi-aviationdivision.github.io/OCARCARE_MONITOR/
echo Trang gui Zalo mot cham: https://pvi-aviationdivision.github.io/OCARCARE_MONITOR/tin_nhan.html

:end
if "%1"=="" pause
