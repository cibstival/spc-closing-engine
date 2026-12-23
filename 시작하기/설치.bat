@echo off
chcp 65001 >nul
cd /d "%~dp0.."
echo SPC 결산 자동화 - 설치 (필요한 파이썬 패키지 설치 후 환경 점검)
echo.
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY where python >nul 2>nul && set PY=python
if not defined PY (
  echo [멈춤] 파이썬이 없습니다. python.org 에서 3.12 이상을 설치하고 'Add python.exe to PATH'를 체크한 뒤 다시 실행하세요.
  pause
  exit /b 1
)
%PY% -m pip install --upgrade pip
%PY% -m pip install -r 시작하기\requirements.txt
echo.
%PY% 시작하기\환경점검.py
pause
