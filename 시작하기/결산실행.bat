@echo off
chcp 65001 >nul
cd /d "%~dp0.."
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY set PY=python
echo SPC 결산 자동화 - SPC 하나 돌리기
echo  * 원본이 아니라 복사해 둔 SPC 폴더를 지정하세요.
echo.
set /p SPCDIR=SPC 폴더 경로(탐색기 주소창에서 복사해 붙여넣기): 
set /p CUT=결산일(예: 2026-11-30): 
set /p OUTDIR=결과 폴더(그냥 Enter = 이 폴더 옆 SPC결과): 
set EXTRA=
if exist agent_run.py (
  set /p MODE=API 회계사까지 돌릴까요? 비용 발생, 기본 상한 2,000원 [Y=API까지 / N=엔진만]: 
)
if /i "%MODE%"=="N" set EXTRA=--엔진만
if "%OUTDIR%"=="" (
  %PY% 시작하기\결산실행.py --spc-dir "%SPCDIR%" --cut %CUT% %EXTRA%
) else (
  %PY% 시작하기\결산실행.py --spc-dir "%SPCDIR%" --cut %CUT% --out "%OUTDIR%" %EXTRA%
)
pause
