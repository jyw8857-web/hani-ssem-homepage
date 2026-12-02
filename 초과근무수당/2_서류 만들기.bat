@echo off
chcp 65001 >nul
title 2단계 - 서류 만들기
echo.
echo  가장 최근 입력표로 명령서/명령부/일지/대장/개인별 서명용 PDF를 만듭니다.
echo  (입력표 엑셀은 저장 후 닫아주세요)
echo.
python "%~dp0도구\make_docs.py" %*
echo.
pause
