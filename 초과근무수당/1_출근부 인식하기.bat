@echo off
chcp 65001 >nul
title 1단계 - 출근부 인식하기
echo.
echo  [출근부넣기] 폴더의 가장 최근 PDF를 읽어 입력표(엑셀)를 만듭니다.
echo  (PDF 파일을 이 아이콘 위에 끌어다 놓아도 됩니다)
echo.
python "%~dp0도구\read_attendance.py" %*
echo.
echo  입력표를 확인/수정하고 저장한 뒤 [2_서류 만들기] 를 실행하세요.
pause
