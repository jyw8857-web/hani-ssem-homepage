@echo off
chcp 65001 >nul
title 출근부로 초과근무 서류 한 번에 만들기
echo.
echo  [출근부넣기] 폴더의 가장 최근 출근부 PDF를 읽어 서류를 한 번에 만듭니다.
echo  (출근부 PDF를 이 아이콘 위에 끌어다 놓아도 됩니다)
echo.
python "%~dp0도구\read_attendance.py" %* --no-open
if errorlevel 1 goto end
python "%~dp0도구\make_docs.py"
echo.
echo  결과\YYYY년 M월\        : 서류 종류별(명령서/명령부/일지/대장) + 교사별
echo  결과\교사별\이름\YYYY년 M월\ : 선생님별로 달마다 모아 보기
echo  내용을 고치려면 입력표를 수정하고 [2_서류 만들기] 를 누르세요.
:end
pause
