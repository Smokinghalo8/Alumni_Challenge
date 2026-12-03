@echo off
REM Compile and start the NorthStar AI Governance Dashboard (needs Java 17+)
cd /d "%~dp0"
if exist out rmdir /s /q out
javac --release 17 -d out src\northstar\*.java
if errorlevel 1 (pause & exit /b 1)
echo Open http://localhost:8080 in your browser (close this window to stop)
java -cp out northstar.App data\NorthStar_Mock_Data.xlsx 8080
pause
