@echo off
echo.
echo ========================================
echo   Excel AI Assistant - Deinstalacija
echo ========================================
echo.

:: Kill Excel
taskkill /f /im excel.exe 2>nul
timeout /t 2 /nobreak >nul

:: Remove registry entry
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "b2c3d4e5-f6a7-8901-bcde-f12345678901" /f 2>nul

:: Remove manifest folder
rmdir /s /q "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\ExcelAIAssistant" 2>nul

echo.
echo Add-in uklonjen uspjesno!
echo Restartuj Excel ako je otvoren.
echo.
pause
