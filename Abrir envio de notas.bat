@echo off
cd /d "%~dp0"
where pyw >nul 2>nul && (start "" pyw enviar_notas.pyw & exit /b)
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\pythonw.exe" (start "" "%%D\pythonw.exe" enviar_notas.pyw & exit /b)
for /d %%D in ("%ProgramFiles%\Python3*") do if exist "%%D\pythonw.exe" (start "" "%%D\pythonw.exe" enviar_notas.pyw & exit /b)
echo O Python nao foi encontrado neste computador.
echo Instale pelo site python.org/downloads e abra este arquivo de novo.
pause
