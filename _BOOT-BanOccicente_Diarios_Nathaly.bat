@echo off
setlocal
	
	timeout /T 90

	:loop
		tasklist /fi "imagename eq OneDrive.exe" | findstr /i "OneDrive.exe"
		if %errorlevel%==0 (
			goto :endloop
		)
		echo No ha iniciado One-Drive
		timeout /T 10
		goto :loop

	:endloop

		echo Ban/Occidente
		set pathRemoto="C:\Users\gvelascb\NTT DATA EMEAL\EAS - CoE DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells"
		powershell.exe -ExecutionPolicy Bypass -File %pathRemoto%\BanOccidente-Jira-CABOK_SoporteMantenimiento.ps1 	DESA
				
		set /P "=Press any key to return to command prompt... " <nul & pause >nul & echo(

endlocal