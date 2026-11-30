@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Instalacion de Aplicaciones Corporativas

echo ==========================================
echo  Instalador Apps Corporativa Version: 1.7
echo ==========================================
echo.

:AutopilotV2
echo ==========================================
echo      Descargando Autopilot Post V2 
echo ==========================================
echo.

if exist "C:\Autopilot Post v2\*" (
    echo La carpeta ya existe y contiene archivos. 
	echo Se omite la descarga.
	echo.
) else (
    echo ==========================================
    echo      Descargando paquete... v1.7
    echo ==========================================
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://github.com/bot-autoupdate-wa/aprovision/releases/download/1.7/Autopilot_Post_V2.zip' -OutFile '%TEMP%\AutopilotPostV2.zip'"
    if errorlevel 1 (
        echo ERROR: Fallo la descarga del paquete Autopilot Post V2.
        pause
        exit /b 1
    )

    if not exist "%TEMP%\AutopilotPostV2.zip" (
        echo ERROR: No fue posible descargar el archivo.
        pause
        exit /b 1
    )

    echo ==========================================
    echo      Extrayendo archivos...
    echo ==========================================
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; Expand-Archive -LiteralPath '%TEMP%\AutopilotPostV2.zip' -DestinationPath 'C:\' -Force"
    if errorlevel 1 (
        echo ERROR: No se pudo extraer Autopilot Post V2.
        del "%TEMP%\AutopilotPostV2.zip" /f /q >nul 2>&1
        pause
        exit /b 1
    )

    del "%TEMP%\AutopilotPostV2.zip" /f /q >nul 2>&1
    echo Descarga y extraccion finalizadas.
)

:Forticlient
echo ==========================================
echo      Verificando FortiClient VPN...
echo ==========================================
reg query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall" /s /f "FortiClient" >nul 2>&1
set "FORTI_FOUND=%ERRORLEVEL%"
if "%FORTI_FOUND%"=="1" (
    reg query "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall" /s /f "FortiClient" >nul 2>&1
    set "FORTI_FOUND=%ERRORLEVEL%"
)

if "%FORTI_FOUND%"=="0" (
	echo.
    echo FortiClient VPN ya esta instalado.
	echo Se omite la instalacion.
) else (
    if exist "C:\Autopilot Post v2\FortiClientVPN.exe" (
	echo ==========================================
        echo     Instalando FortiClient VPN...
	echo ==========================================
        start /wait "" "C:\Autopilot Post v2\FortiClientVPN.exe"
    ) else (
        echo No se encontro FortiClientVPN.exe
    )
)

:Conf_Corporativa
echo.
echo ==========================================
echo    Ejecutando configuracion corporativa
echo ==========================================
echo.

set "EJECUTAR_CMD=C:\Autopilot Post v2\ejecutar.cmd"

if exist "%EJECUTAR_CMD%" (

    echo Iniciando ejecutar como administrador...
    echo.

    powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "try { Start-Process '%EJECUTAR_CMD%' -Verb RunAs ; exit 0 } catch { exit 1 }"

    if errorlevel 1 (
        echo.
        echo Usuario cancelo la elevacion UAC.
        echo Configuracion corporativa omitida.
    ) else (
        echo.
        echo Configuracion corporativa finalizada.
    )

) else (
    echo.
    echo ERROR: No se encontro ejecutar.cmd
    echo Ruta esperada:
    echo %EJECUTAR_CMD%
)


:BITLOCKER
echo.
echo ==========================================
echo    Gestion de BitLocker
echo ==========================================
echo.
echo Solicitando permisos administrativos...
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ^
"try { Start-Process PowerShell.exe -Verb RunAs -ArgumentList '-NoProfile -ExecutionPolicy Bypass -File ""C:\Autopilot Post v2\BitLockerAdmin.ps1""'; exit 0 } catch { exit 1 }"

if errorlevel 1 (
    echo.
    echo Usuario cancelo la elevacion UAC.
    echo Gestion de BitLocker omitida.
) else (
    echo.
    echo Gestion de BitLocker finalizada.
)


:InstallBaseApps
echo.
echo ==========================================
echo         Instalando Apps Base
echo ==========================================
echo.

if not exist "C:\Autopilot Post v2\Logs" mkdir "C:\Autopilot Post v2\Logs"
echo Iniciando verificacion InstallBaseApps...
echo Solicitando permisos administrativos...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallBaseApps.ps1"
if errorlevel 1 (
    echo ERROR: InstallBaseApps.ps1 finalizo con codigo %ERRORLEVEL%.
)

:InstallOnedrive
set "ARIA=C:\Autopilot Post v2\aria2c.exe"
set "URL=https://oneclient.sfx.ms/Win/Installers/26.212.1029.0006/amd64/OneDriveSetup.exe"
set "DEST=%TEMP%"
set "FILE=OneDriveSetup.exe"

echo.
echo ==========================================
echo         Desinstalando OneDrive
echo ==========================================
echo.
taskkill /F /IM OneDrive.exe >nul 2>&1

"%SystemRoot%\SysWOW64\OneDriveSetup.exe" /uninstall >nul 2>&1
"%SystemRoot%\System32\OneDriveSetup.exe" /uninstall >nul 2>&1

timeout /t 15 >nul

echo.
echo ==========================================
echo          Descargando OneDrive
echo ==========================================

if not exist "%ARIA%" (
    echo ERROR: aria2c no encontrado.
    exit /b 1
)

"%ARIA%" ^
 --disable-ipv6=true ^
 --async-dns=false ^
 --check-certificate=false ^
 --continue=true ^
 --max-tries=0 ^
 --retry-wait=5 ^
 --summary-interval=5 ^
 -d "%DEST%" ^
 -o "%FILE%" ^
 "%URL%"

if not exist "%DEST%\%FILE%" (
    echo ERROR: No se descargo OneDrive.
    exit /b 1
)

echo.
echo ==========================================
echo          Instalando OneDrive
echo ==========================================
"%DEST%\%FILE%" /silent
timeout /t 10 >nul

echo.
echo ==========================================
echo          Verificando instalacion
echo ==========================================

if exist "%ProgramFiles%\Microsoft OneDrive\OneDrive.exe" (
    echo OneDrive instalado correctamente.
) else if exist "%LocalAppData%\Microsoft\OneDrive\OneDrive.exe" (
    echo OneDrive instalado correctamente.
) else (
    echo ADVERTENCIA: No se pudo confirmar la instalacion.
)


:InstallOptionalApp
echo.
echo ==========================================
echo         Instalando Apps Opcional
echo ==========================================
echo. 

echo ==========================================
choice /C SN /M "Desea instalar 7-Zip"
echo ==========================================

if errorlevel 2 goto KEEPASS

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "7zip.7zip" -Nombre "7-Zip"

echo ==========================================
choice /C SN /M "Desea instalar Cisco Jabber"
echo ==========================================

if errorlevel 2 goto KEEPASS

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "Cisco.Jabber" -Nombre "Cisco Jabber"

:KEEPASS
echo.
echo ==========================================
choice /C SN /M "Desea instalar KeePass"
echo ==========================================

if errorlevel 2 goto ZOOM

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "DominikReichl.KeePass" -Nombre "KeePass"

:ZOOM
echo.
echo ==========================================
choice /C SN /M "Desea instalar Zoom"
echo ==========================================

if errorlevel 2 goto ADOBE

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "Zoom.Zoom.EXE" -Nombre "Zoom"

:ADOBE
echo.
echo ==========================================
choice /C SN /M "Desea instalar Adobe Acrobat Reader"
echo ==========================================

if errorlevel 2 goto CHROME

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "Adobe.Acrobat.Reader.64-bit" -Nombre "Adobe Acrobat Reader"

:CHROME
echo.
echo ==========================================
choice /C SN /M "Desea instalar Google Chrome"
echo ==========================================

if errorlevel 2 goto CONTINUAR_AUTODESK

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Autopilot Post v2\InstallOptionalApp.ps1" -WingetId "Google.Chrome" -Nombre "Google Chrome"


:CONTINUAR_AUTODESK

echo.
echo ==========================================
choice /C SN /M "Desea instalar Autodesk DWG TrueView 2027"
echo ==========================================

if errorlevel 2 goto CONTINUAR_NAVISWORKS
if errorlevel 1 goto INSTALAR_AUTODESK

:INSTALAR_AUTODESK

set "AUTODESK_URL=http://181.57.227.194/nasecp/DWG_TrueView_2027.zip"
set "AUTODESK_ZIP=%TEMP%\DWG_TrueView_2027.zip"

:: Carpeta exclusiva para Autodesk
set "AUTODESK_DIR=%TEMP%\DWGTrueView2027"

:: Ruta de 7-Zip
set "AUTODESK_7Z=%ProgramFiles%\7-Zip\7z.exe"

:: Ruta esperada del instalador
set "AUTODESK_SETUP=%AUTODESK_DIR%\DWG_TrueView_2027\Setup.exe"

echo.
echo ==========================================
echo Preparando descarga...
echo ==========================================

:: Cerrar descargas anteriores bloqueadas
taskkill /f /im aria2c.exe >nul 2>&1
timeout /t 2 /nobreak >nul

if exist "%AUTODESK_ZIP%" (
    echo Archivo existente detectado.
)

if exist "%AUTODESK_ZIP%.aria2" (
    echo Descarga parcial encontrada.
    echo Se intentara reanudar desde el ultimo punto.
)

echo.
echo ==========================================
echo Descargando Autodesk DWG TrueView 2027...
echo ==========================================

"C:\Autopilot Post v2\aria2c.exe" ^
--disable-ipv6=true ^
--continue=true ^
--allow-overwrite=true ^
--auto-file-renaming=false ^
--check-certificate=false ^
--dir="%TEMP%" ^
--out="DWG_TrueView_2027.zip" ^
"%AUTODESK_URL%"

if errorlevel 1 (
    echo.
    echo ERROR: No se pudo descargar Autodesk DWG TrueView con aria2.
    echo Intentando descarga alternativa con PowerShell...

    taskkill /f /im aria2c.exe >nul 2>&1
    timeout /t 2 /nobreak >nul

    powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$ProgressPreference='SilentlyContinue'; Invoke-WebRequest -Uri '%AUTODESK_URL%' -OutFile '%AUTODESK_ZIP%'"
)

if not exist "%AUTODESK_ZIP%" (
    echo.
    echo ERROR: No se encontro el archivo descargado.
    goto CONTINUAR_NAVISWORKS
)

echo.
echo ==========================================
echo Verificando archivo descargado...
echo ==========================================

if not exist "%AUTODESK_7Z%" (
    echo.
    echo ERROR: 7-Zip no esta instalado.
    goto CONTINUAR_NAVISWORKS
)

"%AUTODESK_7Z%" t "%AUTODESK_ZIP%" -bd

if errorlevel 1 (
    echo.
    echo ERROR: El archivo ZIP esta dañado o incompleto.

    del /f /q "%AUTODESK_ZIP%" >nul 2>&1
    del /f /q "%AUTODESK_ZIP%.aria2" >nul 2>&1

    goto CONTINUAR_NAVISWORKS
)

if exist "%AUTODESK_ZIP%.aria2" (
    del /f /q "%AUTODESK_ZIP%.aria2" >nul 2>&1
)

echo.
echo ==========================================
echo Extrayendo Autodesk DWG TrueView...
echo ==========================================

:: Limpiar solamente la carpeta exclusiva de Autodesk
if exist "%AUTODESK_DIR%" (
    rd /s /q "%AUTODESK_DIR%"
)

:: Crear directorio de extracción
mkdir "%AUTODESK_DIR%"

if errorlevel 1 (
    echo.
    echo ERROR: No se pudo crear la carpeta temporal.
    goto CONTINUAR_NAVISWORKS
)

:: Extraer archivos
"%AUTODESK_7Z%" x "%AUTODESK_ZIP%" -o"%AUTODESK_DIR%" -y

if errorlevel 1 (
    echo.
    echo ERROR: No se pudo extraer el instalador.
    goto CONTINUAR_NAVISWORKS
)

echo.
echo ==========================================
echo Buscando Setup.exe...
echo ==========================================

:: Comprobar primero la ruta conocida
if not exist "%AUTODESK_SETUP%" (

    echo No se encontro en la ruta esperada.
    echo Buscando Setup.exe en las subcarpetas...

    set "AUTODESK_SETUP="

    for /f "delims=" %%F in ('dir /b /s /a-d "%AUTODESK_DIR%\Setup.exe" 2^>nul') do (
        if not defined AUTODESK_SETUP set "AUTODESK_SETUP=%%F"
    )
)

if not defined AUTODESK_SETUP (
    echo.
    echo ERROR: No se encontro Setup.exe.
    echo Directorio inspeccionado:
    echo %AUTODESK_DIR%
    goto CONTINUAR_NAVISWORKS
)

if not exist "%AUTODESK_SETUP%" (
    echo.
    echo ERROR: El ejecutable no existe.
    goto CONTINUAR_NAVISWORKS
)

echo.
echo Instalador encontrado:
echo %AUTODESK_SETUP%

echo.
echo ==========================================
echo Ejecutando instalador TrueView...
echo ==========================================

start /wait "" "%AUTODESK_SETUP%"

set "AUTODESK_EXIT=%ERRORLEVEL%"

if "%AUTODESK_EXIT%"=="0" (
    echo.
    echo Autodesk DWG TrueView instalado correctamente.
) else (
    echo.
    echo ATENCION: Codigo de salida %AUTODESK_EXIT%.
)

echo.
echo ==========================================
echo Limpiando archivos temporales...
echo ==========================================

del /f /q "%AUTODESK_ZIP%" >nul 2>&1
rd /s /q "%AUTODESK_DIR%" >nul 2>&1

echo Limpieza completada.

goto CONTINUAR_NAVISWORKS


:CONTINUAR_NAVISWORKS
echo.
echo ==========================================
choice /C SN /M "Desea instalar Autodesk Navisworks Freedom 2027"
echo ==========================================
if errorlevel 1 (
    if not errorlevel 2 (
        echo.
        echo Descargando Autodesk Navisworks Freedom 2027...
        echo.

        if not exist "C:\Autopilot Post v2\aria2c.exe" (
            echo ERROR: No se encontro aria2c.exe.
            goto NAVISWORKS_END
        )

        "C:\Autopilot Post v2\aria2c.exe" ^
        --max-connection-per-server=16 ^
        --split=16 ^
        --continue=true ^
        --retry-wait=5 ^
        --max-tries=10 ^
        --allow-overwrite=true ^
        --dir="%TEMP%" ^
        --out="NavisworksFreedom2027.exe" ^
        "https://dds.autodesk.com/NetSWDLD/ODIS/prd/2027/NAVFREE/52AC45A2-3099-370C-8394-8B347967768B/SFX/Autodesk_Navisworks_Freedom_2027_Win_64bit_db.sfx.exe"

        if errorlevel 1 (
            echo Error en la descarga de Autodesk Navisworks Freedom 2027.
            goto NAVISWORKS_END
        )

        if exist "%TEMP%\NavisworksFreedom2027.exe" (
            echo.
            echo ==========================================
            echo Ejecutando instalador Navisworks Freedom...
            echo ==========================================

            start /wait "" "%TEMP%\NavisworksFreedom2027.exe"
            set "NAVIS_EXIT=%ERRORLEVEL%"

            del "%TEMP%\NavisworksFreedom2027.exe" /f /q >nul 2>&1

            if "%NAVIS_EXIT%"=="0" (
                echo El instalador de Navisworks finalizo correctamente.
            ) else (
                echo ATENCION: Navisworks finalizo con codigo %NAVIS_EXIT%.
            )
        ) else (
            echo Error al descargar Autodesk Navisworks Freedom 2027.
        )
    )
)

:NAVISWORKS_END
echo.
echo ==========================================
choice /C SN /M "Desea instalar SAP 3D"
echo ==========================================

if errorlevel 1 (
    if not errorlevel 2 (

        echo.
        echo ==========================================
        echo Descargando SAP 3D...
        echo ==========================================

        if not exist "C:\Autopilot Post v2\aria2c.exe" (
            echo ERROR: No se encontro aria2c.exe.
            goto PIDatalink
        )

        "C:\Autopilot Post v2\aria2c.exe" ^
        --max-connection-per-server=4 ^
        --split=4 ^
        --continue=true ^
        --retry-wait=5 ^
        --max-tries=10 ^
        --allow-overwrite=true ^
        --check-certificate=true ^
        --dir="%TEMP%" ^
        --out="SAP3DVisualEnterpriseViewer-9.6.0.exe" ^
        "https://github.com/bot-autoupdate-wa/aprovision/releases/download/1.2/SAP3DVisualEnterpriseViewer-9.6.0.exe"

        if errorlevel 1 (
            echo Error en la descarga de SAP 3D.
        ) else (
            if exist "%TEMP%\SAP3DVisualEnterpriseViewer-9.6.0.exe" (

                echo.
                echo ==========================================
                echo Ejecutando instalador SAP 3D...
                echo ==========================================

                start /wait "" "%TEMP%\SAP3DVisualEnterpriseViewer-9.6.0.exe"
                set "SAP_EXIT=%ERRORLEVEL%"

                del "%TEMP%\SAP3DVisualEnterpriseViewer-9.6.0.exe" /f /q >nul 2>&1

                if "%SAP_EXIT%"=="0" (
                    echo El instalador de SAP 3D finalizo correctamente.
                ) else (
                    echo ATENCION: SAP 3D finalizo con codigo %SAP_EXIT%.
                )
            ) else (
                echo Error al descargar SAP 3D.
            )
        )
    )
)

:PIDatalink
echo.
echo ==========================================
choice /C SN /M "Desea instalar PI DataLink"
echo ==========================================

if errorlevel 2 goto PIDATALINK_END

echo.
echo Descargando PI DataLink 2019...
echo.

if not exist "C:\Autopilot Post v2\aria2c.exe" (
    echo ERROR: No se encontro aria2c.exe.
    goto PIDATALINK_END
)

"C:\Autopilot Post v2\aria2c.exe" ^
 --disable-ipv6=true ^
 --continue=true ^
 --allow-overwrite=true ^
 --auto-file-renaming=false ^
 --check-certificate=true ^
 --dir="%TEMP%" ^
 --out="PIDataLink_2019.zip" ^
 "http://181.57.227.194/nasecp/PIDataLink_2019.zip"

if errorlevel 1 (
    echo Error en la descarga de PI DataLink 2019.
    goto PIDATALINK_END
)

if not exist "%TEMP%\PIDataLink_2019.zip" (
    echo Error: no se encontro el ZIP descargado.
    goto PIDATALINK_END
)

echo.
echo ==========================================
echo Extrayendo archivos...
echo ==========================================

if exist "%TEMP%\PIDataLink_2019" rd /s /q "%TEMP%\PIDataLink_2019"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
 "Expand-Archive -Path '%TEMP%\PIDataLink_2019.zip' -DestinationPath '%TEMP%\PIDataLink_2019' -Force"

if errorlevel 1 (
    echo Error al extraer PIDataLink_2019.zip
    goto PIDATALINK_END
)

echo.
echo ==========================================
echo Buscando Setup.exe / Setup.bat...
echo ==========================================

for /r "%TEMP%\PIDataLink_2019" %%F in (Setup.exe) do (
    echo Ejecutando: %%F
    start /wait "" "%%F"
    goto PIDATALINK_END
)

for /r "%TEMP%\PIDataLink_2019" %%F in (Setup.bat) do (
    echo Ejecutando: %%F
    call "%%F"
    goto PIDATALINK_END
)

echo No se encontro Setup.exe ni Setup.bat.
echo No se encontro Setup.exe dentro del paquete.

:PIDATALINK_END

:PROJECTPRO2013
echo.
echo ==========================================
choice /C SN /M "Desea instalar Project Pro 2013"
echo ==========================================

if errorlevel 2 goto PROJECTPRO2013_END

echo.
echo Descargando Project Pro 2013...
echo.

if not exist "C:\Autopilot Post v2\aria2c.exe" (
    echo ERROR: No se encontro aria2c.exe.
    goto PROJECTPRO2013_END
)

"C:\Autopilot Post v2\aria2c.exe" ^
 --disable-ipv6=true ^
 --continue=true ^
 --allow-overwrite=true ^
 --auto-file-renaming=false ^
 --check-certificate=true ^
 --dir="%TEMP%" ^
 --out="ProjectPro2013.zip" ^
 "http://181.57.227.194/nasecp/ProjectPro2013.zip"

if errorlevel 1 (
    echo Error en la descarga de Project Pro 2013.
    goto PROJECTPRO2013_END
)

if not exist "%TEMP%\ProjectPro2013.zip" (
    echo Error: no se encontro el ZIP descargado.
    goto PROJECTPRO2013_END
)

if exist "%TEMP%\ProjectPro2013" rd /s /q "%TEMP%\ProjectPro2013"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
 "Expand-Archive -Path '%TEMP%\ProjectPro2013.zip' -DestinationPath '%TEMP%\ProjectPro2013' -Force"

for /r "%TEMP%\ProjectPro2013" %%F in (Setup.exe) do (
    echo Ejecutando: %%F
    start /wait "" "%%F"
    goto PROJECTPRO2013_END
)

for /r "%TEMP%\ProjectPro2013" %%F in (Setup.bat) do (
    echo Ejecutando: %%F
    call "%%F"
    goto PROJECTPRO2013_END
)

echo No se encontro Setup.exe ni Setup.bat.

:PROJECTPRO2013_END

:VISIOPRO2013
echo ==========================================
choice /C SN /M "Desea instalar Visio Pro 2013"
echo ==========================================
if errorlevel 2 goto VISIOPRO2013_END

"C:\Autopilot Post v2\aria2c.exe" ^
 --disable-ipv6=true ^
 --continue=true ^
 --allow-overwrite=true ^
 --auto-file-renaming=false ^
 --check-certificate=true ^
 --dir="%TEMP%" ^
 --out="VisioPro2013.zip" ^
 "http://181.57.227.194/nasecp/VisioPro2013.zip"

if exist "%TEMP%\VisioPro2013" rd /s /q "%TEMP%\VisioPro2013"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
 "Expand-Archive -Path '%TEMP%\VisioPro2013.zip' -DestinationPath '%TEMP%\VisioPro2013' -Force"

for /r "%TEMP%\VisioPro2013" %%F in (Setup.exe) do (
    start /wait "" "%%F"
    goto VISIOPRO2013_END
)

for /r "%TEMP%\VisioPro2013" %%F in (Setup.bat) do (
    call "%%F"
    goto VISIOPRO2013_END
)

:VISIOPRO2013_END

:VISIOSTD2013
echo ==========================================
choice /C SN /M "Desea instalar Visio Standard 2013"
echo ==========================================
if errorlevel 2 goto VISIOSTD2013_END

"C:\Autopilot Post v2\aria2c.exe" ^
 --disable-ipv6=true ^
 --continue=true ^
 --allow-overwrite=true ^
 --auto-file-renaming=false ^
 --check-certificate=true ^
 --dir="%TEMP%" ^
 --out="VisioStd2013.zip" ^
 "http://181.57.227.194/nasecp/VisioStd2013.zip"

if exist "%TEMP%\VisioStd2013" rd /s /q "%TEMP%\VisioStd2013"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
 "Expand-Archive -Path '%TEMP%\VisioStd2013.zip' -DestinationPath '%TEMP%\VisioStd2013' -Force"

for /r "%TEMP%\VisioStd2013" %%F in (Setup.exe) do (
    start /wait "" "%%F"
    goto VISIOSTD2013_END
)

for /r "%TEMP%\VisioStd2013" %%F in (Setup.bat) do (
    call "%%F"
    goto VISIOSTD2013_END
)

:VISIOSTD2013_END


:RT.App
echo.
echo ==========================================
choice /C SN /M "Quieres descargar RT.app"
echo ==========================================

if errorlevel 1 (
    if not errorlevel 2 (
        echo Abriendo ayuda de RT.App...
        start "" msedge.exe "https://smartplant.ecopetrol.com.co/rtapp/RTApp.application"
    )
)

echo.
echo ==========================================
choice /C SN /M "Quieres aplicar la politica de RIS"
echo ==========================================

if errorlevel 2 goto FIN_RIS

echo.
echo Aplicando politica RIS...

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ^
"try { $a='/c ""C:\Autopilot Post v2\Activar_Directiva_NTLM_RIS.bat""'; $p=Start-Process cmd.exe -Verb RunAs -Wait -PassThru -ArgumentList $a -ErrorAction Stop; exit $p.ExitCode } catch { if ($_.Exception.NativeErrorCode -eq 1223) { exit 1223 } else { exit 1 } }"

set "RIS_EXIT=%ERRORLEVEL%"
if "%RIS_EXIT%"=="1223" (
    echo El usuario cancelo la elevacion UAC. Politica RIS omitida.
) else if not "%RIS_EXIT%"=="0" (
    echo ERROR: La politica RIS finalizo con codigo %RIS_EXIT%.
) else (
    echo Politica RIS aplicada correctamente.
)

:FIN_RIS

for /L %%i in (1,1,5) do (
    cls
    echo ========================================
    echo Aplicando politicas %%i/5
    echo ========================================
    gpupdate /force
    timeout /t 10 /nobreak >nul
)
echo.
echo Politicas aplicadas 5 veces correctamente.


echo.
echo ==========================================
echo Proceso de instalacion finalizado.
echo ==========================================
ping 127.0.0.1 -n 6 > nul
goto :EOF

:WAITINSTALL

set /a RETRIES=0
set /a MAX_RETRIES=5

:CHECKINSTALL

set "INSTALL_BUSY=0"

tasklist /FI "IMAGENAME eq msiexec.exe" /NH 2>NUL | find /I "msiexec.exe" >NUL
if not errorlevel 1 set "INSTALL_BUSY=1"

if "!INSTALL_BUSY!"=="1" (

    set /a RETRIES+=1

    echo Hay una instalacion en progreso. Intento !RETRIES! de !MAX_RETRIES!.

    if !RETRIES! GEQ !MAX_RETRIES! (
        echo Tiempo maximo alcanzado.
        echo Se intentara continuar con la instalacion.
        exit /b 0
    )

    timeout /t 10 /nobreak >nul
    goto CHECKINSTALL
)

exit /b 0
