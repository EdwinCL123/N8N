@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "inputFolder=C:\Users\Usuario\.n8n-files\facturas\facturas_pdf"
set "tmpFolder=C:\Users\Usuario\.n8n-files\facturas\facturas_pdf\tmp_qr"
set "workFolder=%tmpFolder%\work_pdf"
set "poppler=C:\Users\Usuario\Downloads\Release-25.12.0-0\poppler-25.12.0\Library\bin\pdftoppm.exe"

if not exist "%inputFolder%" mkdir "%inputFolder%"
if not exist "%tmpFolder%" mkdir "%tmpFolder%"
if not exist "%workFolder%" mkdir "%workFolder%"

echo Iniciando generacion de PNG para QR...
echo Carpeta entrada PDFs: %inputFolder%
echo Carpeta salida PNG: %tmpFolder%
echo Carpeta trabajo PDF: %workFolder%
echo.

for %%f in ("%inputFolder%\*.pdf") do (
    if exist "%%f" (
        echo Procesando: %%~nxf

        rem limpiar archivos previos del mismo PDF
        del /q "%tmpFolder%\%%~nf_p1.png" 2>nul
        del /q "%workFolder%\%%~nxf" 2>nul

        rem copiar PDF a carpeta de trabajo
        copy /Y "%%f" "%workFolder%\%%~nxf" >nul

        if exist "%workFolder%\%%~nxf" (
            rem generar solo la primera pagina en PNG desde la copia temporal
            "%poppler%" -f 1 -l 1 -r 400 -singlefile -png "%workFolder%\%%~nxf" "%tmpFolder%\%%~nf_p1"

            if exist "%tmpFolder%\%%~nf_p1.png" (
                echo   OK: %%~nf_p1.png
            ) else (
                echo   ERROR: no se genero PNG para %%~nxf
            )
        ) else (
            echo   ERROR: no se pudo copiar %%~nxf a la carpeta de trabajo
        )

        echo.
    )
)

echo Proceso terminado.
endlocal