@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "folder=C:\Users\Usuario\.n8n-files\facturas"
set "poppler=C:\Users\Usuario\Downloads\Release-25.12.0-0\poppler-25.12.0\Library\bin\pdftoppm.exe"
set "tesseractExe=tesseract"

echo Iniciando proceso en: %folder%
echo.

for %%f in ("%folder%\*.pdf") do (
    echo Procesando: %%~nxf

    rem Limpiar temporales anteriores del mismo archivo
    del /q "%folder%\img_%%~nf-*.png" 2>nul
    del /q "%folder%\tmp_ocr_%%~nf-*.txt" 2>nul
    del /q "%folder%\output_%%~nf.txt" 2>nul

    rem Convertir TODAS las páginas del PDF a PNG a 300 dpi
    "%poppler%" -r 300 -png "%%f" "%folder%\img_%%~nf"

    rem Crear archivo final vacío
    break > "%folder%\output_%%~nf.txt"

    set /a pagina=0

    rem OCR sobre cada página generada
    for %%i in ("%folder%\img_%%~nf-*.png") do (
        if exist "%%~fi" (
            set /a pagina+=1
            echo   OCR pagina !pagina!: %%~nxi

            "%tesseractExe%" "%%~fi" "%folder%\tmp_ocr_%%~nf-!pagina!" -l spa --psm 6 >nul 2>&1

            if exist "%folder%\tmp_ocr_%%~nf-!pagina!.txt" (
                >> "%folder%\output_%%~nf.txt" echo ===== PAGINA !pagina! =====
                type "%folder%\tmp_ocr_%%~nf-!pagina!.txt" >> "%folder%\output_%%~nf.txt"
                >> "%folder%\output_%%~nf.txt" echo.
                >> "%folder%\output_%%~nf.txt" echo.
            ) else (
                >> "%folder%\output_%%~nf.txt" echo ===== PAGINA !pagina! =====
                >> "%folder%\output_%%~nf.txt" echo [ERROR OCR EN ESTA PAGINA]
                >> "%folder%\output_%%~nf.txt" echo.
                echo   ERROR: Tesseract no genero texto para la pagina !pagina!
            )
        )
    )

    if !pagina! gtr 0 (
        echo OCR completado: output_%%~nf.txt
    ) else (
        echo ERROR: Poppler no genero imagenes para %%~nxf
    )

    rem Borrar temporales
    del /q "%folder%\img_%%~nf-*.png" 2>nul
    del /q "%folder%\tmp_ocr_%%~nf-*.txt" 2>nul

    echo.
)

echo Proceso terminado
endlocal