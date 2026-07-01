@echo off
echo ============================================
echo  Gerador de EXE - Tarjamento RT SEG/SER
echo ============================================
echo.

:: Verifica Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERRO: Python nao encontrado. Instale em https://python.org
    pause
    exit /b 1
)

echo [1/4] Instalando dependencias Python...
pip install pyinstaller pdfplumber pypdf reportlab pandas openpyxl pdf2image pillow --quiet

echo.
echo [2/4] Verificando Poppler (necessario para pdf2image)...
where pdftoppm >nul 2>&1
if errorlevel 1 (
    echo.
    echo ATENCAO: Poppler nao encontrado no PATH.
    echo Baixe em: https://github.com/oschwartz10612/poppler-windows/releases
    echo Extraia e adicione a pasta bin ao PATH do sistema, ou coloque o caminho abaixo:
    echo.
    set /p POPPLER_PATH="Caminho da pasta bin do Poppler (deixe vazio para tentar sem): "
) else (
    echo Poppler encontrado OK.
    set POPPLER_PATH=
)

echo.
echo [3/4] Gerando executavel...
pyinstaller --onefile --windowed ^
    --hidden-import=pdfplumber ^
    --hidden-import=pypdf ^
    --hidden-import=reportlab ^
    --hidden-import=pandas ^
    --hidden-import=openpyxl ^
    --hidden-import=pdf2image ^
    --hidden-import=PIL ^
    --name "TarjamentoRT" ^
    processar_rt_gui.pyw

echo.
echo [4/4] Concluido!
if exist dist\TarjamentoRT.exe (
    echo O arquivo EXE esta em: dist\TarjamentoRT.exe
    echo.
    echo IMPORTANTE: Para distribuir o EXE, coloque junto com ele a pasta
    echo             do Poppler (bin\) ou instale o Poppler no computador destino.
    echo             Baixe em: https://github.com/oschwartz10612/poppler-windows/releases
) else (
    echo ERRO: EXE nao foi gerado. Verifique os erros acima.
)
echo.
pause
