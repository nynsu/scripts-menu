@echo off
setlocal enabledelayedexpansion
if "%~1" neq "" cd /d "%~1"

echo ==================================================
echo   RENOMEADOR AUTOMATICO DE PROJETOS
echo ==================================================
echo Supplied by: Nynsu + Bard
echo.
echo                       #####
echo                      #####
echo                     #####
echo                    ##########
echo                   ##########
echo                          #####
echo                         #####
echo                        #####
echo                       ###
echo                        #
echo.
echo ==================================================
echo HIGH VOLTAGE AUTOMATION // ZERO GROUNDING ERRORS
echo ==================================================
echo Diretorio de execucao: %CD%
echo.

:: ====================================================
:: DETECCAO DE PROJETO SIMPLES vs MULTI-ALDEIA
:: ====================================================
set "PASTA_ELE="
for /d %%D in ("Instala*es El*tricas" "Instalacoes Eletricas" "*El*tricas*") do set "PASTA_ELE=%%D"

set "TEM_ARQ_RAIZ=0"
set "TEM_SUBPASTAS=0"

if defined PASTA_ELE (
    pushd "!PASTA_ELE!"
    for %%F in (*.rvt *.docx *.ifc *.dwg *.pdf *.xlsx) do (
        if exist "%%~F" set "TEM_ARQ_RAIZ=1"
    )
    for /d %%S in (*) do (
        set "SUBNOME=%%~nxS"
        if not "!SUBNOME:~0,1!"=="_" if not "!SUBNOME:~0,1!"=="." set "TEM_SUBPASTAS=1"
    )
    popd
)

if "!TEM_ARQ_RAIZ!"=="0" if "!TEM_SUBPASTAS!"=="1" goto MODO_MULTI_ALDEIA

:: ====================================================
:: MODO 1: PROJETO SIMPLES (1 ALDEIA NA RAIZ)
:: ====================================================
set "DEFAULT_ALDEIA="
set "PERMITIR_PULAR=0"

:: 1a tentativa: extrai do arquivo *_Dimensionamento.pdf na pasta REF
if exist "REF\" (
    for %%F in ("REF\*_Dimensionamento.pdf" "REF\*-Dimensionamento.pdf" "REF\* Dimensionamento.pdf") do (
        if exist "%%~F" if not defined DEFAULT_ALDEIA (
            set "REF_STEM=%%~nF"
            set "REF_STEM=!REF_STEM:_Dimensionamento=!"
            set "REF_STEM=!REF_STEM:-Dimensionamento=!"
            set "REF_STEM=!REF_STEM: Dimensionamento=!"
            if not "!REF_STEM!"=="" set "DEFAULT_ALDEIA=!REF_STEM!"
        )
    )
)

:: 2a tentativa: extrai do ultimo trecho apos "--" da pasta raiz (se nao for LOCAL)
if not defined DEFAULT_ALDEIA (
    for %%I in (".") do set "PASTA_RAIZ=%%~nxI"
    if "!PASTA_RAIZ:--=!" neq "!PASTA_RAIZ!" (
        set "TEMP_NOME=!PASTA_RAIZ:--=|!"
        for %%A in ("!TEMP_NOME:|=" "!") do set "DEFAULT_ALDEIA=%%~A"
        if /i "!DEFAULT_ALDEIA!"=="LOCAL" set "DEFAULT_ALDEIA="
    )
)

call :LER_PARAMETROS
if "!PULAR_ALDEIA!"=="1" goto FIM

call :PROCESSAR_CONJUNTO "!PASTA_ELE!" "SPDA" "Arquivos enviados (PDF)"
goto FIM

:: ====================================================
:: MODO 2: PROJETO MULTI-ALDEIA (SUBPASTAS)
:: ====================================================
:MODO_MULTI_ALDEIA
echo Projeto multi-aldeia detectado em "!PASTA_ELE!".
echo.

for /d %%S in ("!PASTA_ELE!\*") do (
    set "SUBNOME=%%~nxS"
    if not "!SUBNOME:~0,1!"=="_" if not "!SUBNOME:~0,1!"=="." (
        set "SUB_ELE=!PASTA_ELE!\!SUBNOME!"
        set "SUB_SPDA=SPDA\!SUBNOME!"
        set "SUB_CAD=Arquivos enviados (PDF)\!SUBNOME!"

        call :VERIFICAR_TEM_ARQUIVOS "!SUB_ELE!" "!SUB_SPDA!" "!SUB_CAD!"
        if "!TEM_ARQUIVOS!"=="1" (
            echo ==================================================
            echo   ALDEIA ENCONTRADA: !SUBNOME!
            echo ==================================================
            set "DEFAULT_ALDEIA=!SUBNOME!"
            set "PERMITIR_PULAR=1"
            call :LER_PARAMETROS
            if "!PULAR_ALDEIA!"=="1" (
                echo [PULADO] Aldeia "!SUBNOME!" ignorada pelo usuario.
                echo.
            ) else (
                call :PROCESSAR_CONJUNTO "!SUB_ELE!" "!SUB_SPDA!" "!SUB_CAD!"
            )
        ) else (
            echo [PULADO] "!SUBNOME!" nao possui arquivos para renomear.
            echo.
        )
    )
)
goto FIM

:: ====================================================
:: SUB-ROTINA: VERIFICAR SE SUBPASTA TEM ARQUIVOS
:: ====================================================
:VERIFICAR_TEM_ARQUIVOS
set "TEM_ARQUIVOS=0"
for %%P in ("%~1" "%~2") do (
    if exist "%%~P\" (
        pushd "%%~P"
        for %%F in (*.rvt *.docx *.ifc *.dwg *.pdf *.xlsx) do (
            if exist "%%~F" set "TEM_ARQUIVOS=1"
        )
        popd
    )
)
if exist "%~3\" (
    pushd "%~3"
    for %%F in (*.pdf) do (
        if exist "%%~F" set "TEM_ARQUIVOS=1"
    )
    popd
)
goto :eof

:: ====================================================
:: SUB-ROTINA: LER PARAMETROS DA ALDEIA
:: ====================================================
:LER_PARAMETROS
set "PULAR_ALDEIA=0"

:ASK_ALDEIA
set "ALDEIA="
if defined DEFAULT_ALDEIA (
    if "!PERMITIR_PULAR!"=="1" (
        set /p ALDEIA=">Digite o nome/codigo da ALDEIA [ENTER = !DEFAULT_ALDEIA! | P = pular]: "
        if /i "!ALDEIA!"=="P" (
            set "PULAR_ALDEIA=1"
            goto :eof
        )
    ) else (
        set /p ALDEIA=">Digite o nome/codigo da ALDEIA [ENTER = !DEFAULT_ALDEIA!]: "
    )
    if "!ALDEIA!"=="" set "ALDEIA=!DEFAULT_ALDEIA!"
) else (
    set /p ALDEIA=">Digite o nome/codigo da ALDEIA: "
    if "!ALDEIA!"=="" (
        echo [ERRO] O nome/codigo da ALDEIA nao pode ficar em branco!
        echo.
        goto ASK_ALDEIA
    )
)

:ASK_VOLUME
set "VOLUME="
set /p VOLUME=">Digite o VOLUME (ex: 15): "
if "!VOLUME!"=="" (
    echo [ERRO] O VOLUME nao pode ficar em branco!
    echo.
    goto ASK_VOLUME
)
set "CHECK_NUM="
for /f "delims=0123456789" %%A in ("!VOLUME!") do set "CHECK_NUM=%%A"
if defined CHECK_NUM (
    echo [ERRO] Entrada invalida! Digite apenas NUMEROS para o VOLUME.
    echo.
    goto ASK_VOLUME
)

:ASK_ALTURA
set "ALTURA="
set /p ALTURA=">Digite a ALTURA (ex: 6): "
if "!ALTURA!"=="" (
    echo [ERRO] A ALTURA nao pode ficar em branco!
    echo.
    goto ASK_ALTURA
)
set "CHECK_NUM="
for /f "delims=0123456789" %%A in ("!ALTURA!") do set "CHECK_NUM=%%A"
if defined CHECK_NUM (
    echo [ERRO] Entrada invalida! Digite apenas NUMEROS para a ALTURA.
    echo.
    goto ASK_ALTURA
)

:ASK_REDE
set "DEFAULT_REDE="
if exist "REF\_data\inputs_projeto.json" call :DETECTAR_REDE

set "REDE="
if defined DEFAULT_REDE (
    set /p REDE=">Digite o tipo de sistema (ex: RED ou SFV) [ENTER = !DEFAULT_REDE!]: "
    if "!REDE!"=="" set "REDE=!DEFAULT_REDE!"
) else (
    set /p REDE=">Digite o tipo de sistema (ex: RED ou SFV): "
)
if /i "!REDE!"=="RED" set "REDE=RED" & goto REDE_OK
if /i "!REDE!"=="SFV" set "REDE=SFV" & goto REDE_OK

echo [ERRO] Entrada invalida! Digite estritamente RED ou SFV.
echo.
goto ASK_REDE

:REDE_OK
echo.
echo --------------------------------------------------
echo Parametros definidos:
echo - ALDEIA: !ALDEIA!
echo - VOLUME: !VOLUME!
echo - ALTURA: !ALTURA!
echo - REDE: !REDE!
echo --------------------------------------------------
echo.
goto :eof

:: ====================================================
:: SUB-ROTINA: DETECTAR REDE EM REF\_data\inputs_projeto.json
:: Usa Python se disponivel (evita bloqueio de PowerShell em PCs corporativos)
:: ====================================================
:DETECTAR_REDE
python --version > nul 2>&1
if not errorlevel 1 (
    for /f "usebackq delims=" %%R in (`python -c "import json,os,re,sys,unicodedata;N=lambda s:''.join(c.lower() for c in unicodedata.normalize('NFKD',s) if not unicodedata.combining(c) and c.isalnum());d=json.load(open(sys.argv[1],encoding='utf-8-sig'));ps=[(N(re.sub(r'\.pdf$','',re.sub(r'_GEO.*$','',k))),str(v.get('rede','')) if isinstance(v,dict) else '') for k,v in d.items()];av=N(sys.argv[2]);exact=[r for kn,r in ps if kn==av or av.startswith(kn) or kn.startswith(av)];best=max(ps,key=lambda kv:len(os.path.commonprefix([av,kv[0]]))/max(len(av),len(kv[0]),1)) if ps else ('','');r=ps[0][1] if len(ps)==1 else (exact[0] if exact else (best[1] if ps and len(os.path.commonprefix([av,best[0]]))/max(len(av),len(best[0]),1)>=0.6 else ''));rn=N(r);print('RED' if 'concession' in rn else ('SFV' if 'fotovolt' in rn else ''))" "REF\_data\inputs_projeto.json" "!ALDEIA!" 2^>nul`) do set "DEFAULT_REDE=%%R"
    goto :eof
)
for /f "usebackq delims=" %%R in (`powershell -NoProfile -Command "$p='REF\_data\inputs_projeto.json'; $a='!ALDEIA!'; function N($s){$k=$s.Normalize([System.Text.NormalizationForm]::FormKD);$b=New-Object System.Text.StringBuilder;foreach($c in $k.ToCharArray()){if([System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($c)-ne'NonSpacingMark'-and[char]::IsLetterOrDigit($c)){[void]$b.Append([char]::ToLowerInvariant($c))}};$b.ToString()}; $d=Get-Content $p -Raw -Encoding utf8|ConvertFrom-Json; $ps=@($d.PSObject.Properties); $r=''; if($ps.Count -eq 1){$r=$ps[0].Value.rede}elseif($ps.Count -gt 1){$av=N $a;$bs=0;foreach($x in $ps){$kn=N(($x.Name -replace '_GEO.*$','') -replace '\.pdf$',''); if($kn -eq $av -or $av.StartsWith($kn) -or $kn.StartsWith($av)){$r=$x.Value.rede;break}; $cm=0;$ml=[Math]::Min($av.Length,$kn.Length);while($cm -lt $ml -and $av[$cm] -eq $kn[$cm]){$cm++}; $sc=$cm/[double][Math]::Max($av.Length,$kn.Length); if($sc -gt $bs){$bs=$sc;if($sc -ge 0.6){$r=$x.Value.rede}}}}; if($r){$rn=N $r; if($rn -like '*concession*'){'RED'}elseif($rn -like '*fotovolt*'){'SFV'}}" 2^>nul`) do set "DEFAULT_REDE=%%R"
goto :eof

:: ====================================================
:: SUB-ROTINA: RENOMEAR COM RETRY E VERIFICACAO DE ERRO
:: %~1 = Tag | %~2 = Origem | %~3 = Destino
:: ====================================================
:RENOMEAR_ARQUIVO
set "REN_TAG=%~1"
set "REN_ORIG=%~2"
set "REN_DEST=%~3"
ren "!REN_ORIG!" "!REN_DEST!" 2>nul
if errorlevel 1 (
    ping -n 2 127.0.0.1 > nul
    ren "!REN_ORIG!" "!REN_DEST!"
)
if errorlevel 1 (
    echo   [ERRO - !REN_TAG!] Nao foi possivel renomear "!REN_ORIG!" ^(arquivo em uso ou acesso negado^).
) else (
    echo   [OK - !REN_TAG!] "!REN_ORIG! -> !REN_DEST!"
)
goto :eof

:: ====================================================
:: SUB-ROTINA: PROCESSAR AS 3 PASTAS DE UM CONJUNTO
:: %~1 = Pasta ELE | %~2 = Pasta SPDA | %~3 = Pasta Cadernos
:: ====================================================
:PROCESSAR_CONJUNTO
set "DIR_ELE=%~1"
set "DIR_SPDA=%~2"
set "DIR_CAD=%~3"

:: 1. PASTA ELE
if defined DIR_ELE if exist "!DIR_ELE!\" (
    echo Processando pasta "!DIR_ELE!"...
    pushd "!DIR_ELE!"
    for %%F in (*.rvt *.docx *.ifc *.dwg *.pdf *.xlsx) do (
        if exist "%%~F" (
            set "FILENAME=%%~nxF"
            set "EXT=%%~xF"
            set "PROCESSAR=1"

            set "EXT_LABEL="
            if /i "!EXT!"==".rvt" set "EXT_LABEL=RVT"
            if /i "!EXT!"==".docx" set "EXT_LABEL=DOCX"
            if /i "!EXT!"==".ifc" set "EXT_LABEL=IFC"
            if /i "!EXT!"==".dwg" set "EXT_LABEL=DWG"
            if /i "!EXT!"==".pdf" set "EXT_LABEL=PDF"
            if /i "!EXT!"==".xlsx" set "EXT_LABEL=XLSX"

            REM Excecoes para ELE
            if /i "!EXT!"==".pdf" (
                if /i "!FILENAME!"=="B.pdf" set "PROCESSAR=0"
                if /i "!FILENAME!"=="MCA.pdf" set "PROCESSAR=0"
                if /i "!FILENAME!"=="C.pdf" set "PROCESSAR=0"
            )
            if /i "!EXT!"==".xlsx" (
                if /i "!FILENAME!"=="CalculaSolar 2.2.xlsx" set "PROCESSAR=0"
            )

            if "!PROCESSAR!"=="1" (
                if defined EXT_LABEL (
                    set "NOME_NOVO=!ALDEIA!_RES_!VOLUME!_!ALTURA!_!REDE!_ELE_!EXT_LABEL!_R00!EXT!"
                    call :RENOMEAR_ARQUIVO "ELE" "%%~nxF" "!NOME_NOVO!"
                )
            )
        )
    )
    popd
    echo.
) else (
    echo [AVISO] A pasta "!DIR_ELE!" nao foi encontrada em "%CD%".
    echo.
)

:: 2. PASTA SPDA
if exist "!DIR_SPDA!\" (
    echo Processando pasta "!DIR_SPDA!"...
    pushd "!DIR_SPDA!"
    for %%F in (*.rvt *.docx *.ifc *.dwg *.pdf *.xlsx) do (
        if exist "%%~F" (
            set "FILENAME=%%~nxF"
            set "EXT=%%~xF"

            set "EXT_LABEL="
            if /i "!EXT!"==".rvt" set "EXT_LABEL=RVT"
            if /i "!EXT!"==".docx" set "EXT_LABEL=DOCX"
            if /i "!EXT!"==".ifc" set "EXT_LABEL=IFC"
            if /i "!EXT!"==".dwg" set "EXT_LABEL=DWG"
            if /i "!EXT!"==".pdf" set "EXT_LABEL=PDF"
            if /i "!EXT!"==".xlsx" set "EXT_LABEL=XLSX"

            if defined EXT_LABEL (
                set "NOME_NOVO=!ALDEIA!_RES_!VOLUME!_!ALTURA!_SPD_!EXT_LABEL!_R00!EXT!"
                call :RENOMEAR_ARQUIVO "SPD" "%%~nxF" "!NOME_NOVO!"
            )
        )
    )
    popd
    echo.
) else (
    echo [AVISO] A pasta "!DIR_SPDA!" nao foi encontrada em "%CD%".
    echo.
)

:: 3. PASTA Arquivos enviados (PDF)
if exist "!DIR_CAD!\" (
    echo Processando pasta "!DIR_CAD!"...
    pushd "!DIR_CAD!"
    for %%F in (*.pdf) do (
        if exist "%%~F" (
            set "FILENAME=%%~nxF"
            set "TRATADO=0"

            REM Caderno ELE
            if /i "!FILENAME:ELE=!" neq "!FILENAME!" (
                set "NOME_NOVO=!ALDEIA!_CAD_DEF_ELE_R00.pdf"
                call :RENOMEAR_ARQUIVO "CADERNO ELE" "%%~nxF" "!NOME_NOVO!"
                set "TRATADO=1"
            )

            REM Caderno SPD
            if "!TRATADO!"=="0" (
                if /i "!FILENAME:SPD=!" neq "!FILENAME!" (
                    set "NOME_NOVO=!ALDEIA!_CAD_DEF_SPD_R00.pdf"
                    call :RENOMEAR_ARQUIVO "CADERNO SPD" "%%~nxF" "!NOME_NOVO!"
                )
            )
        )
    )
    popd
    echo.
) else (
    echo [AVISO] A pasta "!DIR_CAD!" nao foi encontrada em "%CD%".
    echo.
)
goto :eof

:FIM
:: Atualiza as janelas do Windows Explorer para refletir os novos nomes
powershell -NoProfile -Command "$s = New-Object -ComObject Shell.Application; foreach ($w in $s.Windows()) { try { $w.Refresh() } catch {} }" > nul 2>&1

echo ==================================================
echo                 Processo concluido
echo ==================================================
echo.
pause
