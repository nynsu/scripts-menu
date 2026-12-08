param(
    [string]$RaizArg
)

$ErrorActionPreference = "Stop"

# Carrega PdfSharp.dll da mesma pasta do script
$dllPath = Join-Path $PSScriptRoot "PdfSharp.dll"
if (-not (Test-Path $dllPath)) {
    throw "Biblioteca PdfSharp.dll nao encontrada em: $dllPath"
}
Add-Type -Path $dllPath

function Normalize-Text {
    param([string]$Texto)
    $nfkd = $Texto.Normalize([System.Text.NormalizationForm]::FormKD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $nfkd.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark -and [char]::IsLetterOrDigit($ch)) {
            [void]$sb.Append([char]::ToLowerInvariant($ch))
        }
    }
    return $sb.ToString()
}

function Get-Similarity {
    param([string]$A, [string]$B)
    $n = $A.Length
    $m = $B.Length
    if ($n -eq 0 -and $m -eq 0) { return 1.0 }
    if ($n -eq 0 -or $m -eq 0) { return 0.0 }

    $d = New-Object 'int[,]' ($n + 1), ($m + 1)
    for ($i = 0; $i -le $n; $i++) { $d[$i, 0] = $i }
    for ($j = 0; $j -le $m; $j++) { $d[0, $j] = $j }

    for ($i = 1; $i -le $n; $i++) {
        for ($j = 1; $j -le $m; $j++) {
            $cost = if ($A[$i - 1] -eq $B[$j - 1]) { 0 } else { 1 }
            $del = $d[($i - 1), $j] + 1
            $ins = $d[$i, ($j - 1)] + 1
            $sub = $d[($i - 1), ($j - 1)] + $cost
            $d[$i, $j] = [Math]::Min($del, [Math]::Min($ins, $sub))
        }
    }
    $maxLen = [Math]::Max($n, $m)
    return 1.0 - ($d[$n, $m] / [double]$maxLen)
}

function Find-UniqueFile {
    param(
        [string]$Pasta,
        [string]$Extensao
    )
    $arquivos = @(Get-ChildItem -Path $Pasta -File | Where-Object {
        $_.Extension -ieq $Extensao -and -not $_.Name.StartsWith("~$")
    })
    if ($arquivos.Count -eq 0) {
        throw "Nenhum arquivo $Extensao encontrado em: $Pasta"
    }
    if ($arquivos.Count -gt 1) {
        $nomes = ($arquivos | ForEach-Object { $_.Name }) -join ", "
        throw "Mais de um arquivo $Extensao encontrado em ${Pasta}: $nomes"
    }
    return $arquivos[0].FullName
}

function Select-PdfManual {
    param(
        $Pdfs,
        [string]$Contexto
    )
    Write-Host "`nSelecione o PDF de dimensionamento em REF para '$Contexto':"
    for ($i = 0; $i -lt $Pdfs.Count; $i++) {
        Write-Host ("  [{0}] {1}" -f ($i + 1), $Pdfs[$i].Name)
    }
    while ($true) {
        $resp = (Read-Host "Digite o numero correspondente").Trim()
        $num = 0
        if ([int]::TryParse($resp, [ref]$num) -and $num -ge 1 -and $num -le $Pdfs.Count) {
            return $Pdfs[$num - 1].FullName
        }
        Write-Host "Opcao invalida. Tente novamente."
    }
}

function Find-Dimensionamento {
    param(
        [string]$PastaRef,
        [string]$NomeAldeia
    )
    $pdfs = @(Get-ChildItem -Path $PastaRef -File | Where-Object {
        $_.Extension -ieq ".pdf" -and -not $_.Name.StartsWith("~$")
    } | Sort-Object Name)

    if ($pdfs.Count -eq 0) {
        throw "Nenhum PDF encontrado em REF: $PastaRef"
    }

    if ([string]::IsNullOrEmpty($NomeAldeia)) {
        $preferidos = @($pdfs | Where-Object { $_.BaseName -match "dimensionamento" })
        $candidatos = if ($preferidos.Count -gt 0) { $preferidos } else { $pdfs }
        if ($candidatos.Count -eq 1) {
            return $candidatos[0].FullName
        }
        return (Select-PdfManual -Pdfs $candidatos -Contexto "projeto")
    }

    $alvo = Normalize-Text -Texto $NomeAldeia
    $melhorPdf = $null
    $melhorScore = 0.0

    foreach ($pdf in $pdfs) {
        $baseStem = $pdf.BaseName -replace '(_|-|\s)Dimensionamento$', ''
        $candNorm = Normalize-Text -Texto $baseStem
        if ($candNorm -eq $alvo) {
            return $pdf.FullName
        }
        $score = Get-Similarity -A $alvo -B $candNorm
        if ($score -gt $melhorScore) {
            $melhorScore = $score
            $melhorPdf = $pdf
        }
    }

    if ($null -ne $melhorPdf -and $melhorScore -ge 0.75) {
        return $melhorPdf.FullName
    }

    return (Select-PdfManual -Pdfs $pdfs -Contexto $NomeAldeia)
}

function Confirm-Generation {
    param([string]$ArquivoSaida)
    if (-not (Test-Path $ArquivoSaida)) {
        return $true
    }
    $nome = Split-Path $ArquivoSaida -Leaf
    while ($true) {
        $resp = (Read-Host "O arquivo '$nome' ja existe. Sobrescrever (S) ou pular (N)? [S/N]").Trim().ToLower()
        if ($resp -in @("s", "sim")) { return $true }
        if ($resp -in @("n", "nao", "não")) {
            Write-Host "Pulando $nome.`n"
            return $false
        }
        Write-Host "Resposta invalida. Digite S para sobrescrever ou N para pular."
    }
}

function Close-WordApp {
    param([ref]$WordAppRef)
    if ($null -ne $WordAppRef.Value) {
        try {
            $WordAppRef.Value.Quit($false) | Out-Null
        } catch {
        }
        try {
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($WordAppRef.Value) | Out-Null
        } catch {
        }
        $WordAppRef.Value = $null
    }
}

function Convert-DocxToPdf {
    param(
        [ref]$WordAppRef,
        [string]$DocxPath,
        [string]$PdfPath,
        [string]$TmpDir,
        [string]$Prefixo
    )
    # Copia para pasta temporaria local com nome curto para evitar bloqueios
    # do OneDrive/SharePoint e limites de tamanho de caminho do Word.
    $tmpDocx = Join-Path $TmpDir ($Prefixo + "_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + "_in.docx")
    Copy-Item -LiteralPath $DocxPath -Destination $tmpDocx -Force
    try {
        Set-ItemProperty -LiteralPath $tmpDocx -Name IsReadOnly -Value $false -ErrorAction SilentlyContinue
    } catch {
    }

    $tentativa = 0
    while ($true) {
        $tentativa++
        if ($null -eq $WordAppRef.Value) {
            $WordAppRef.Value = New-Object -ComObject Word.Application
            $WordAppRef.Value.Visible = $false
            $WordAppRef.Value.DisplayAlerts = 0
        }

        $doc = $null
        try {
            $doc = $WordAppRef.Value.Documents.Open($tmpDocx, $false, $true, $false)
            $doc.SaveAs2([ref]$PdfPath, [ref]17)
            return
        } catch {
            Close-WordApp -WordAppRef $WordAppRef
            if ($tentativa -ge 2) {
                throw
            }
            Start-Sleep -Milliseconds 500
        } finally {
            if ($null -ne $doc) {
                try { $doc.Close($false) | Out-Null } catch {}
                try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
            }
        }
    }
}

function Merge-Pdfs {
    param(
        [string[]]$OrdemPdfs,
        [string]$ArquivoSaida,
        [string[]]$NomesExibicao = @()
    )
    $outputDoc = New-Object PdfSharp.Pdf.PdfDocument
    try {
        for ($idx = 0; $idx -lt $OrdemPdfs.Count; $idx++) {
            $pdfPath = $OrdemPdfs[$idx]
            $nomeExibicao = if ($idx -lt $NomesExibicao.Count -and $NomesExibicao[$idx]) {
                $NomesExibicao[$idx]
            } else {
                Split-Path $pdfPath -Leaf
            }
            Write-Host "Adicionando: $nomeExibicao"
            $inputDoc = [PdfSharp.Pdf.IO.PdfReader]::Open($pdfPath, [PdfSharp.Pdf.IO.PdfDocumentOpenMode]::Import)
            try {
                for ($i = 0; $i -lt $inputDoc.PageCount; $i++) {
                    $outputDoc.AddPage($inputDoc.Pages[$i]) | Out-Null
                }
            } finally {
                $inputDoc.Dispose()
            }
        }
        $outputDoc.Save($ArquivoSaida)
        Write-Host "Salvo em: $ArquivoSaida`n"
    } finally {
        $outputDoc.Dispose()
    }
}

function Invoke-ProcessSet {
    param(
        [string]$PastaEle,
        [string]$PastaSpda,
        [string]$PastaRef,
        [string]$PastaSaida,
        [string]$NomeAldeia,
        [string]$TmpDir,
        [ref]$WordAppRef
    )
    $processouAlgo = $false
    $saidaEle = Join-Path $PastaSaida "ELE.pdf"
    $saidaSpd = Join-Path $PastaSaida "SPD.pdf"

    Write-Host "=== ELE.pdf ==="
    try {
        $pdfEle = Find-UniqueFile -Pasta $PastaEle -Extensao ".pdf"
        $docxEle = Find-UniqueFile -Pasta $PastaEle -Extensao ".docx"
        $dimPdf = Find-Dimensionamento -PastaRef $PastaRef -NomeAldeia $NomeAldeia
        if (Confirm-Generation -ArquivoSaida $saidaEle) {
            if (-not (Test-Path $PastaSaida)) {
                New-Item -ItemType Directory -Path $PastaSaida -Force | Out-Null
            }
            $docxEleNome = [System.IO.Path]::GetFileNameWithoutExtension($docxEle)
            $docxElePdf = Join-Path $TmpDir ("ele_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + "_out.pdf")
            Write-Host "Convertendo DOCX -> PDF: $(Split-Path $docxEle -Leaf)"
            Convert-DocxToPdf -WordAppRef $WordAppRef -DocxPath $docxEle -PdfPath $docxElePdf -TmpDir $TmpDir -Prefixo "ele"
            Merge-Pdfs `
                -OrdemPdfs @($pdfEle, $docxElePdf, $dimPdf) `
                -NomesExibicao @((Split-Path $pdfEle -Leaf), "ele_$docxEleNome.pdf", (Split-Path $dimPdf -Leaf)) `
                -ArquivoSaida $saidaEle
        }
        $processouAlgo = $true
    } catch {
        Write-Host "[AVISO] ELE.pdf pulado: $($_.Exception.Message)`n" -ForegroundColor Yellow
    }

    Write-Host "=== SPD.pdf ==="
    try {
        if (-not (Test-Path $PastaSpda -PathType Container)) {
            throw "Pasta SPDA nao encontrada: $PastaSpda"
        }
        $pdfSpda = Find-UniqueFile -Pasta $PastaSpda -Extensao ".pdf"
        $docxSpda = Find-UniqueFile -Pasta $PastaSpda -Extensao ".docx"
        if (Confirm-Generation -ArquivoSaida $saidaSpd) {
            if (-not (Test-Path $PastaSaida)) {
                New-Item -ItemType Directory -Path $PastaSaida -Force | Out-Null
            }
            $docxSpdaNome = [System.IO.Path]::GetFileNameWithoutExtension($docxSpda)
            $docxSpdaPdf = Join-Path $TmpDir ("spda_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + "_out.pdf")
            Write-Host "Convertendo DOCX -> PDF: $(Split-Path $docxSpda -Leaf)"
            Convert-DocxToPdf -WordAppRef $WordAppRef -DocxPath $docxSpda -PdfPath $docxSpdaPdf -TmpDir $TmpDir -Prefixo "spda"
            Merge-Pdfs `
                -OrdemPdfs @($pdfSpda, $docxSpdaPdf) `
                -NomesExibicao @((Split-Path $pdfSpda -Leaf), "spda_$docxSpdaNome.pdf") `
                -ArquivoSaida $saidaSpd
        }
        $processouAlgo = $true
    } catch {
        Write-Host "[AVISO] SPD.pdf pulado: $($_.Exception.Message)`n" -ForegroundColor Yellow
    }

    return $processouAlgo
}

function Main {
    if ($RaizArg) {
        $raiz = (Resolve-Path $RaizArg).Path
    } else {
        $raiz = (Get-Location).Path
    }

    $pastaEle = Join-Path $raiz "Instalações Elétricas"
    $pastaSpda = Join-Path $raiz "SPDA"
    $pastaRef = Join-Path $raiz "REF"
    $pastaSaida = Join-Path $raiz "Arquivos enviados (PDF)"

    foreach ($p in @($pastaEle, $pastaSpda, $pastaRef)) {
        if (-not (Test-Path $p -PathType Container)) {
            throw "Pasta nao encontrada: $p"
        }
    }

    $subpastasEle = @(Get-ChildItem -Path $pastaEle -Directory | Where-Object {
        -not $_.Name.StartsWith(".") -and -not $_.Name.StartsWith("_")
    } | Sort-Object Name)

    $arquivosDiretosEle = @(Get-ChildItem -Path $pastaEle -File | Where-Object {
        $_.Extension -in @(".pdf", ".docx") -and -not $_.Name.StartsWith("~$")
    })

    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("mp_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null

    $wordApp = $null
    try {
        if ($arquivosDiretosEle.Count -gt 0) {
            $null = Invoke-ProcessSet -PastaEle $pastaEle -PastaSpda $pastaSpda -PastaRef $pastaRef -PastaSaida $pastaSaida -NomeAldeia $null -TmpDir $tmpDir -WordAppRef ([ref]$wordApp)
            Write-Host "Concluido!"
            return
        }

        if ($subpastasEle.Count -eq 0) {
            throw "Nenhum arquivo ou subpasta de aldeia encontrado em: $pastaEle"
        }

        Write-Host "Projeto multi-aldeia detectado ($($subpastasEle.Count) aldeias).`n"
        $sucessos = 0
        foreach ($subEle in $subpastasEle) {
            $aldeia = $subEle.Name
            Write-Host "--------------------------------------------------"
            Write-Host "Aldeia: $aldeia"
            Write-Host "--------------------------------------------------"
            try {
                $ok = Invoke-ProcessSet `
                    -PastaEle $subEle.FullName `
                    -PastaSpda (Join-Path $pastaSpda $aldeia) `
                    -PastaRef $pastaRef `
                    -PastaSaida (Join-Path $pastaSaida $aldeia) `
                    -NomeAldeia $aldeia `
                    -TmpDir $tmpDir `
                    -WordAppRef ([ref]$wordApp)
                if ($ok) { $sucessos++ }
            } catch {
                Write-Host "[AVISO] Aldeia '$aldeia' pulada: $($_.Exception.Message)`n" -ForegroundColor Yellow
            }
        }

        Write-Host "Concluido! $sucessos/$($subpastasEle.Count) aldeia(s) processada(s)."
    } finally {
        Close-WordApp -WordAppRef ([ref]$wordApp)
        if (Test-Path $tmpDir) {
            Remove-Item -Path $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

$exitCode = 0
try {
    Main
} catch {
    Write-Host "`nErro: $($_.Exception.Message)" -ForegroundColor Red
    $exitCode = 1
} finally {
    if ($env:MESCLAR_SEM_PAUSA -ne "1") {
        Read-Host "`nPressione ENTER para sair"
    }
}
exit $exitCode
