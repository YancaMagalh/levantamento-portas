
# ====================================================================================
# Script criado por: Yanca Magalhaes
# Função: Coletar conexões em estado de escuta (LISTEN) e exportar para Excel
# Requer: Módulo ImportExcel (https://github.com/dfinke/ImportExcel)
# ====================================================================================

# Verifica se o módulo ImportExcel está instalado
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

# Coleta os dados de conexões escutando
$dados = Get-NetTCPConnection -State Listen | ForEach-Object {
    $proc = Get-Process -Id $_.OwningProcess -ErrorAction SilentlyContinue
    [PSCustomObject]@{
        Porta      = $_.LocalPort
        PID        = $_.OwningProcess
        Aplicacao  = if ($proc) { $proc.ProcessName } else { "Desconhecido" }
    }
}

# Define o caminho para salvar na área de trabalho
$desktop = [Environment]::GetFolderPath("Desktop")
$caminhoArquivo = Join-Path $desktop "levantamento_portas.xlsx"

# Exporta para Excel
$dados | Export-Excel -Path $caminhoArquivo -AutoSize -WorksheetName "Portas"

Write-Output "Arquivo XLSX gerado com sucesso em: $caminhoArquivo"
