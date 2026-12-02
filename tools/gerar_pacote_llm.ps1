# Monta (ou atualiza) o pacote de migração para outra LLM em pacote-migracao-llm/.
# Copia o código-fonte, o build, as planilhas vazias, o design system e o guia; os textos do pacote
# (LEIA-ME, prompts e contexto) ficam na própria pasta e não são tocados aqui.
# Uso: powershell -ExecutionPolicy Bypass -File tools\gerar_pacote_llm.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$pkg = Join-Path $root 'pacote-migracao-llm'

$copias = @(
  @('src\template.html', 'codigo\src\template.html'),
  @('src\core.js', 'codigo\src\core.js'),
  @('build.py', 'codigo\build.py'),
  @('package.json', 'codigo\package.json'),
  @('tools\build.ps1', 'codigo\tools\build.ps1'),
  @('tools\gerar_planilhas_modelo.ps1', 'codigo\tools\gerar_planilhas_modelo.ps1'),
  @('README.md', 'codigo\README.md'),
  @('pacote-nova-pod\Financeiro\Database.xlsx', 'planilhas-modelo\Database.xlsx'),
  @('pacote-nova-pod\Financeiro\Config.xlsx', 'planilhas-modelo\Config.xlsx'),
  @('design-system\air\README.md', 'design-system\README.md'),
  @('design-system\air\tokens.css', 'design-system\tokens.css'),
  @('design-system\air\tokens.json', 'design-system\tokens.json'),
  @('design-system\air\design-system.json', 'design-system\design-system.json'),
  @('pacote-nova-pod\Financeiro\Guia_do_Time_Gestao_Financeira.pdf', 'referencia\Guia_do_Time_Gestao_Financeira.pdf'),
  @('docs\guia-nova-pod\guia.html', 'referencia\guia-do-time-fonte.html'),
  @('pacote-nova-pod\Financeiro\Gestao_Financeira_Projetos.html', 'referencia\Gestao_Financeira_Projetos.html')
)
foreach ($c in $copias) {
  $de = Join-Path $root $c[0]; $para = Join-Path $pkg $c[1]
  if (-not (Test-Path $de)) { Write-Warning "não encontrei $($c[0])"; continue }
  New-Item -ItemType Directory -Force (Split-Path -Parent $para) | Out-Null
  Copy-Item $de $para -Force
}
$commit = (git -C $root log -1 --format='%h %ad' --date=short) 2>$null
Set-Content -Path (Join-Path $pkg 'codigo\VERSAO.txt') -Value "Código copiado do commit $commit em $(Get-Date -Format 'dd/MM/yyyy HH:mm')." -Encoding UTF8
Get-ChildItem $pkg -Recurse -File | ForEach-Object { '{0,8:N0} KB  {1}' -f ($_.Length / 1KB), $_.FullName.Substring($pkg.Length + 1) }
