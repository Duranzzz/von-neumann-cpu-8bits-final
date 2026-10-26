# =====================================================================
#  Exportar-Doc.ps1 - regenera las partes automáticas de README.md y de
#  README_EN.md (las mismas tablas en los dos, con la redacción del libro):
#    <!-- ISA:INICIO --> ... <!-- ISA:FIN -->        tabla de la ISA
#    <!-- TRAZA:INICIO --> ... <!-- TRAZA:FIN -->    traza del programa demo
#  y, solo en los README que tengan sus marcadores (README.md; el inglés
#  lleva la tabla traducida), la especificación de la micro-palabra:
#    <!-- MICROPALABRA:INICIO --> ... <!-- MICROPALABRA:FIN -->
#  Todas salen del propio VBA del libro, así que no pueden desincronizarse
#  del código; la sección 22 de Verificar.ps1 compara la última con
#  Doc_ControlMarkdown. El libro no se guarda.
# =====================================================================
param(
    [string]$Libro = '',
    [string[]]$Readme = @((Join-Path (Split-Path -Parent $PSScriptRoot) 'README.md'), (Join-Path (Split-Path -Parent $PSScriptRoot) 'README_EN.md')),
    [switch]$RecargarVba
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

function Reemplazar([string]$texto, [string]$marca, [string]$contenido) {
    $ini = "<!-- $($marca):INICIO -->"; $fin = "<!-- $($marca):FIN -->"
    $a = $texto.IndexOf($ini); $b = $texto.IndexOf($fin)
    if ($a -lt 0 -or $b -lt 0) { throw "Faltan los marcadores $ini / $fin en el README" }
    return $texto.Substring(0, $a + $ini.Length) + "`n" + $contenido.Trim() + "`n" + $texto.Substring($b)
}

$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$RaizProyecto\vba" }
    $isa = [string]$ctx.App.Run('Doc_IsaMarkdown')
    $traza = [string]$ctx.App.Run('Doc_TrazaMarkdown', '1. Multiplicación por sumas sucesivas', 100)
    $control = [string]$ctx.App.Run('Doc_ControlMarkdown')
    $wb.Close($false)
} finally {
    Cerrar-ExcelPropio $ctx
}
if ($traza -like 'ERR*') { throw "Traza: $traza" }

foreach ($r in $Readme) {
    $md = [IO.File]::ReadAllText($r, [Text.UTF8Encoding]::new($false))
    $md = Reemplazar $md 'ISA' ($isa -replace "`r", '')
    $md = Reemplazar $md 'TRAZA' ($traza -replace "`r", '')
    $conMicro = $md.Contains('<!-- MICROPALABRA:INICIO -->')
    if ($conMicro) { $md = Reemplazar $md 'MICROPALABRA' ($control -replace "`r", '') }
    [IO.File]::WriteAllText($r, $md, [Text.UTF8Encoding]::new($false))
    Write-Host "$(Split-Path -Leaf $r) actualizado: $(($isa -split "`n").Count) filas de ISA, traza de $(($traza -split "`n").Count) lineas$(if ($conMicro) { ", micro-palabra de $(($control -split "`n").Count) lineas" })."
}
