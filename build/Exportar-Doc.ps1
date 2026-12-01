# =====================================================================
#  Exportar-Doc.ps1 - regenera las partes automáticas de README.md, en
#  español, y de README_EN.md, en inglés (EF-14), con la redacción del libro:
#    <!-- ISA:INICIO --> ... <!-- ISA:FIN -->                    tabla de la ISA
#    <!-- TRAZA:INICIO --> ... <!-- TRAZA:FIN -->                traza del programa demo
#    <!-- MICROPALABRA:INICIO --> ... <!-- MICROPALABRA:FIN -->  especificación de la micro-palabra
#    <!-- ECUACIONES:INICIO --> ... <!-- ECUACIONES:FIN -->      ecuación de activación de cada bit (EF-29)
#  Todas salen del propio VBA del libro (Doc_IsaMarkdown, Doc_TrazaMarkdown,
#  Doc_ControlMarkdown y Doc_EcuacionesMarkdown, con el idioma como
#  argumento), así que no pueden desincronizarse del código. Un README cuyo
#  nombre acaba en _EN recibe las tablas en inglés; los demás, en español.
#  La sección 22 de Verificar.ps1 compara la micro-palabra de README.md; la
#  49, las tres primeras tablas de README_EN.md, y la 55, las ecuaciones de
#  los dos. Comprobar-Docs.ps1 revisa que no queden términos en español en
#  las inglesas. El libro no se guarda.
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

# las tres tablas en los dos idiomas: 'es' para README.md y 'en' para README_EN.md
$tablas = @{}
$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$RaizProyecto\vba" }
    # sin «Animar datos»: la traza del ejemplo 1 es la misma y tarda segundos
    # en vez de minutos (el libro no se guarda)
    Set-Valor $wb.Worksheets.Item('_CPU').Range('B24') $false
    foreach ($idioma in 'es', 'en') {
        $tablas[$idioma] = @{
            ISA          = [string]$ctx.App.Run('Doc_IsaMarkdown', $idioma)
            TRAZA        = [string]$ctx.App.Run('Doc_TrazaMarkdown', '1. Multiplicación por sumas sucesivas', 100, $idioma)
            MICROPALABRA = [string]$ctx.App.Run('Doc_ControlMarkdown', $idioma)
            ECUACIONES   = [string]$ctx.App.Run('Doc_EcuacionesMarkdown', $idioma)
        }
    }
    $wb.Close($false)
} finally {
    Cerrar-ExcelPropio $ctx
}
foreach ($idioma in 'es', 'en') { if ($tablas[$idioma].TRAZA -like 'ERR*') { throw "Traza ($idioma): $($tablas[$idioma].TRAZA)" } }

foreach ($r in $Readme) {
    $idioma = if ([IO.Path]::GetFileNameWithoutExtension($r) -like '*_EN') { 'en' } else { 'es' }
    $md = [IO.File]::ReadAllText($r, [Text.UTF8Encoding]::new($false))
    foreach ($marca in 'ISA', 'TRAZA', 'MICROPALABRA', 'ECUACIONES') { $md = Reemplazar $md $marca ($tablas[$idioma][$marca] -replace "`r", '') }
    [IO.File]::WriteAllText($r, $md, [Text.UTF8Encoding]::new($false))
    $t = $tablas[$idioma]
    Write-Host ("{0} ({1}) actualizado: {2} filas de ISA, traza de {3} lineas, micro-palabra de {4} lineas, ecuaciones de {5} lineas." -f (Split-Path -Leaf $r), $idioma, ($t.ISA -split "`n").Count, ($t.TRAZA -split "`n").Count, ($t.MICROPALABRA -split "`n").Count, ($t.ECUACIONES -split "`n").Count)
}
