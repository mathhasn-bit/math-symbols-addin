# Writes manifest.xml from manifest.template.xml with the https address of the hosted files.
# Usage: .\make-manifest.ps1 -BaseUrl https://example.github.io/math-addin
param([Parameter(Mandatory = $true)][string]$BaseUrl)
$BaseUrl = $BaseUrl.TrimEnd('/')
if ($BaseUrl -notmatch '^https://') { throw 'BaseUrl must start with https://' }
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$text = [IO.File]::ReadAllText((Join-Path $here 'manifest.template.xml'), [Text.Encoding]::UTF8)
$text = $text.Replace('BASE_URL', $BaseUrl)
[IO.File]::WriteAllText((Join-Path $here 'manifest.xml'), $text, (New-Object Text.UTF8Encoding $false))
"manifest.xml -> $BaseUrl"
