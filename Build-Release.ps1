param([Parameter(Mandatory)] [string] $Directory)

$ErrorActionPreference = 'Stop'
$releasePath = [IO.Path]::GetFullPath($Directory)
if ([IO.Directory]::Exists($releasePath) -or [IO.File]::Exists($releasePath)) {
    throw "The publish destination already exists: $releasePath"
}

$project = Join-Path $PSScriptRoot 'src\Fearless.Desktop\Fearless.Desktop.csproj'
dotnet publish $project -c Release -r win-x64 --self-contained true -o $releasePath `
    -p:RuntimeFrameworkVersion=10.0.16 -p:CopyOutputSymbolsToPublishDirectory=false -p:NuGetLockFilePath=obj/publish.packages.lock.json
if ($LASTEXITCODE -ne 0) {
    throw "dotnet publish failed with exit code $LASTEXITCODE"
}

Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'licenses') -Destination $releasePath -Recurse
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'LICENSE') -Destination $releasePath
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'docs\操作说明.md') -Destination $releasePath
"Published: $releasePath"
