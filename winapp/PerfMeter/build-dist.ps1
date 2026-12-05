# Builds the distributable into the output directory (default: C:\prg_exe\PerfMeter).
#   <out>\PerfMeter.exe  - framework-dependent single-file app (needs .NET 8 Desktop Runtime;
#                          if it is missing, the exe itself shows a download prompt)
#   <out>\README.md      - user documentation
#
# Usage:  powershell -ExecutionPolicy Bypass -File build-dist.ps1
#         powershell -ExecutionPolicy Bypass -File build-dist.ps1 -OutDir D:\somewhere

param(
    [string]$OutDir = 'C:\prg_exe\PerfMeter'
)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot

# A running instance locks the exe: ask it to close (it saves its placement on exit).
$running = Get-Process PerfMeter -ErrorAction SilentlyContinue |
    Where-Object { $_.Path -and $_.Path.StartsWith($OutDir, [StringComparison]::OrdinalIgnoreCase) }
if ($running) {
    Write-Host 'Closing the running PerfMeter...'
    Add-Type -Namespace PM -Name U -MemberDefinition @'
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindowW(string c, string n);
[DllImport("user32.dll")] public static extern IntPtr PostMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
'@
    $h = [PM.U]::FindWindowW('PerfMeter.Widget', [NullString]::Value)
    if ($h -ne [IntPtr]::Zero) { [void][PM.U]::PostMessageW($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) } # WM_CLOSE
    $running | Wait-Process -Timeout 10 -ErrorAction SilentlyContinue
}

Write-Host "Output: $OutDir"
Write-Host 'Cleaning output...'
Remove-Item $OutDir -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

Write-Host 'Publishing app (framework-dependent, single file)...'
dotnet publish (Join-Path $root 'PerfMeter.csproj') -c Release -r win-x64 `
    --self-contained false -p:PublishSingleFile=true -o $OutDir | Out-Null
if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed ($LASTEXITCODE)" }

# Ship the user documentation alongside the binary.
Copy-Item (Join-Path $root 'README.md') (Join-Path $OutDir 'README.md') -Force

# Tidy: drop pdbs from the distribution
Get-ChildItem $OutDir -Recurse -Filter *.pdb | Remove-Item -Force

$total = (Get-ChildItem $OutDir -Recurse -File | Measure-Object Length -Sum).Sum
Write-Host ("Done. Output total: {0:N2} MB" -f ($total / 1MB))
Get-ChildItem $OutDir -Recurse -File | ForEach-Object {
    Write-Host ("  {0,8:N2} MB  {1}" -f ($_.Length / 1MB), $_.FullName.Substring($OutDir.Length))
}
