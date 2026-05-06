# Deploy.ps1 — Build, package, sign et installe l'extension CmdPal Outlook
# Usage: .\Deploy.ps1

$root     = $PSScriptRoot
$proj     = "$root\OutlookUnreadMail\OutlookUnreadMail.csproj"
$pub      = "$root\OutlookUnreadMail\publish"
$manifest = "$root\OutlookUnreadMail\Package.appxmanifest"
$msix     = "$root\OutlookUnreadMail.msix"
$pfx      = "$root\DevCert.pfx"
$pkgName  = "OutlookUnreadMailExtension"
$makeappx = "C:\Users\cotda05\.nuget\packages\microsoft.windows.sdk.buildtools\10.0.26100.1742\bin\10.0.26100.0\x64\makeappx.exe"
$signtool = "C:\Users\cotda05\.nuget\packages\microsoft.windows.sdk.buildtools\10.0.26100.1742\bin\10.0.26100.0\x64\signtool.exe"
$makepri  = "C:\Users\cotda05\.nuget\packages\microsoft.windows.sdk.buildtools\10.0.26100.1742\bin\10.0.26100.0\x64\makepri.exe"

# 1. Incrémenter la version dans le manifest (revision++)
$xml = [xml](Get-Content $manifest -Raw)
$ns  = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$ns.AddNamespace("m", "http://schemas.microsoft.com/appx/manifest/foundation/windows10")
$identity = $xml.SelectSingleNode("//m:Identity", $ns)
$ver    = [version]$identity.Version
$newVer = "{0}.{1}.{2}.{3}" -f $ver.Major, $ver.Minor, $ver.Build, ($ver.Revision + 1)
$identity.Version = $newVer
$xml.Save($manifest)
Write-Host "Version -> $newVer"

# 2. Publish
Write-Host "Publication..."
dotnet publish $proj -c Debug --self-contained false -o $pub 2>&1 | Select-Object -Last 3
if ($LASTEXITCODE -ne 0) { Write-Error "Build echoue"; exit 1 }

# 3. Préparer le dossier publish
Copy-Item $manifest "$pub\AppxManifest.xml" -Force
Remove-Item "$pub\Package.appxmanifest","$pub\priconfig.xml" -ErrorAction SilentlyContinue
Remove-Item "$pub\Assets\Assets","$pub\microsoft.system.package.metadata" -Recurse -Force -ErrorAction SilentlyContinue

# 4. Régénérer resources.pri
& $makepri createconfig /cf "$pub\priconfig.xml" /dq fr-CA /o 2>&1 | Out-Null
& $makepri new /pr $pub /cf "$pub\priconfig.xml" /mn "$pub\AppxManifest.xml" /of "$pub\resources.pri" /o 2>&1 | Select-Object -Last 2
Remove-Item "$pub\priconfig.xml" -ErrorAction SilentlyContinue

# 5. Packager + signer
Write-Host "Packaging..."
& $makeappx pack /d $pub /p $msix /o 2>&1 | Select-Object -Last 2
& $signtool sign /fd SHA256 /a /f $pfx /p "dev" $msix 2>&1

# 6. Désinstaller toutes les versions existantes
Write-Host "Desinstallation..."
Get-AppxPackage -Name $pkgName | Remove-AppxPackage -ErrorAction SilentlyContinue
Start-Sleep -Seconds 3

# 7. Installer
Write-Host "Installation $newVer..."
Add-AppxPackage -Path $msix -AllowUnsigned
if ($LASTEXITCODE -ne 0) { Write-Error "Installation echouee"; exit 1 }

# 8. Redémarrer PowerToys
Write-Host "Redemarrage PowerToys..."
Stop-Process -Name "PowerToys" -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2
Start-Process "${env:LOCALAPPDATA}\PowerToys\PowerToys.exe"

Write-Host "=== Deploye $newVer ===" -ForegroundColor Green
