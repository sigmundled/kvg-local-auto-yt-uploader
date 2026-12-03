#requires -RunAsAdministrator
$ErrorActionPreference = "Stop"

$secureInput = Read-Host "Enter authorized VPN IPv4 addresses separated by commas" -AsSecureString
$bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureInput)
try {
    $plainInput = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
}
finally {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    $secureInput.Dispose()
}

$addresses = @(
    $plainInput -split '[,\s;]+' |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ }
)
$plainInput = $null

if ($addresses.Count -eq 0) {
    throw "At least one IPv4 address is required."
}

$normalizedAddresses = foreach ($address in $addresses) {
    $parsed = $null
    if (-not [System.Net.IPAddress]::TryParse($address, [ref]$parsed) -or
        $parsed.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) {
        throw "The input must contain IPv4 addresses only. No policy was saved."
    }
    $parsed.ToString()
}

$addresses = @($normalizedAddresses | Select-Object -Unique)
$policyPath = "HKLM:\SOFTWARE\Kverneland\AutoYouTubeUploader"
New-Item -Path $policyPath -Force | Out-Null
New-ItemProperty `
    -Path $policyPath `
    -Name "AllowedIPv4" `
    -PropertyType MultiString `
    -Value $addresses `
    -Force | Out-Null

Write-Host "Network access policy saved for $($addresses.Count) address(es). Values were not displayed."
