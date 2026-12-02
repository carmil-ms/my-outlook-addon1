#Requires -RunAsAdministrator

[CmdletBinding()]
param(
    [ValidatePattern('^[0-9a-fA-F]{40}$')]
    [string]$ExpectedThumbprint = 'FD00D835985A8E7E1F27345165BD97561F59CED8'
)

$ErrorActionPreference = 'Stop'

Start-Transcript -Path (Join-Path $env:TEMP 'Repair-LocalHttps.log') -Append | Out-Null
try {
    $binding = (& netsh.exe http show sslcert 'ipport=0.0.0.0:44300') -join "`n"
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not read the existing certificate binding for port 44300.'
    }
    $hashMatch = [regex]::Match($binding, 'Certificate Hash\s*:\s*([0-9a-fA-F]+)')
    $appMatch = [regex]::Match($binding, 'Application ID\s*:\s*(\{[0-9a-fA-F-]+\})')
    if (-not $hashMatch.Success -or -not $appMatch.Success) {
        throw 'Could not identify the existing certificate and application ID. No binding was changed.'
    }
    if ($hashMatch.Groups[1].Value -ne $ExpectedThumbprint) {
        throw 'The certificate binding has changed since diagnosis. Inspect it before attempting another repair.'
    }

    $certificate = New-SelfSignedCertificate `
        -DnsName 'localhost' `
        -Type SSLServerAuthentication `
        -CertStoreLocation 'Cert:\LocalMachine\My' `
        -FriendlyName 'Outlook add-in localhost HTTPS (44300)' `
        -Provider 'Microsoft RSA SChannel Cryptographic Provider' `
        -KeyAlgorithm RSA `
        -KeyLength 2048 `
        -KeySpec KeyExchange `
        -KeyExportPolicy NonExportable `
        -HashAlgorithm SHA256 `
        -NotBefore (Get-Date).AddMinutes(-5) `
        -NotAfter (Get-Date).AddYears(1)

    $key = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
    if ($null -eq $key) {
        throw "The new certificate has no usable RSA private key: $($certificate.Thumbprint)"
    }
    $key.Dispose()

    $publicCertificatePath = Join-Path $PSScriptRoot 'localhost.cer'
    Export-Certificate -Cert $certificate -FilePath $publicCertificatePath -Force | Out-Null

    # Update this port in place, retaining the existing IIS Express application ID.
    & netsh.exe http update sslcert 'ipport=0.0.0.0:44300' `
        "certhash=$($certificate.Thumbprint)" `
        "appid=$($appMatch.Groups[1].Value)" `
        'certstorename=MY'
    if ($LASTEXITCODE -ne 0) {
        throw "The binding update failed. The new certificate remains in LocalMachine\My: $($certificate.Thumbprint)"
    }

    Write-Host "Port 44300 now uses certificate $($certificate.Thumbprint)."
    Write-Host "Public certificate: $publicCertificatePath"
    Write-Host 'The private key is non-exportable and remains in the Windows certificate store.'
    Write-Host 'Import the public certificate into the intended user account Root store, then verify HTTPS.'
} finally {
    Stop-Transcript | Out-Null
}
