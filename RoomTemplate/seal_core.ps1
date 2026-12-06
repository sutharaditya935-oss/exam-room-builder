# seal_core.ps1 - authenticated encryption core for sealed exam rooms.
# PBKDF2-SHA512 (key stretch from the exam code) + AES-256-CBC + HMAC-SHA512, encrypt-then-MAC.
# No secrets live in this file; it is safe to ship to students.

$script:SealIters = 200000

function New-SealKeys([string]$code, [byte[]]$salt, [int]$iters) {
    $kdf = [System.Security.Cryptography.Rfc2898DeriveBytes]::new(
                $code, $salt, $iters, [System.Security.Cryptography.HashAlgorithmName]::SHA512)
    try { $bytes = $kdf.GetBytes(64) } finally { $kdf.Dispose() }
    return @{ Enc = [byte[]]($bytes[0..31]); Mac = [byte[]]($bytes[32..63]) }
}

function Protect-Sealed([byte[]]$plain, [string]$code) {
    $salt = New-Object byte[] 16
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
    $k = New-SealKeys $code $salt $script:SealIters
    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256; $aes.Key = $k.Enc; $aes.Mode = 'CBC'; $aes.Padding = 'PKCS7'; $aes.GenerateIV()
    $iv = $aes.IV
    $ct = $aes.CreateEncryptor().TransformFinalBlock($plain, 0, $plain.Length)
    $aes.Dispose()
    $hmac = [System.Security.Cryptography.HMACSHA512]::new($k.Mac)
    $mac  = $hmac.ComputeHash($salt + $iv + $ct); $hmac.Dispose()
    return [ordered]@{
        Format = 'SealedExamRoom/1'; Kdf = 'PBKDF2-SHA512'; Iters = $script:SealIters
        Salt = [Convert]::ToBase64String($salt); IV = [Convert]::ToBase64String($iv)
        Data = [Convert]::ToBase64String($ct);  Mac = [Convert]::ToBase64String($mac)
    }
}

# Returns the decrypted bytes, or $null if the code is wrong OR the sealed file was edited.
function Unprotect-Sealed($sealed, [string]$code) {
    $salt = [Convert]::FromBase64String([string]$sealed.Salt)
    $iv   = [Convert]::FromBase64String([string]$sealed.IV)
    $ct   = [Convert]::FromBase64String([string]$sealed.Data)
    $mac  = [Convert]::FromBase64String([string]$sealed.Mac)
    $iters = [int]$sealed.Iters
    $k = New-SealKeys $code $salt $iters
    $hmac = [System.Security.Cryptography.HMACSHA512]::new($k.Mac)
    $calc = $hmac.ComputeHash($salt + $iv + $ct); $hmac.Dispose()
    if ($calc.Length -ne $mac.Length) { return $null }
    $diff = 0; for ($i = 0; $i -lt $mac.Length; $i++) { $diff = $diff -bor ($calc[$i] -bxor $mac[$i]) }
    if ($diff -ne 0) { return $null }                      # wrong code OR tampered file
    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256; $aes.Key = $k.Enc; $aes.Mode = 'CBC'; $aes.Padding = 'PKCS7'; $aes.IV = $iv
    try { $plain = $aes.CreateDecryptor().TransformFinalBlock($ct, 0, $ct.Length) }
    catch { $aes.Dispose(); return $null }
    $aes.Dispose()
    return $plain
}
