[CmdletBinding()]
param(
    [switch]$SkipInstallerValidate,
    [switch]$SourceOnly,
    [string]$DenyListPath = '',
    [string]$PrivateProfilePath = (Join-Path $env:APPDATA 'Okely\OfficeFormaters\OfficeProfile.ini')
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$findings = New-Object System.Collections.Generic.List[string]

function Add-Finding([string]$File, [string]$Category, [string]$Detail) {
    $findings.Add("[$Category] $File : $Detail")
}

Write-Host '=== OKO Validation & Deep Clean-Room Audit ==='

# 1. Run installer validation-only mode (read-only; zero registry/filesystem writes)
$setupExe = Join-Path $RepoRoot 'dist\OKOSetup.exe'
if (-not $SkipInstallerValidate -and -not $SourceOnly) {
    if (-not (Test-Path $setupExe)) {
        Add-Finding $setupExe 'MissingArtifact' 'dist\OKOSetup.exe does not exist. Run scripts\build.ps1 first.'
    } else {
        Write-Host 'Running OKOSetup.exe --validate...'
        & $setupExe --validate
        if ($LASTEXITCODE -ne 0) {
            Add-Finding $setupExe 'InstallerValidation' "OKOSetup.exe --validate exited with code $LASTEXITCODE."
        }
    }
}

# Patterns forbidden in source, binaries, installers, archives, and Office metadata
$currentUserName = $env:USERNAME
$textPatterns = @(
    @{ Name = 'AbsoluteUserPath'; Regex = '(?i)[A-Z]:\\Users\\[^\\/:*?"<>|\r\n]+' },
    @{ Name = 'FileUriAbsolutePath'; Regex = '(?i)file:/+[A-Z]:/' },
    @{ Name = 'TenantGuidHeader'; Regex = '(?i)(?:tenant[_-]?id|directory[_-]?id)\s*[:=]\s*[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}' },
    @{ Name = 'SensitivityLabel'; Regex = '(?i)(?:MSIP_Label_|<[^>]*SensitivityLabel|Confidential\s*-\s*Internal|Internal\s*Use\s*Only|Strictly\s*Confidential)' },
    @{ Name = 'HardcodedSecret'; Regex = '(?i)(?:ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|-----BEGIN (?:RSA |EC )?PRIVATE KEY-----)' },
    @{ Name = 'RealEmailAddress'; Regex = '(?i)[A-Z0-9._%+-]+@(?!example\.invalid(?![A-Z0-9.-])|users\.noreply\.github\.com(?![A-Z0-9.-]))[A-Z0-9.-]+\.[A-Z]{2,}' },
    @{ Name = 'TrademarkLegacyName'; Regex = ('(?i)\b' + 'Okely' + '\s+' + 'Office\b') }
)
if ($currentUserName -and $currentUserName.Length -ge 3) {
    $escapedUser = [Regex]::Escape($currentUserName)
    $textPatterns += @{ Name = 'LocalMachineUsername'; Regex = "(?i)\b$escapedUser\b" }
}

# Private audit inputs remain outside the repository and are never packaged or logged verbatim.
$privateTerms = New-Object System.Collections.Generic.List[string]
$profilePathsToCheck = @()
if ($PSBoundParameters.ContainsKey('PrivateProfilePath')) {
    if ($PrivateProfilePath) { $profilePathsToCheck += $PrivateProfilePath }
} else {
    $profilePathsToCheck += @(
        (Join-Path $env:LOCALAPPDATA 'OKO\profile.json'),
        (Join-Path $env:LOCALAPPDATA 'OKO\OfficeProfile.ini'),
        (Join-Path $env:LOCALAPPDATA ('Okely' + 'Office\profile.json')),
        (Join-Path $env:LOCALAPPDATA ('Okely' + 'Office\OfficeProfile.ini')),
        $PrivateProfilePath
    )
}
foreach ($privatePath in (@($DenyListPath) + $profilePathsToCheck)) {
    if ($privatePath -and [IO.Path]::GetFullPath($privatePath).StartsWith($RepoRoot.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Private audit inputs must be outside the repository.'
    }
}
if ($DenyListPath) {
    $privateData = Get-Content -LiteralPath $DenyListPath -Raw | ConvertFrom-Json
    foreach ($term in $privateData.terms) {
        if ([string]$term -and ([string]$term).Length -ge 3) { $privateTerms.Add([string]$term) }
    }
}

$neutralSampleHexes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
foreach ($nh in @(
    '000000','FFFFFF','1E3A5F','2B6CB0','FEF3C7','1A202C','EDF2F7','0D9488','166534','991B1B','111827','CBD5E1','64748B','EFF6FF','DCFCE7','F0FDFA','CCFBF1','F8FAFC','FEF9C3','FEE2E2','854D0E','15803D','1D4ED8',
    '0E2841','156082','E97132','196B24','0F9ED5','A02B93','4EA72E','E8E8E8','262626','595959','D8D8D8','F2F2F2','DBE9F7','153D64','C1E4F5','FAE2D6','7F340D','C1F0C8','CAEDFB','D9F2D0','C00000','FFF2CC','7F6000','FFC7CE','9C0006'
)) {
    [void]$neutralSampleHexes.Add($nh)
}
$genericLabels = @('primary','accent','highlight','dark accent','light accent','bright accent','positive','negative','ink','paper','brand colours','profile colours','sample brand colours','office theme colours','dark blue','ice blue','navy','charcoal','mist','teal','dark','light','bright','blue','green','red','white','black','yellow','cyan','magenta','grey','gray','orange','purple','okoprofilequickstylesbackup','okelyprofilequickstylesbackup')

function Add-PrivateHexCheck([string]$RawHex) {
    if ($RawHex -notmatch '^#?([0-9a-fA-F]{6})$') { return }
    $hex = $Matches[1]
    if ($neutralSampleHexes.Contains($hex)) { return }
    $script:textPatterns += @{ Name='PrivateProfileColour'; Regex=('(?i)(?<![0-9a-f])#?' + [Regex]::Escape($hex) + '(?![0-9a-f])') }
    $rgb = 0,2,4 | ForEach-Object { [Convert]::ToInt32($hex.Substring($_,2),16) }
    $script:textPatterns += @{ Name='PrivateProfileRgb'; Regex=('(?i)(?:FromArgb|RGB)\s*\(\s*' + $rgb[0] + '\s*,\s*' + $rgb[1] + '\s*,\s*' + $rgb[2] + '\s*\)') }
}

foreach ($profPath in ($profilePathsToCheck | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique)) {
    if ([IO.Path]::GetExtension($profPath) -ieq '.json') {
        try {
            $profJson = Get-Content -LiteralPath $profPath -Raw | ConvertFrom-Json
            foreach ($lblCandidate in @($profJson.label, $profJson.profileLabel, $profJson.modelBackupMarker)) {
                $s = [string]$lblCandidate
                if ($s -and $s.Length -ge 3 -and $s.ToLowerInvariant() -notin $genericLabels) { $privateTerms.Add($s) }
            }
            if ($profJson.swatchLabels) {
                foreach ($prop in $profJson.swatchLabels.PSObject.Properties) {
                    $s = [string]$prop.Value
                    if ($s -and $s.Length -ge 3 -and $s.ToLowerInvariant() -notin $genericLabels) { $privateTerms.Add($s) }
                }
            }
            foreach ($topHex in @($profJson.tableHeaderHex, $profJson.tableHeaderTextHex, $profJson.tableGridHex, $profJson.approvalColourHex, $profJson.approvalColorHex)) {
                if ($topHex) { Add-PrivateHexCheck ([string]$topHex) }
            }
            foreach ($childObj in @($profJson.palette, $profJson.modelColours, $profJson.modelColors)) {
                if ($childObj) {
                    foreach ($prop in $childObj.PSObject.Properties) {
                        if ($prop.Value) { Add-PrivateHexCheck ([string]$prop.Value) }
                    }
                }
            }
        } catch {}
    } else {
        foreach ($line in [IO.File]::ReadAllLines($profPath)) {
            if ($line -notmatch '^\s*([^;#=]+?)\s*=\s*(.*?)\s*$') { continue }
            $key = $Matches[1]; $value = $Matches[2]
            if ($key -match '^(Colour\.|TableHeader|TableGrid|ApprovalColour)') {
                Add-PrivateHexCheck $value
            } elseif ($key -match '^(ProfileLabel|Label|Label\.|ModelBackupMarker)' -and $value.Length -ge 3 -and $value.ToLowerInvariant() -notin $genericLabels) {
                $privateTerms.Add($value)
            }
        }
    }
}
foreach ($term in ($privateTerms | Select-Object -Unique)) { $textPatterns += @{ Name='PrivateIdentifier'; Regex=('(?i)' + [Regex]::Escape($term)) } }

# 2. Audit tracked/workspace text source files (exclude .git, bin, obj, dist)
$textExts = @('.cs', '.csproj', '.sln', '.props', '.xml', '.json', '.ps1', '.md', '.txt', '.config', '.yml', '.yaml', '.ini', '.cpp', '.h', '.idl', '.def', '.rc')
$sourceFiles = Get-ChildItem -Path $RepoRoot -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($RepoRoot.Length + 1)
    -not ($rel -match '^(?:\.git|dist|bin|obj)\\' -or $rel -match '\\(?:bin|obj)\\') -and
    ($textExts -contains $_.Extension.ToLowerInvariant())
}

foreach ($file in $sourceFiles) {
    $rel = $file.FullName.Substring($RepoRoot.Length + 1)
    $content = [System.IO.File]::ReadAllText($file.FullName)
    foreach ($pat in $textPatterns) {
        # Generic detection signatures necessarily contain their own markers; private values are still checked here.
        if ($rel -eq 'scripts\validate.ps1' -and $pat.Name -notmatch '^Private') { continue }
        $m = [Regex]::Match($content, $pat.Regex)
        if ($m.Success) {
            Add-Finding $rel $pat.Name 'Forbidden source content matched (value redacted).'
        }
    }
}

# 3. Deep multi-encoding binary & archive audit (Latin-1 + UTF-16LE offset 0 + UTF-16LE offset 1)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$latin1Enc = [System.Text.Encoding]::GetEncoding(28591)

function Compute-Sha256Hex([byte[]]$Bytes) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hash = $sha.ComputeHash($Bytes)
        return ([BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant())
    } finally {
        $sha.Dispose()
    }
}

function Read-ZipEntryBytesBounded([System.IO.Compression.ZipArchiveEntry]$Entry, [int]$MaxBytes = 52428800) {
    $ms = New-Object System.IO.MemoryStream
    $s = $null
    try {
        $s = $Entry.Open()
        $buf = New-Object byte[] 65536
        $total = 0
        while (($n = $s.Read($buf, 0, $buf.Length)) -gt 0) {
            $total += $n
            if ($total -gt $MaxBytes) {
                throw "ZIP entry '$($Entry.FullName)' exceeds safety size limit ($MaxBytes bytes)."
            }
            $ms.Write($buf, 0, $n)
        }
        return $ms.ToArray()
    } finally {
        if ($null -ne $s) { $s.Dispose() }
        $ms.Dispose()
    }
}

function Get-EmbeddedManifestResourceBytes([byte[]]$PeBytes, [string]$ResourceName) {
    if ($null -eq $PeBytes -or $PeBytes.Length -lt 64) { return $null }
    # Prefer zero-load PE metadata parsing (PowerShell 7 / .NET Core): never loads untrusted code into any AppDomain.
    $peType = [Type]::GetType('System.Reflection.PortableExecutable.PEReader, System.Reflection.Metadata', $false)
    if ($null -ne $peType) {
        $ms = New-Object System.IO.MemoryStream (,$PeBytes)
        $pe = $null
        try {
            $pe = [System.Reflection.PortableExecutable.PEReader]::new($ms)
            if (-not $pe.HasMetadata) { return $null }
            $mr = [System.Reflection.Metadata.PEReaderExtensions]::GetMetadataReader($pe)
            $resDir = $pe.PEHeaders.CorHeader.ResourcesDirectory
            if ($resDir.Size -le 0) { return $null }
            $resSec = $pe.GetSectionData($resDir.RelativeVirtualAddress)
            foreach ($h in $mr.ManifestResources) {
                $r = $mr.GetManifestResource($h)
                if ($r.Implementation.IsNil -and $mr.GetString($r.Name) -ceq $ResourceName) {
                    $offset = [int]$r.Offset
                    $br = $resSec.GetReader($offset, $resSec.Length - $offset)
                    $len = $br.ReadInt32()
                    if ($len -lt 0 -or $len -gt ($resSec.Length - $offset - 4)) {
                        throw "Invalid embedded resource length for $ResourceName."
                    }
                    return $br.ReadBytes($len)
                }
            }
            return $null
        } finally {
            if ($null -ne $pe) { $pe.Dispose() }
            $ms.Dispose()
        }
    }
    # Windows PowerShell 5.1 (.NET Framework 4.8): ReflectionOnlyLoad never executes module initializers or code.
    $asm = [Reflection.Assembly]::ReflectionOnlyLoad($PeBytes)
    $stream = $asm.GetManifestResourceStream($ResourceName)
    if ($null -eq $stream) { return $null }
    $out = New-Object System.IO.MemoryStream
    try {
        $stream.CopyTo($out)
        return $out.ToArray()
    } finally {
        $stream.Dispose()
        $out.Dispose()
    }
}

function Get-BytesWithoutEmbeddedPayloadZip([byte[]]$Bytes) {
    try {
        $zipBytes = Get-EmbeddedManifestResourceBytes $Bytes 'OKO.Setup.Payload.zip'
        if ($null -eq $zipBytes) { return @{ ScanBytes = $Bytes; ZipBytes = $null } }
        if ($zipBytes.Length -lt 32) { return @{ ScanBytes = $Bytes; ZipBytes = $zipBytes } }
        $haystack = $latin1Enc.GetString($Bytes)
        $needle = $latin1Enc.GetString($zipBytes)
        $offset = $haystack.IndexOf($needle, [System.StringComparison]::Ordinal)
        if ($offset -lt 0) { return @{ ScanBytes = $Bytes; ZipBytes = $zipBytes } }
        $masked = New-Object byte[] $Bytes.Length
        [Array]::Copy($Bytes, $masked, $Bytes.Length)
        [Array]::Clear($masked, $offset, $zipBytes.Length)
        return @{ ScanBytes = $masked; ZipBytes = $zipBytes }
    } catch {
        return @{ ScanBytes = $Bytes; ZipBytes = $null }
    }
}

$binaryRealEmailRegex = '(?i)(?<![A-Z0-9._%+-])[A-Z0-9][A-Z0-9._%+-]+@(?!example\.invalid(?![A-Z0-9.-])|users\.noreply\.github\.com(?![A-Z0-9.-]))[A-Z0-9][A-Z0-9-]+(?:\.[A-Z0-9-]+)*\.[A-Z]{2,12}(?![A-Z0-9._-])'

function Audit-BinaryBytes([string]$Label, [byte[]]$Bytes) {
    $scanBytes = $Bytes
    if ($Label -match '(?i)OKOSetup\.exe$') {
        $split = Get-BytesWithoutEmbeddedPayloadZip $Bytes
        $scanBytes = $split.ScanBytes
        # Always audit embedded Payload.zip uncompressed (except dist\OKOSetup.exe in full mode, which section 4 audits explicitly)
        if ($null -ne $split.ZipBytes -and ($SourceOnly -or $Label -notmatch '(?i)^dist[\\/]OKOSetup\.exe$')) {
            $zms = New-Object System.IO.MemoryStream (,$split.ZipBytes)
            $ezip = New-Object System.IO.Compression.ZipArchive($zms, [System.IO.Compression.ZipArchiveMode]::Read)
            try { Audit-ZipEntries "${Label}!Payload.zip" $ezip $false } finally { $ezip.Dispose(); $zms.Dispose() }
        }
    }

    $latin1 = $latin1Enc.GetString($scanBytes)
    $utf16Even = [System.Text.Encoding]::Unicode.GetString($scanBytes)
    $utf16Odd = if ($scanBytes.Length -gt 1) { [System.Text.Encoding]::Unicode.GetString($scanBytes, 1, $scanBytes.Length - 1) } else { '' }

    $binaryTextPatterns = foreach ($pat in $textPatterns) {
        if ($pat.Name -eq 'RealEmailAddress') {
            @{ Name = 'RealEmailAddress'; Regex = $binaryRealEmailRegex }
        } else {
            $pat
        }
    }
    $checks = @($binaryTextPatterns) + @(
        @{ Name = 'AbsoluteUserPath'; Regex = '(?i)[A-Z]:[\\/]{1,2}Users[\\/]' },
        @{ Name = 'FileUriAbsolutePath'; Regex = '(?i)file:/+[A-Z]:/' },
        @{ Name = 'SensitivityLabel'; Regex = '(?i)MSIP_Label_|<[^>]*SensitivityLabel' },
        @{ Name = 'HardcodedSecret'; Regex = '(?i)ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}' }
    )
    if ($currentUserName -and $currentUserName.Length -ge 3) {
        $escapedUser = [Regex]::Escape($currentUserName)
        $checks += @{ Name = 'LocalMachineUsername'; Regex = "(?i)[\\/]$escapedUser[\\/]" }
    }
    foreach ($chk in $checks) {
        if ([Regex]::IsMatch($latin1, $chk.Regex) -or
            [Regex]::IsMatch($utf16Even, $chk.Regex) -or
            [Regex]::IsMatch($utf16Odd, $chk.Regex)) {
            Add-Finding $Label $chk.Name 'Forbidden binary content matched (value redacted).'
        }
    }
}

function Audit-ZipEntries([string]$Label, [System.IO.Compression.ZipArchive]$Zip, [bool]$IsOfficePackage) {
    $seenNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Zip.Entries) {
        $name = $entry.FullName
        if ($name.EndsWith('/')) { continue }

        # Structural ZIP safety checks (duplicate entries, path traversal, backslashes, drive letters)
        if (-not $seenNames.Add($name)) {
            Add-Finding "${Label}!$name" 'DuplicateZipEntry' 'Duplicate case-insensitive ZIP entry detected.'
        }
        if ($name -match '(?:^/|\\|:|(?:^|/)\.\.(?:/|$))') {
            Add-Finding "${Label}!$name" 'UnsafeZipPath' 'ZIP entry contains absolute path, traversal, backslash, or drive separator.'
        }
        if ($name -match '(?i)(?:^|/)(?:officeprofile\.ini|\.git(?:/|$))') {
            Add-Finding "${Label}!$name" 'PrivateOrVcsFile' 'Private profile or Git metadata found inside release archive.'
        }

        $bytes = Read-ZipEntryBytesBounded $entry
        $entryLabel = "${Label}!$name"

        if ($IsOfficePackage) {
            if ($name -match '(?i)(?:^|/)labelinfo\.xml$') {
                Add-Finding $entryLabel 'SensitivityLabel' 'Office package contains labelinfo.xml.'
            }
            if ($name -match '(?i)(?:^|/)(?:customxml|embeddings|activex)/') {
                Add-Finding $entryLabel 'UnexpectedEmbeddedContent' 'Office package contains customXml, embeddings, or activeX.'
            }
            if ($name -match '(?i)^docProps/custom\.xml$' -and $bytes.Length -gt 0) {
                try {
                    $xmlStr = [System.Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF)
                    $settings = New-Object System.Xml.XmlReaderSettings
                    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
                    $settings.XmlResolver = $null
                    $sr = New-Object System.IO.StringReader($xmlStr)
                    $xr = [System.Xml.XmlReader]::Create($sr, $settings)
                    try {
                        $customXml = New-Object System.Xml.XmlDocument
                        $customXml.XmlResolver = $null
                        $customXml.Load($xr)
                        if ($null -ne $customXml.DocumentElement -and $customXml.DocumentElement.ChildNodes.Count -gt 0) {
                            Add-Finding $entryLabel 'NonEmptyCustomProperties' 'Office docProps/custom.xml is non-empty.'
                        }
                    } finally {
                        $xr.Dispose()
                        $sr.Dispose()
                    }
                } catch {
                    Add-Finding $entryLabel 'InvalidCustomPropertiesXml' "Could not safely parse docProps/custom.xml: $($_.Exception.Message)"
                }
            }
            if ($name -match '(?i)^docProps/(core|app)\.xml$') {
                $xmlText = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($xmlText -match '(?i)<dc:creator>[^<]+</dc:creator>' -and $xmlText -notmatch '(?i)<dc:creator>\s*(?:OKO)?\s*</dc:creator>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral dc:creator metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>' -and $xmlText -notmatch '(?i)<cp:lastModifiedBy>\s*(?:OKO)?\s*</cp:lastModifiedBy>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral cp:lastModifiedBy metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)<(?:Company|Manager)>[^<\s][^<]*</(?:Company|Manager)>') {
                    Add-Finding $entryLabel 'CompanyMetadata' 'Non-empty Company or Manager metadata detected in Office app.xml.'
                }
                if ($xmlText -match '(?i)MSIP_Label|Sensitivity') {
                    Add-Finding $entryLabel 'SensitivityLabel' 'Sensitivity metadata detected in Office file.'
                }
            }
            if ($name -match '(?i)\.rels$') {
                $relText = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($relText -match '(?i)TargetMode\s*=\s*"External"') {
                    Add-Finding $entryLabel 'ExternalRelationship' 'Office package contains an External relationship.'
                }
            }
        }

        if ($name -match '(?i)\.(dll|exe)$') {
            Audit-BinaryBytes $entryLabel $bytes
        } elseif ($name -match '(?i)\.(xml|json|txt|rels)$') {
            $txt = [System.Text.Encoding]::UTF8.GetString($bytes)
            foreach ($pat in $textPatterns) {
                $m = [Regex]::Match($txt, $pat.Regex)
                if ($m.Success) { Add-Finding $entryLabel $pat.Name 'Forbidden archive content matched (value redacted).' }
            }
        } else {
            Audit-BinaryBytes $entryLabel $bytes
        }
    }
}

function Audit-ZipOrOfficePackage([string]$ArchivePath) {
    $rel = $ArchivePath.Substring($RepoRoot.Length + 1)
    $ext = [IO.Path]::GetExtension($ArchivePath).ToLowerInvariant()
    $isOffice = $ext -in @('.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')
    $zip = [System.IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        Audit-ZipEntries $rel $zip $isOffice
    } finally {
        $zip.Dispose()
    }
}

# Check build/test outputs as well as packaged copies. Repeated identical binaries need only one scan.
$seenBinaryHashes = New-Object 'System.Collections.Generic.HashSet[string]'
Get-ChildItem -LiteralPath $RepoRoot -Recurse -File | Where-Object {
    $_.Extension -in @('.dll','.exe','.pdb') -and $_.FullName.Substring($RepoRoot.Length + 1) -notmatch '^\.git\\'
} | ForEach-Object {
    $bytes = [IO.File]::ReadAllBytes($_.FullName)
    if ($seenBinaryHashes.Add((Compute-Sha256Hex $bytes))) { Audit-BinaryBytes ($_.FullName.Substring($RepoRoot.Length + 1)) $bytes }
}

# 4. Audit dist artifacts, embedded Payload.zip inside OKOSetup.exe, manifest SHA-256 parity, and Prompt_*.txt parity
$distDir = Join-Path $RepoRoot 'dist'
if (-not $SourceOnly -and (Test-Path $distDir)) {
    Get-ChildItem -Path $distDir -Recurse -File | ForEach-Object {
        $rel = $_.FullName.Substring($RepoRoot.Length + 1)
        $ext = $_.Extension.ToLowerInvariant()
        if ($ext -in @('.exe', '.dll')) {
            $bytes = [System.IO.File]::ReadAllBytes($_.FullName)
            if ($seenBinaryHashes.Add((Compute-Sha256Hex $bytes))) {
                Audit-BinaryBytes $rel $bytes
            }
        } elseif ($ext -in @('.zip', '.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')) {
            Audit-ZipOrOfficePackage $_.FullName
        } elseif ($ext -in @('.json', '.xml', '.txt')) {
            $txt = [System.IO.File]::ReadAllText($_.FullName)
            foreach ($pat in $textPatterns) {
                $m = [Regex]::Match($txt, $pat.Regex)
                if ($m.Success) { Add-Finding $rel $pat.Name 'Forbidden artefact content matched (value redacted).' }
            }
        }
    }

    # Verify manifest SHA-256 checksums, portable ZIP inventory, and Prompt_*.txt byte-for-byte source parity
    $manifestPath = Join-Path $distDir 'manifest.json'
    $portableZip = Get-ChildItem -Path $distDir -Filter 'OKO-*-portable.zip' -File | Select-Object -First 1
    if ((Test-Path $manifestPath) -and $portableZip) {
        $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
        $zip = [System.IO.Compression.ZipFile]::OpenRead($portableZip.FullName)
        try {
            $portableExtras = if ($manifest.PSObject.Properties['PortableFiles'] -and $manifest.PortableFiles) { @($manifest.PortableFiles) } else { @() }
            $expectedFiles = @($manifest.Files | ForEach-Object { $_.FileName }) + @($portableExtras | ForEach-Object { $_.FileName }) + @('manifest.json')
            $actualFiles = @($zip.Entries | Where-Object { -not $_.FullName.EndsWith('/') } | ForEach-Object { $_.FullName })
            $diff = Compare-Object ($expectedFiles | Sort-Object) ($actualFiles | Sort-Object)
            if ($diff) {
                Add-Finding $portableZip.Name 'ManifestInventoryMismatch' 'Portable ZIP file inventory differs from manifest.json.'
            }

            foreach ($rec in (@($manifest.Files) + @($portableExtras))) {
                $entry = $zip.GetEntry($rec.FileName)
                if ($null -eq $entry) {
                    Add-Finding $portableZip.Name 'MissingPayloadFile' "Missing manifest file $($rec.FileName)"
                    continue
                }
                $bytes = Read-ZipEntryBytesBounded $entry
                $actualHash = Compute-Sha256Hex $bytes
                if ($actualHash -ne $rec.Sha256.ToLowerInvariant()) {
                    Add-Finding "$($portableZip.Name)!$($rec.FileName)" 'Sha256Mismatch' "Expected $($rec.Sha256), actual $actualHash"
                }
                if ($rec.FileName -like 'Prompt_*.txt') {
                    $srcPrompt = Join-Path $RepoRoot "src\OKO.Outlook\Prompts\$($rec.FileName)"
                    if (-not (Test-Path $srcPrompt)) {
                        Add-Finding $rec.FileName 'MissingPromptSource' "Prompt template source not found at $srcPrompt"
                    } else {
                        $srcHash = Compute-Sha256Hex ([System.IO.File]::ReadAllBytes($srcPrompt))
                        if ($srcHash -ne $actualHash) {
                            Add-Finding $rec.FileName 'PromptSourceMismatch' 'Packaged Prompt_*.txt differs from source template.'
                        }
                    }
                }
            }
            Write-Host "[OK] Manifest SHA-256, portable ZIP inventory ($($manifest.Files.Count) core + $($portableExtras.Count) portable files), and Prompt_*.txt parity verified."
        } finally {
            $zip.Dispose()
        }
    }
}

if (-not $SourceOnly) {
    foreach ($required in @('manifest.json','OKOSetup.exe')) {
        if (-not (Test-Path -LiteralPath (Join-Path $distDir $required))) { Add-Finding $required 'MissingArtifact' 'Required release artefact is missing.' }
    }
    if (@(Get-ChildItem -LiteralPath $distDir -Filter 'OKO-*-portable.zip' -File -ErrorAction SilentlyContinue).Count -ne 1) {
        Add-Finding 'dist' 'PortableInventory' 'Exactly one portable archive is required.'
    }
    if (Test-Path -LiteralPath $setupExe) {
        try {
            $setupBytes = [IO.File]::ReadAllBytes($setupExe)
            $payloadBytes = Get-EmbeddedManifestResourceBytes $setupBytes 'OKO.Setup.Payload.zip'
            if ($null -eq $payloadBytes) { throw 'Embedded payload resource is missing.' }
            $payload = New-Object System.IO.MemoryStream (,$payloadBytes)
            $embeddedZip = $null
            try {
                $embeddedZip = New-Object IO.Compression.ZipArchive($payload, [IO.Compression.ZipArchiveMode]::Read)
                Audit-ZipEntries 'OKOSetup.exe!Payload.zip' $embeddedZip $false
            } finally {
                if ($null -ne $embeddedZip) { $embeddedZip.Dispose() }
                $payload.Dispose()
            }
            $manifestBytes = Get-EmbeddedManifestResourceBytes $setupBytes 'OKO.Setup.manifest.json'
            if ($null -eq $manifestBytes) { throw 'Embedded manifest resource is missing.' }
            $embeddedJson = [System.Text.Encoding]::UTF8.GetString($manifestBytes).TrimStart([char]0xFEFF)
            $outerJson = [IO.File]::ReadAllText((Join-Path $distDir 'manifest.json'))
            if ($embeddedJson -cne $outerJson) { throw 'Embedded and external manifests differ.' }
        } catch { Add-Finding 'OKOSetup.exe' 'EmbeddedAudit' $_.Exception.Message }
    }
}

# 5. Also audit any Office files anywhere in workspace
Get-ChildItem -Path $RepoRoot -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($RepoRoot.Length + 1)
    -not ($rel -match '^(?:\.git|dist)\\') -and ($_.Extension.ToLowerInvariant() -in @('.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam'))
} | ForEach-Object {
    Audit-ZipOrOfficePackage $_.FullName
}

Write-Host ''
if ($findings.Count -gt 0) {
    Write-Host "AUDIT BLOCKED: $($findings.Count) finding(s) detected:" -ForegroundColor Red
    foreach ($f in $findings) { Write-Host "  $f" -ForegroundColor Red }
    exit 1
}

if ($SourceOnly) { Write-Host "SOURCE AUDIT PASSED: $($sourceFiles.Count) text files; release artefacts were not checked." -ForegroundColor Green }
else { Write-Host "AUDIT PASSED: $($sourceFiles.Count) source files, release binaries, portable archive, and embedded installer payload; 0 findings." -ForegroundColor Green }
exit 0
