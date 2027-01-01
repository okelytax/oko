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
$regexOpts = [System.Text.RegularExpressions.RegexOptions]::Compiled -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant

function Add-Finding([string]$File, [string]$Category, [string]$Detail) {
    $findings.Add("[$Category] $File : $Detail")
}

function New-CompiledPattern([string]$Name, [string]$Pattern) {
    return @{
        Name    = $Name
        Pattern = $Pattern
        Rx      = [System.Text.RegularExpressions.Regex]::new($Pattern, $regexOpts)
    }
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
$textPatterns = New-Object System.Collections.Generic.List[hashtable]
foreach ($spec in @(
    @('AbsoluteUserPath',    '(?i)[A-Z]:\\Users\\[^\\/:*?"<>|\r\n]+'),
    @('FileUriAbsolutePath', '(?i)file:/+[A-Z]:/'),
    @('TenantGuidHeader',    '(?i)(?:tenant[_-]?id|directory[_-]?id)\s*[:=]\s*[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'),
    @('SensitivityLabel',    '(?i)(?:MSIP_Label_|<[^>]*SensitivityLabel|Confidential\s*-\s*Internal|Internal\s*Use\s*Only|Strictly\s*Confidential)'),
    @('HardcodedSecret',     '(?i)(?:ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|-----BEGIN (?:RSA |EC )?PRIVATE KEY-----)'),
    @('RealEmailAddress',    '(?i)[A-Z0-9._%+-]+@(?!example\.invalid(?![A-Z0-9.-])|users\.noreply\.github\.com(?![A-Z0-9.-]))[A-Z0-9.-]+\.[A-Z]{2,}'),
    @('TrademarkLegacyName', ('(?i)\b' + 'Okely' + '\s+' + 'Office\b'))
)) {
    $textPatterns.Add((New-CompiledPattern $spec[0] $spec[1]))
}
if ($currentUserName -and $currentUserName.Length -ge 3) {
    $escapedUser = [Regex]::Escape($currentUserName)
    $textPatterns.Add((New-CompiledPattern 'LocalMachineUsername' "(?i)\b$escapedUser\b"))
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
$privateHexes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

function Add-PrivateHexCheck([string]$RawHex) {
    if ($RawHex -notmatch '^#?([0-9a-fA-F]{6})$') { return }
    $hex = $Matches[1]
    if ($neutralSampleHexes.Contains($hex)) { return }
    if (-not $privateHexes.Add($hex)) { return }
    $textPatterns.Add((New-CompiledPattern 'PrivateProfileColour' ('(?i)(?<![0-9a-f])#?' + [Regex]::Escape($hex) + '(?![0-9a-f])')))
    $rgb = 0,2,4 | ForEach-Object { [Convert]::ToInt32($hex.Substring($_,2),16) }
    $textPatterns.Add((New-CompiledPattern 'PrivateProfileRgb' ('(?i)(?:FromArgb|RGB)\s*\(\s*' + $rgb[0] + '\s*,\s*' + $rgb[1] + '\s*,\s*' + $rgb[2] + '\s*\)')))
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
$uniquePrivateTerms = @($privateTerms | Select-Object -Unique)
if ($uniquePrivateTerms.Count -gt 0) {
    $combinedTerms = '(?i)(?:' + (($uniquePrivateTerms | ForEach-Object { [Regex]::Escape($_) }) -join '|') + ')'
    $textPatterns.Add((New-CompiledPattern 'PrivateIdentifier' $combinedTerms))
}

# Pre-build compiled binary pattern list once (zero duplicates, zero static cache thrashing)
$binaryRealEmailPat = New-CompiledPattern 'RealEmailAddress' '(?i)(?<![A-Z0-9._%+-])[A-Z0-9][A-Z0-9._%+-]+@(?!example\.invalid(?![A-Z0-9.-])|users\.noreply\.github\.com(?![A-Z0-9.-]))[A-Z0-9][A-Z0-9-]+(?:\.[A-Z0-9-]+)*\.[A-Z]{2,12}(?![A-Z0-9._-])'
$binaryUserPathPat  = New-CompiledPattern 'AbsoluteUserPath' '(?i)[A-Z]:[\\/]{1,2}Users[\\/]'
$binaryChecks = New-Object System.Collections.Generic.List[hashtable]
foreach ($pat in $textPatterns) {
    if ($pat.Name -eq 'RealEmailAddress') {
        $binaryChecks.Add($binaryRealEmailPat)
    } elseif ($pat.Name -eq 'AbsoluteUserPath') {
        $binaryChecks.Add($binaryUserPathPat)
    } else {
        $binaryChecks.Add($pat)
    }
}

# Single pruning directory traversal (skips .git completely before descending)
$textExtSet   = [System.Collections.Generic.HashSet[string]]::new([string[]]@('.cs','.csproj','.sln','.props','.xml','.json','.ps1','.md','.txt','.config','.yml','.yaml','.ini','.cpp','.h','.idl','.def','.rc'), [StringComparer]::OrdinalIgnoreCase)
$binaryExtSet = [System.Collections.Generic.HashSet[string]]::new([string[]]@('.dll','.exe','.pdb'), [StringComparer]::OrdinalIgnoreCase)
$officeExtSet = [System.Collections.Generic.HashSet[string]]::new([string[]]@('.xlsx','.docx','.pptx','.xlam','.dotm','.ppam'), [StringComparer]::OrdinalIgnoreCase)

$sourceFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]
$binaryFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]
$officeFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]

$dirStack = New-Object System.Collections.Generic.Stack[string]
$dirStack.Push($RepoRoot)
$repoRootLen = $RepoRoot.Length + 1
while ($dirStack.Count -gt 0) {
    $curDir = $dirStack.Pop()
    foreach ($sub in [System.IO.Directory]::GetDirectories($curDir)) {
        $leaf = [System.IO.Path]::GetFileName($sub)
        if ($leaf -ceq '.git') { continue }
        $dirStack.Push($sub)
    }
    foreach ($filePath in [System.IO.Directory]::GetFiles($curDir)) {
        $rel = $filePath.Substring($repoRootLen)
        $ext = [System.IO.Path]::GetExtension($filePath)
        $inBuildDir = ($rel -match '^(?:dist|bin|obj)\\' -or $rel -match '\\(?:bin|obj)\\')
        if (-not $inBuildDir -and $textExtSet.Contains($ext)) {
            $sourceFiles.Add([System.IO.FileInfo]::new($filePath))
        }
        if ($binaryExtSet.Contains($ext)) {
            $binaryFiles.Add([System.IO.FileInfo]::new($filePath))
        }
        if (-not ($rel -match '^dist\\') -and $officeExtSet.Contains($ext)) {
            $officeFiles.Add([System.IO.FileInfo]::new($filePath))
        }
    }
}

# 2. Audit workspace text source files
foreach ($file in $sourceFiles) {
    $rel = $file.FullName.Substring($repoRootLen)
    $content = [System.IO.File]::ReadAllText($file.FullName)
    foreach ($pat in $textPatterns) {
        if ($rel -eq 'scripts\validate.ps1' -and $pat.Name -notmatch '^Private') { continue }
        if ($pat.Rx.IsMatch($content)) {
            Add-Finding $rel $pat.Name 'Forbidden source content matched (value redacted).'
        }
    }
}

# 3. Deep multi-encoding binary & archive audit (Latin-1 + UTF-16LE offset 0 + UTF-16LE offset 1)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$latin1Enc = [System.Text.Encoding]::GetEncoding(28591)
$sharedSha256 = [System.Security.Cryptography.SHA256]::Create()

function Compute-Sha256Hex([byte[]]$Bytes) {
    $hash = $sharedSha256.ComputeHash($Bytes)
    return ([BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant())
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

function Get-EmbeddedManifestResources([byte[]]$PeBytes, [string[]]$ResourceNames) {
    $result = @{}
    if ($null -eq $PeBytes -or $PeBytes.Length -lt 64) { return $result }
    $wanted = [System.Collections.Generic.HashSet[string]]::new($ResourceNames, [StringComparer]::Ordinal)
    $peType = [Type]::GetType('System.Reflection.PortableExecutable.PEReader, System.Reflection.Metadata', $false)
    if ($null -ne $peType) {
        $ms = New-Object System.IO.MemoryStream (,$PeBytes)
        $pe = $null
        try {
            $pe = [System.Reflection.PortableExecutable.PEReader]::new($ms)
            if (-not $pe.HasMetadata) { return $result }
            $mr = [System.Reflection.Metadata.PEReaderExtensions]::GetMetadataReader($pe)
            $resDir = $pe.PEHeaders.CorHeader.ResourcesDirectory
            if ($resDir.Size -le 0) { return $result }
            $resSec = $pe.GetSectionData($resDir.RelativeVirtualAddress)
            foreach ($h in $mr.ManifestResources) {
                $r = $mr.GetManifestResource($h)
                if ($r.Implementation.IsNil) {
                    $rName = $mr.GetString($r.Name)
                    if ($wanted.Contains($rName)) {
                        $offset = [int]$r.Offset
                        $br = $resSec.GetReader($offset, $resSec.Length - $offset)
                        $len = $br.ReadInt32()
                        if ($len -lt 0 -or $len -gt ($resSec.Length - $offset - 4)) {
                            throw "Invalid embedded resource length for $rName."
                        }
                        $result[$rName] = $br.ReadBytes($len)
                    }
                }
            }
            return $result
        } finally {
            if ($null -ne $pe) { $pe.Dispose() }
            $ms.Dispose()
        }
    }
    $asm = [Reflection.Assembly]::ReflectionOnlyLoad($PeBytes)
    foreach ($rName in $ResourceNames) {
        $stream = $asm.GetManifestResourceStream($rName)
        if ($null -eq $stream) { continue }
        $out = New-Object System.IO.MemoryStream
        try {
            $stream.CopyTo($out)
            $result[$rName] = $out.ToArray()
        } finally {
            $stream.Dispose()
            $out.Dispose()
        }
    }
    return $result
}

function Get-BytesWithoutEmbeddedPayloadZip([byte[]]$Bytes) {
    try {
        $res = Get-EmbeddedManifestResources $Bytes @('OKO.Setup.Payload.zip')
        $zipBytes = $res['OKO.Setup.Payload.zip']
        if ($null -eq $zipBytes -or $zipBytes.Length -lt 32) { return @{ ScanBytes = $Bytes; ZipBytes = $zipBytes } }
        # Fast byte search for first 32 bytes of embedded ZIP
        $offset = -1
        $limit = $Bytes.Length - $zipBytes.Length
        $b0 = $zipBytes[0]; $b1 = $zipBytes[1]; $b2 = $zipBytes[2]; $b3 = $zipBytes[3]
        for ($i = 0; $i -le $limit; $i++) {
            if ($Bytes[$i] -eq $b0 -and $Bytes[$i+1] -eq $b1 -and $Bytes[$i+2] -eq $b2 -and $Bytes[$i+3] -eq $b3) {
                $match = $true
                for ($j = 4; $j -lt 32; $j++) {
                    if ($Bytes[$i + $j] -ne $zipBytes[$j]) { $match = $false; break }
                }
                if ($match) { $offset = $i; break }
            }
        }
        if ($offset -lt 0) { return @{ ScanBytes = $Bytes; ZipBytes = $zipBytes } }
        $masked = New-Object byte[] $Bytes.Length
        [Array]::Copy($Bytes, $masked, $Bytes.Length)
        [Array]::Clear($masked, $offset, $zipBytes.Length)
        return @{ ScanBytes = $masked; ZipBytes = $zipBytes }
    } catch {
        return @{ ScanBytes = $Bytes; ZipBytes = $null }
    }
}

$binaryAuditCache = @{}

function Audit-BinaryBytes([string]$Label, [byte[]]$Bytes, [string]$PrecomputedHash = $null) {
    $scanBytes = $Bytes
    $isSetupExe = ($Label -match '(?i)OKOSetup\.exe$')
    if ($isSetupExe) {
        $split = Get-BytesWithoutEmbeddedPayloadZip $Bytes
        $scanBytes = $split.ScanBytes
        if ($null -ne $split.ZipBytes -and ($SourceOnly -or $Label -notmatch '(?i)^dist[\\/]OKOSetup\.exe$')) {
            $zms = New-Object System.IO.MemoryStream (,$split.ZipBytes)
            $ezip = New-Object System.IO.Compression.ZipArchive($zms, [System.IO.Compression.ZipArchiveMode]::Read)
            try { Audit-ZipEntries "${Label}!Payload.zip" $ezip $false } finally { $ezip.Dispose(); $zms.Dispose() }
        }
    }

    $hash = if (-not $isSetupExe) {
        if ([string]::IsNullOrEmpty($PrecomputedHash)) { Compute-Sha256Hex $scanBytes } else { $PrecomputedHash }
    } else { $null }

    if ($null -ne $hash -and $binaryAuditCache.ContainsKey($hash)) {
        foreach ($cachedCheckName in $binaryAuditCache[$hash]) {
            Add-Finding $Label $cachedCheckName 'Forbidden binary content matched (value redacted).'
        }
        return
    }

    $latin1 = $latin1Enc.GetString($scanBytes)
    $utf16Even = [System.Text.Encoding]::Unicode.GetString($scanBytes)
    $utf16Odd = if ($scanBytes.Length -gt 1) { [System.Text.Encoding]::Unicode.GetString($scanBytes, 1, $scanBytes.Length - 1) } else { '' }

    $matchedNames = New-Object System.Collections.Generic.List[string]
    foreach ($chk in $binaryChecks) {
        if ($chk.Rx.IsMatch($latin1) -or
            $chk.Rx.IsMatch($utf16Even) -or
            $chk.Rx.IsMatch($utf16Odd)) {
            $matchedNames.Add($chk.Name)
            Add-Finding $Label $chk.Name 'Forbidden binary content matched (value redacted).'
        }
    }
    if ($null -ne $hash) {
        $binaryAuditCache[$hash] = $matchedNames.ToArray()
    }
}

function Audit-ZipEntries([string]$Label, [System.IO.Compression.ZipArchive]$Zip, [bool]$IsOfficePackage, [hashtable]$HashMapOut = $null) {
    $seenNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Zip.Entries) {
        $name = $entry.FullName
        if ($name.EndsWith('/')) { continue }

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
        if ($null -ne $HashMapOut) {
            $HashMapOut[$name] = Compute-Sha256Hex $bytes
        }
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
            $h = if ($null -ne $HashMapOut) { $HashMapOut[$name] } else { Compute-Sha256Hex $bytes }
            Audit-BinaryBytes $entryLabel $bytes $h
        } elseif ($name -match '(?i)\.(xml|json|txt|rels)$') {
            $txt = [System.Text.Encoding]::UTF8.GetString($bytes)
            foreach ($pat in $textPatterns) {
                if ($pat.Rx.IsMatch($txt)) { Add-Finding $entryLabel $pat.Name 'Forbidden archive content matched (value redacted).' }
            }
        } else {
            Audit-BinaryBytes $entryLabel $bytes
        }
    }
}

function Audit-ZipOrOfficePackage([string]$ArchivePath, [hashtable]$HashMapOut = $null) {
    $rel = $ArchivePath.Substring($repoRootLen)
    $ext = [IO.Path]::GetExtension($ArchivePath).ToLowerInvariant()
    $isOffice = $ext -in @('.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')
    $zip = [System.IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        Audit-ZipEntries $rel $zip $isOffice $HashMapOut
    } finally {
        $zip.Dispose()
    }
}

try {
    # Scan binaries across workspace (SHA-256 cached; replays findings per container)
    foreach ($bf in $binaryFiles) {
        $bytes = [IO.File]::ReadAllBytes($bf.FullName)
        Audit-BinaryBytes ($bf.FullName.Substring($repoRootLen)) $bytes
    }

    # 4. Audit dist artifacts, portable ZIP (single pass), embedded Payload.zip inside OKOSetup.exe, manifest SHA-256 & inventory parity
    $distDir = Join-Path $RepoRoot 'dist'
    $manifest = $null
    if (-not $SourceOnly -and (Test-Path $distDir)) {
        $manifestPath = Join-Path $distDir 'manifest.json'
        $portableZip = Get-ChildItem -Path $distDir -Filter 'OKO-*-portable.zip' -File | Select-Object -First 1
        $portableHashMap = @{}

        Get-ChildItem -Path $distDir -Recurse -File | ForEach-Object {
            $rel = $_.FullName.Substring($repoRootLen)
            $ext = $_.Extension.ToLowerInvariant()
            if ($ext -in @('.exe', '.dll')) {
                $bytes = [IO.File]::ReadAllBytes($_.FullName)
                Audit-BinaryBytes $rel $bytes
            } elseif ($ext -in @('.zip', '.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')) {
                if ($null -ne $portableZip -and $_.FullName -ieq $portableZip.FullName) {
                    Audit-ZipOrOfficePackage $_.FullName $portableHashMap
                } else {
                    Audit-ZipOrOfficePackage $_.FullName
                }
            } elseif ($ext -in @('.json', '.xml', '.txt')) {
                $txt = [System.IO.File]::ReadAllText($_.FullName)
                foreach ($pat in $textPatterns) {
                    if ($pat.Rx.IsMatch($txt)) { Add-Finding $rel $pat.Name 'Forbidden artefact content matched (value redacted).' }
                }
            }
        }

        if ((Test-Path $manifestPath) -and $portableZip) {
            $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
            $portableExtras = if ($manifest.PSObject.Properties['PortableFiles'] -and $manifest.PortableFiles) { @($manifest.PortableFiles) } else { @() }
            $expectedFiles = @($manifest.Files | ForEach-Object { $_.FileName }) + @($portableExtras | ForEach-Object { $_.FileName }) + @('manifest.json')
            $actualFiles = @($portableHashMap.Keys)
            $diff = Compare-Object ($expectedFiles | Sort-Object) ($actualFiles | Sort-Object)
            if ($diff) {
                Add-Finding $portableZip.Name 'ManifestInventoryMismatch' 'Portable ZIP file inventory differs from manifest.json.'
            }

            foreach ($rec in (@($manifest.Files) + @($portableExtras))) {
                if (-not $portableHashMap.ContainsKey($rec.FileName)) {
                    Add-Finding $portableZip.Name 'MissingPayloadFile' "Missing manifest file $($rec.FileName)"
                    continue
                }
                $actualHash = $portableHashMap[$rec.FileName]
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
                $embeddedRes = Get-EmbeddedManifestResources $setupBytes @('OKO.Setup.Payload.zip', 'OKO.Setup.manifest.json')
                $payloadBytes = $embeddedRes['OKO.Setup.Payload.zip']
                if ($null -eq $payloadBytes) { throw 'Embedded payload resource is missing.' }
                $payloadHashMap = @{}
                $payload = New-Object System.IO.MemoryStream (,$payloadBytes)
                $embeddedZip = $null
                try {
                    $embeddedZip = New-Object IO.Compression.ZipArchive($payload, [IO.Compression.ZipArchiveMode]::Read)
                    Audit-ZipEntries 'OKOSetup.exe!Payload.zip' $embeddedZip $false $payloadHashMap
                } finally {
                    if ($null -ne $embeddedZip) { $embeddedZip.Dispose() }
                    $payload.Dispose()
                }
                if ($null -ne $manifest) {
                    $expectedCore = @($manifest.Files | ForEach-Object { $_.FileName })
                    $payloadDiff = Compare-Object ($expectedCore | Sort-Object) (@($payloadHashMap.Keys) | Sort-Object)
                    if ($payloadDiff) {
                        Add-Finding 'OKOSetup.exe!Payload.zip' 'PayloadInventoryMismatch' 'Embedded Payload.zip file inventory differs from manifest.json.'
                    }
                }
                $manifestBytes = $embeddedRes['OKO.Setup.manifest.json']
                if ($null -eq $manifestBytes) { throw 'Embedded manifest resource is missing.' }
                $embeddedJson = [System.Text.Encoding]::UTF8.GetString($manifestBytes).TrimStart([char]0xFEFF)
                $outerJson = [IO.File]::ReadAllText((Join-Path $distDir 'manifest.json'))
                if ($embeddedJson -cne $outerJson) { throw 'Embedded and external manifests differ.' }
            } catch { Add-Finding 'OKOSetup.exe' 'EmbeddedAudit' $_.Exception.Message }
        }
    }

    # 5. Audit Office files anywhere in workspace
    foreach ($of in $officeFiles) {
        Audit-ZipOrOfficePackage $of.FullName
    }
} finally {
    if ($null -ne $sharedSha256) { $sharedSha256.Dispose() }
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
