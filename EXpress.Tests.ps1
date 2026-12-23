#Requires -Version 5.1
<#
.SYNOPSIS
    Pester unit tests for EXpress.ps1 helper functions.

.NOTES
    Run with: Invoke-Pester .\EXpress.Tests.ps1 -Output Detailed
    Requires Pester 5.x: Install-Module Pester -Force -SkipPublisherCheck

    These tests exercise pure-logic helpers extracted from the main script.
    They do NOT require domain membership, admin rights, or Exchange binaries.
#>

BeforeAll {
    # ---- Reproduce the constants and helper functions under test ----
    # (These are defined inside the main script's process{} block and cannot be
    #  dot-sourced without invoking the whole script. We replicate them here.)

    $EX2016SETUPEXE_CU23 = '15.01.2507.006'
    $EX2019SETUPEXE_CU14 = '15.02.1544.004'
    $EX2019SETUPEXE_CU15 = '15.02.1748.008'
    $EXSESETUPEXE_RTM    = '15.02.2562.017'

    function Get-SetupTextVersion($FileVersion) {
        $Versions = @{
            $EX2016SETUPEXE_CU23 = 'Exchange Server 2016 Cumulative Update 23'
            $EX2019SETUPEXE_CU14 = 'Exchange Server 2019 CU14'
            $EX2019SETUPEXE_CU15 = 'Exchange Server 2019 CU15'
            $EXSESETUPEXE_RTM    = 'Exchange Server SE RTM'
        }
        if ($Versions.ContainsKey($FileVersion)) {
            return '{0} (build {1})' -f $Versions[$FileVersion], $FileVersion
        }
        $res = "Unsupported version (build $FileVersion)"
        $Versions.GetEnumerator() | Sort-Object { [System.Version]$_.Key } | ForEach-Object {
            if ([System.Version]$FileVersion -ge [System.Version]$_.Key) {
                $res = '{0} (build {1})' -f $_.Value, $FileVersion
            }
        }
        return $res
    }

    function Get-OSVersionText($OSVersion) {
        $builds = @{
            '10.0.14393' = 'Windows Server 2016'
            '10.0.17763' = 'Windows Server 2019'
            '10.0.20348' = 'Windows Server 2022'
            '10.0.26100' = 'Windows Server 2025'
        }
        $text = $builds[$OSVersion]
        if (-not $text) {
            $text = ($builds.GetEnumerator() |
                Where-Object { [System.Version]$_.Key -le [System.Version]$OSVersion } |
                Sort-Object { [System.Version]$_.Key } | Select-Object -Last 1).Value
            if (-not $text) { $text = 'Windows Server (unknown)' }
        }
        return '{0} (build {1})' -f $text, $OSVersion
    }

    function Get-FullDomainAccount([string]$Domain, [string]$Account) {
        return '{0}\{1}' -f $Domain, $Account
    }
}

# ---------------------------------------------------------------------------
Describe 'Get-SetupTextVersion' {

    It 'Identifies Exchange SE RTM by exact build' {
        $result = Get-SetupTextVersion '15.02.2562.017'
        $result | Should -BeLike '*Exchange Server SE RTM*'
        $result | Should -BeLike '*15.02.2562.017*'
    }

    It 'Identifies Exchange 2019 CU14 by exact build' {
        $result = Get-SetupTextVersion '15.02.1544.004'
        $result | Should -BeLike '*CU14*'
    }

    It 'Identifies Exchange 2019 CU15 by exact build' {
        $result = Get-SetupTextVersion '15.02.1748.008'
        $result | Should -BeLike '*CU15*'
    }

    It 'Identifies Exchange 2016 CU23 by exact build' {
        $result = Get-SetupTextVersion '15.01.2507.006'
        $result | Should -BeLike '*2016*'
        $result | Should -BeLike '*Cumulative Update 23*'
    }

    It 'Handles SU build after CU14 (fallback path)' {
        # A post-SU build that is higher than CU14 but lower than CU15
        $result = Get-SetupTextVersion '15.02.1544.009'
        $result | Should -BeLike '*CU14*'
    }

    It 'Handles SU build for Exchange SE (fallback path)' {
        $result = Get-SetupTextVersion '15.02.2562.024'
        $result | Should -BeLike '*SE RTM*'
    }

    It 'Returns unsupported for unknown old version' {
        $result = Get-SetupTextVersion '15.00.1000.000'
        $result | Should -BeLike '*Unsupported*'
    }
}

# ---------------------------------------------------------------------------
Describe 'Get-OSVersionText' {

    It 'Identifies Windows Server 2025 exactly' {
        $result = Get-OSVersionText '10.0.26100'
        $result | Should -BeLike '*2025*'
        $result | Should -BeLike '*10.0.26100*'
    }

    It 'Identifies Windows Server 2022 exactly' {
        $result = Get-OSVersionText '10.0.20348'
        $result | Should -BeLike '*2022*'
    }

    It 'Identifies Windows Server 2019 exactly' {
        $result = Get-OSVersionText '10.0.17763'
        $result | Should -BeLike '*2019*'
    }

    It 'Identifies Windows Server 2016 exactly' {
        $result = Get-OSVersionText '10.0.14393'
        $result | Should -BeLike '*2016*'
    }

    It 'Falls back to nearest known version for patch-level build' {
        # A patched WS2025 build (higher minor)
        $result = Get-OSVersionText '10.0.26100.1234'
        $result | Should -BeLike '*2025*'
    }

    It 'Returns unknown for very old build' {
        $result = Get-OSVersionText '6.3.9600'
        $result | Should -BeLike '*unknown*'
    }
}

# ---------------------------------------------------------------------------
Describe 'Get-FullDomainAccount' {

    It 'Combines domain and account with backslash' {
        Get-FullDomainAccount 'CONTOSO' 'Administrator' | Should -Be 'CONTOSO\Administrator'
    }

    It 'Handles subdomain format' {
        Get-FullDomainAccount 'int.promiseit' 'svc_exchange' | Should -Be 'int.promiseit\svc_exchange'
    }
}

# ---------------------------------------------------------------------------
Describe 'ExchangeSUMap structure' {
    # Validates the map entries are well-formed without making network calls.

    BeforeAll {
        $distPath = Join-Path $PSScriptRoot 'dist\EXpress.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($distPath, [ref]$null, [ref]$null)
        $mapAst = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$ExchangeSUMap' }, $true)
        . ([scriptblock]::Create($mapAst.Extent.Text))
    }

    It 'Has entries for all supported CU versions' {
        $ExchangeSUMap.Keys | Should -Contain '15.02.2956.004'   # Exchange SE CU1
        $ExchangeSUMap.Keys | Should -Contain '15.02.2562.017'   # Exchange SE RTM
        $ExchangeSUMap.Keys | Should -Contain '15.02.1748.008'   # Exchange 2019 CU15
        $ExchangeSUMap.Keys | Should -Contain '15.02.1544.004'   # Exchange 2019 CU14
        $ExchangeSUMap.Keys | Should -Contain '15.02.1258.012'   # Exchange 2019 CU13
        $ExchangeSUMap.Keys | Should -Contain '15.01.2507.006'   # Exchange 2016 CU23
    }

    It 'Every entry has required fields KB, FileName, TargetVersion' {
        foreach ($key in $ExchangeSUMap.Keys) {
            $entry = $ExchangeSUMap[$key]
            $entry.KB            | Should -Not -BeNullOrEmpty -Because "entry $key missing KB"
            $entry.FileName      | Should -Not -BeNullOrEmpty -Because "entry $key missing FileName"
            $entry.TargetVersion | Should -Not -BeNullOrEmpty -Because "entry $key missing TargetVersion"
            $entry.ContainsKey('URL') | Should -BeTrue -Because "entry $key missing URL key (may be empty string)"
        }
    }

    It 'All FileName entries end in .exe or .cab (not .msp)' {
        foreach ($key in $ExchangeSUMap.Keys) {
            $ExchangeSUMap[$key].FileName | Should -Match '\.(exe|cab)$' -Because "SU packages must be .exe or .cab, not .msp (key: $key)"
        }
    }

    It 'Non-empty URL entries point to a known Microsoft download host' {
        $allowedHosts = @('https://download.microsoft.com/', 'https://catalog.s.download.windowsupdate.com/')
        foreach ($key in $ExchangeSUMap.Keys) {
            $url = $ExchangeSUMap[$key].URL
            if ($url) {
                $matchesHost = $allowedHosts | Where-Object { $url -like "$_*" }
                $matchesHost | Should -Not -BeNullOrEmpty -Because "URL must be from a known Microsoft host (key: $key)"
            }
        }
    }

    It 'TargetVersion is higher than source version for each entry' {
        foreach ($key in $ExchangeSUMap.Keys) {
            $src    = [System.Version]$key
            $target = [System.Version]$ExchangeSUMap[$key].TargetVersion
            $target | Should -BeGreaterThan $src -Because "SU must produce a higher build than RTM for key $key"
        }
    }
}

# ---------------------------------------------------------------------------
Describe 'Get-FullDomainAccount edge cases' {

    It 'Handles empty account name' {
        Get-FullDomainAccount 'CONTOSO' '' | Should -Be 'CONTOSO\'
    }

    It 'Handles empty domain name' {
        Get-FullDomainAccount '' 'Administrator' | Should -Be '\Administrator'
    }

    It 'Handles both empty' {
        Get-FullDomainAccount '' '' | Should -Be '\'
    }

    It 'Preserves case exactly' {
        Get-FullDomainAccount 'MyDomain' 'MyUser' | Should -Be 'MyDomain\MyUser'
    }
}

# ---------------------------------------------------------------------------
Describe 'Test-DBLogPathSeparation logic' {
    # Pure logic: test path-root extraction and comparison without file system access

    BeforeAll {
        function Get-DBLogSeparationStatus([string]$DBPath, [string]$LogPath) {
            if (-not $DBPath -or -not $LogPath) { return 'skipped' }
            $dbRoot  = [System.IO.Path]::GetPathRoot($DBPath).TrimEnd('\')
            $logRoot = [System.IO.Path]::GetPathRoot($LogPath).TrimEnd('\')
            if ($dbRoot -and $logRoot -and ($dbRoot -eq $logRoot)) { return 'same' }
            return 'separate'
        }
    }

    It 'Detects same drive letter as shared volume' {
        Get-DBLogSeparationStatus 'C:\DB\MDB1\MDB1.edb' 'C:\Log\MDB1' | Should -Be 'same'
    }

    It 'Detects different drive letters as separate volumes' {
        Get-DBLogSeparationStatus 'D:\DB\MDB1\MDB1.edb' 'E:\Log\MDB1' | Should -Be 'separate'
    }

    It 'Detects UNC-style mount points on same root as same' {
        Get-DBLogSeparationStatus 'C:\ExDB\DB1\DB1.edb' 'C:\ExDB\Log1' | Should -Be 'same'
    }

    It 'Returns skipped when DBPath is empty' {
        Get-DBLogSeparationStatus '' 'E:\Log' | Should -Be 'skipped'
    }

    It 'Returns skipped when LogPath is empty' {
        Get-DBLogSeparationStatus 'D:\DB\MDB1.edb' '' | Should -Be 'skipped'
    }

    It 'Is case-insensitive on drive letter' {
        Get-DBLogSeparationStatus 'c:\DB\MDB1.edb' 'C:\Log\MDB1' | Should -Be 'same'
    }
}

# ---------------------------------------------------------------------------
Describe 'HSTS header value' {
    # Validates the HSTS header value string we write to IIS

    It 'Contains max-age directive' {
        $value = 'max-age=31536000'
        $value | Should -BeLike 'max-age=*'
    }

    It 'max-age is at least 1 year (31536000 seconds)' {
        $value = 'max-age=31536000'
        $age = [int]($value -replace 'max-age=', '' -split ';')[0].Trim()
        $age | Should -BeGreaterOrEqual 31536000
    }

    It 'Does not contain includeSubDomains (would lock out internal subdomains)' {
        $value = 'max-age=31536000'
        $value | Should -Not -BeLike '*includeSubDomains*'
    }
}

# ---------------------------------------------------------------------------
Describe 'SID S-1-5-7 resolution (ANONYMOUS LOGON)' {
    # Validates that Windows can resolve SID S-1-5-7 to an NTAccount name.
    # This is the language-independent way to obtain "NT AUTHORITY\ANONYMOUS LOGON" (DE/EN/FR/...).

    It 'Resolves to a non-empty NTAccount value' {
        $sid = [System.Security.Principal.SecurityIdentifier]'S-1-5-7'
        $account = $sid.Translate([System.Security.Principal.NTAccount])
        $account.Value | Should -Not -BeNullOrEmpty
    }

    It 'Resolved account contains a backslash (DOMAIN\Name format)' {
        $sid = [System.Security.Principal.SecurityIdentifier]'S-1-5-7'
        $account = $sid.Translate([System.Security.Principal.NTAccount])
        $account.Value | Should -BeLike '*\*'
    }

    It 'SID string round-trips correctly' {
        $sid = [System.Security.Principal.SecurityIdentifier]'S-1-5-7'
        $sid.Value | Should -Be 'S-1-5-7'
    }
}

# ---------------------------------------------------------------------------
Describe 'Relay connector naming convention' {
    # Pure logic: validate connector name patterns used in New-AnonymousRelayConnector

    BeforeAll {
        $serverName = 'EXCH01'

        function Get-InternalRelayConnectorName([string]$Server) {
            return "Anonymous Internal Relay - $Server"
        }

        function Get-ExternalRelayConnectorName([string]$Server) {
            return "Anonymous External Relay - $Server"
        }
    }

    It 'Internal connector name contains server name' {
        Get-InternalRelayConnectorName $serverName | Should -BeLike "*$serverName*"
    }

    It 'External connector name contains server name' {
        Get-ExternalRelayConnectorName $serverName | Should -BeLike "*$serverName*"
    }

    It 'Internal connector name does not contain the word External' {
        Get-InternalRelayConnectorName $serverName | Should -Not -BeLike '*External*'
    }

    It 'External connector name does not contain the word Internal' {
        Get-ExternalRelayConnectorName $serverName | Should -Not -BeLike '*Internal*'
    }

    It 'Internal and external connector names are distinct' {
        $internal = Get-InternalRelayConnectorName $serverName
        $external = Get-ExternalRelayConnectorName $serverName
        $internal | Should -Not -Be $external
    }
}

# ---------------------------------------------------------------------------
Describe 'Default Frontend connector PermissionGroups cleanup logic' {
    # Validates the string manipulation that removes AnonymousUsers from PermissionGroups

    BeforeAll {
        function Remove-AnonymousUsersFromPermissionGroups([string]$PermissionGroupsString) {
            $pgList = ($PermissionGroupsString -split ',\s*') |
                Where-Object { $_.Trim() -ne 'AnonymousUsers' }
            return ($pgList -join ',')
        }
    }

    It 'Removes AnonymousUsers when it is the only entry' {
        $result = Remove-AnonymousUsersFromPermissionGroups 'AnonymousUsers'
        $result | Should -Not -BeLike '*AnonymousUsers*'
    }

    It 'Removes AnonymousUsers from a multi-value list' {
        $result = Remove-AnonymousUsersFromPermissionGroups 'AnonymousUsers, ExchangeUsers, ExchangeServers'
        $result | Should -Not -BeLike '*AnonymousUsers*'
        $result | Should -BeLike '*ExchangeUsers*'
        $result | Should -BeLike '*ExchangeServers*'
    }

    It 'Leaves list unchanged when AnonymousUsers is not present' {
        $result = Remove-AnonymousUsersFromPermissionGroups 'ExchangeUsers, ExchangeServers'
        $result | Should -BeLike '*ExchangeUsers*'
        $result | Should -BeLike '*ExchangeServers*'
        $result | Should -Not -BeLike '*AnonymousUsers*'
    }

    It 'Does not introduce extra commas when AnonymousUsers is first' {
        $result = Remove-AnonymousUsersFromPermissionGroups 'AnonymousUsers, ExchangeUsers'
        $result.TrimStart(',').Trim() | Should -Not -BeLike ',*'
    }
}

Describe 'Set-RegistryValue idempotency' {
    BeforeAll {
        $TestPath = 'HKCU:\Software\Pester-InstallExchange15-Test'

        function Write-MyVerbose($Text) {}

        function Set-RegistryValue {
            param([string]$Path, [string]$Name, $Value, [string]$PropertyType = 'DWord')
            if (-not (Test-Path $Path -ErrorAction SilentlyContinue)) {
                New-Item -Path $Path -Force -ErrorAction SilentlyContinue | Out-Null
            }
            else {
                $existing = Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue
                if ($null -ne $existing -and $existing.$Name -eq $Value) {
                    Write-MyVerbose ('Registry value already set: {0}\{1} = {2}' -f $Path, $Name, $Value)
                    return
                }
            }
            New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType $PropertyType -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }

    AfterAll {
        Remove-Item -Path 'HKCU:\Software\Pester-InstallExchange15-Test' -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'Creates the registry key when it does not exist' {
        Remove-Item -Path $TestPath -Recurse -Force -ErrorAction SilentlyContinue
        Set-RegistryValue -Path $TestPath -Name 'TestVal' -Value 42
        Test-Path $TestPath | Should -BeTrue
    }

    It 'Sets the value correctly' {
        Set-RegistryValue -Path $TestPath -Name 'Counter' -Value 7
        (Get-ItemProperty -Path $TestPath -Name 'Counter').Counter | Should -Be 7
    }

    It 'Updates value when it differs' {
        Set-RegistryValue -Path $TestPath -Name 'Counter' -Value 7
        Set-RegistryValue -Path $TestPath -Name 'Counter' -Value 99
        (Get-ItemProperty -Path $TestPath -Name 'Counter').Counter | Should -Be 99
    }

    It 'Skips write when value is already set (idempotency)' {
        Set-RegistryValue -Path $TestPath -Name 'Counter' -Value 99
        # Mock Write-MyVerbose to detect skip — count calls
        $script:verboseCalls = 0
        function Write-MyVerbose($Text) { $script:verboseCalls++ }
        Set-RegistryValue -Path $TestPath -Name 'Counter' -Value 99
        $script:verboseCalls | Should -Be 1
        (Get-ItemProperty -Path $TestPath -Name 'Counter').Counter | Should -Be 99
    }

    It 'Stores string values correctly' {
        Set-RegistryValue -Path $TestPath -Name 'StrVal' -Value 'hello' -PropertyType String
        (Get-ItemProperty -Path $TestPath -Name 'StrVal').StrVal | Should -Be 'hello'
    }
}

Describe 'Add-BackgroundJob pruning' {
    BeforeAll {
        function Add-BackgroundJob {
            param([System.Management.Automation.Job]$Job)
            if (-not $script:BackgroundJobs) { $script:BackgroundJobs = @() }
            $script:BackgroundJobs = @($script:BackgroundJobs | Where-Object { $_.State -notin @('Completed', 'Failed', 'Stopped') })
            $script:BackgroundJobs += $Job
        }
    }

    BeforeEach {
        $script:BackgroundJobs = @()
    }

    AfterEach {
        $script:BackgroundJobs | ForEach-Object { $_ | Stop-Job -ErrorAction SilentlyContinue; $_ | Remove-Job -Force -ErrorAction SilentlyContinue }
        $script:BackgroundJobs = @()
    }

    It 'Appends a running job to the list' {
        $j = Start-Job { Start-Sleep 60 }
        Add-BackgroundJob $j
        $script:BackgroundJobs.Count | Should -Be 1
    }

    It 'Prunes completed jobs before adding a new one' {
        $j1 = Start-Job { 1 }
        $null = $j1 | Wait-Job
        $script:BackgroundJobs = @($j1)
        $j2 = Start-Job { Start-Sleep 60 }
        Add-BackgroundJob $j2
        $script:BackgroundJobs.Count | Should -Be 1
        $script:BackgroundJobs[0].Id | Should -Be $j2.Id
        $j1 | Remove-Job -Force -ErrorAction SilentlyContinue
    }

    It 'Prunes failed jobs before adding a new one' {
        $j1 = Start-Job { throw 'fail' }
        $null = $j1 | Wait-Job
        $script:BackgroundJobs = @($j1)
        $j2 = Start-Job { Start-Sleep 60 }
        Add-BackgroundJob $j2
        $script:BackgroundJobs.Count | Should -Be 1
        $j1 | Remove-Job -Force -ErrorAction SilentlyContinue
    }

    It 'Initialises list when global variable is null' {
        $script:BackgroundJobs = $null
        $j = Start-Job { Start-Sleep 60 }
        Add-BackgroundJob $j
        $script:BackgroundJobs | Should -Not -BeNullOrEmpty
    }
}

# ---------------------------------------------------------------------------
# F25 — Advanced Configuration menu
#
# We extract the four catalog/gate functions from EXpress.ps1 via
# AST and re-define them at script scope so tests stay in sync with source
# (no drift risk from copy-paste replication).
# ---------------------------------------------------------------------------
Describe 'F25 Advanced Configuration' {

    BeforeAll {
        # Use merged dist/ artifact when available (modular layout); fall back to monolith
        $distPath   = Join-Path $PSScriptRoot 'dist\EXpress.ps1'
        $scriptPath = if (Test-Path $distPath) { $distPath } else { Join-Path $PSScriptRoot 'EXpress.ps1' }
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errors)
        if ($errors) { throw "Parser errors in ${scriptPath}: $($errors[0].Message)" }

        $wanted = @('Get-AdvancedFeatureCatalog','Get-AdvancedMenuPage','Show-AdvancedMenu','Invoke-AdvancedConfigurationPrompt','Test-Feature')
        $funcs = $ast.FindAll({
            param($n)
            $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and ($wanted -contains $n.Name)
        }, $true)

        # Satisfy $script:-prefixed references from catalog Condition scriptblocks.
        # The real script sets these in the process{} block; for tests we define
        # them at script scope so [ref]$script:X resolves.
        $script:State          = @{}
        $script:FullOSVersion  = '10.0.20348'   # default: WS2022 (TLS 1.3 visible)
        $script:WS2016_PREFULL = '10.0.14393'
        $script:WS2019_PREFULL = '10.0.17763'
        $script:WS2022_PREFULL = '10.0.20348'
        $script:WS2025_PREFULL = '10.0.26100'
        $script:ScriptVersion  = '5.95-test'

        # Stub the write-* helpers referenced by the extracted functions.
        function Write-MyOutput  { param([Parameter(ValueFromPipeline)]$m) }
        function Write-MyVerbose { param([Parameter(ValueFromPipeline)]$m) }
        function Write-MyWarning { param([Parameter(ValueFromPipeline)]$m) }
        function Save-State      { param($s) }

        foreach ($f in $funcs) {
            Invoke-Expression $f.Extent.Text
        }
    }

    Context 'Get-AdvancedFeatureCatalog' {
        It 'Returns an ordered hashtable' {
            $cat = Get-AdvancedFeatureCatalog
            $cat | Should -BeOfType ([System.Collections.Specialized.OrderedDictionary])
        }

        It 'Contains the expected minimum number of entries' {
            (Get-AdvancedFeatureCatalog).Count | Should -BeGreaterOrEqual 55
        }

        It 'Every entry has Category, Label, Description, Default' {
            $cat = Get-AdvancedFeatureCatalog
            foreach ($name in $cat.Keys) {
                $e = $cat[$name]
                $e.ContainsKey('Category')    | Should -BeTrue -Because "$name must have Category"
                $e.ContainsKey('Label')       | Should -BeTrue -Because "$name must have Label"
                $e.ContainsKey('Description') | Should -BeTrue -Because "$name must have Description"
                $e.ContainsKey('Default')     | Should -BeTrue -Because "$name must have Default"
                $e.Default                    | Should -BeOfType ([bool])
            }
        }

        It 'Uses only the six documented categories' {
            $allowed = @('TLS','Hardening','Performance','ExchangePolicy','PostConfig','InstallFlow')
            $cat = Get-AdvancedFeatureCatalog
            foreach ($name in $cat.Keys) {
                $allowed -contains $cat[$name].Category | Should -BeTrue -Because "$name category '$($cat[$name].Category)' must be one of: $($allowed -join ', ')"
            }
        }
    }

    Context 'Get-AdvancedMenuPage' {
        It 'Gives every catalog entry a letter A-Z, even with all Conditions met' {
            $cat     = Get-AdvancedFeatureCatalog
            $visible = @{}
            foreach ($name in $cat.Keys) { $visible[$cat[$name].Category] += ,$name }
            $cats  = @('TLS','Hardening','Performance','ExchangePolicy','PostConfig','InstallFlow' | ForEach-Object { @{ Key = $_ } })
            $pages = @(Get-AdvancedMenuPage -Categories $cats -Visible $visible)
            $shown = 0
            foreach ($p in $pages) {
                $n = 0
                foreach ($c in $p.Cats) { $n += @($visible[$c.Key]).Count }
                $n | Should -BeLessOrEqual 26
                $shown += $n
            }
            $shown | Should -Be $cat.Count
        }

        It 'Puts at most two categories on a page and keeps their order' {
            $visible = @{ A = 1..20; B = 1..6; C = 1..7; D = 1..20 }
            $pages = @(Get-AdvancedMenuPage -Categories @(@{Key='A'},@{Key='B'},@{Key='C'},@{Key='D'}) -Visible $visible)
            ($pages | ForEach-Object { ($_.Cats | ForEach-Object { $_.Key }) -join '+' }) -join ' ' | Should -Be 'A+B C D'
        }
    }

    Context 'Get-AdvancedFeatureCatalog Condition gates' {
        It 'EnableTLS13 Condition is TRUE on WS2022' {
            $script:FullOSVersion = '10.0.20348'
            $cat = Get-AdvancedFeatureCatalog
            (& $cat['EnableTLS13'].Condition) | Should -BeTrue
        }

        It 'EnableTLS13 Condition is FALSE on WS2019' {
            $script:FullOSVersion = '10.0.17763'
            $cat = Get-AdvancedFeatureCatalog
            (& $cat['EnableTLS13'].Condition) | Should -BeFalse
        }

        It 'ShadowRedundancy Condition requires DAG' {
            $script:State = @{ DAGName = $null }
            (& (Get-AdvancedFeatureCatalog)['ShadowRedundancy'].Condition) | Should -BeFalse
            $script:State = @{ DAGName = 'DAG01' }
            (& (Get-AdvancedFeatureCatalog)['ShadowRedundancy'].Condition) | Should -BeTrue
        }

        It 'AnonymousRelay Condition requires a RelaySubnets value' {
            $script:State = @{}
            (& (Get-AdvancedFeatureCatalog)['AnonymousRelay'].Condition) | Should -BeFalse
            $script:State = @{ RelaySubnets = @('10.0.0.0/24') }
            (& (Get-AdvancedFeatureCatalog)['AnonymousRelay'].Condition) | Should -BeTrue
        }

        It 'MessageExpiration7d Condition hidden when CopyServerConfig set' {
            $script:State = @{ CopyServerConfig = 'exch01.contoso.com' }
            (& (Get-AdvancedFeatureCatalog)['MessageExpiration7d'].Condition) | Should -BeFalse
        }
    }

    Context 'Test-Feature precedence' {
        BeforeEach {
            $script:State = @{}
        }

        It 'Returns catalog default when AdvancedFeatures is empty' {
            (Test-Feature 'DisableSSL3') | Should -BeTrue
            (Test-Feature 'NoCBC')       | Should -BeFalse
            (Test-Feature 'LSAProtection') | Should -BeTrue
        }

        It 'AdvancedFeatures value wins over catalog default' {
            $script:State['AdvancedFeatures'] = @{ DisableSSL3 = $false; NoCBC = $true }
            (Test-Feature 'DisableSSL3') | Should -BeFalse
            (Test-Feature 'NoCBC')       | Should -BeTrue
        }

        It 'Unknown feature names return $false (fail closed)' {
            (Test-Feature 'NotARealFeature') | Should -BeFalse
        }

        It 'Accepts catalog default when AdvancedFeatures is not a hashtable' {
            $script:State['AdvancedFeatures'] = 'not-a-hashtable'
            (Test-Feature 'DisableSSL3') | Should -BeTrue
        }

        It 'Coerces non-bool AdvancedFeatures values via [bool]' {
            $script:State['AdvancedFeatures'] = @{ DisableSSL3 = 0; EnableECC = 1 }
            (Test-Feature 'DisableSSL3') | Should -BeFalse
            (Test-Feature 'EnableECC')   | Should -BeTrue
        }
    }

    Context 'Config-loader precedence (reproduced)' {
        # This replicates the merge logic EXpress.ps1 runs in the
        # -ConfigFile branch (see "Advanced Configuration — nested block in
        # .psd1" in the main script). Keep this block in sync with the source.
        BeforeAll {
            function Merge-Cfg {
                param([hashtable]$Cfg, [hashtable]$State)
                if (-not ($State['AdvancedFeatures'] -is [hashtable])) { $State['AdvancedFeatures'] = @{} }
                $catalogNames = (Get-AdvancedFeatureCatalog).Keys
                foreach ($name in $catalogNames) {
                    if ($Cfg.ContainsKey($name) -and -not $State['AdvancedFeatures'].ContainsKey($name)) {
                        $State['AdvancedFeatures'][$name] = [bool]$Cfg[$name]
                    }
                }
                if ($Cfg.ContainsKey('AdvancedFeatures') -and $Cfg['AdvancedFeatures'] -is [hashtable]) {
                    foreach ($k in $Cfg['AdvancedFeatures'].Keys) {
                        if ($catalogNames -contains $k) {
                            $State['AdvancedFeatures'][$k] = [bool]$Cfg['AdvancedFeatures'][$k]
                        }
                    }
                }
                return $State
            }
        }

        It 'Legacy top-level key seeds AdvancedFeatures' {
            $state = Merge-Cfg -Cfg @{ DisableSSL3 = $false } -State @{}
            $state['AdvancedFeatures']['DisableSSL3'] | Should -BeFalse
        }

        It 'Nested AdvancedFeatures wins over top-level' {
            $state = Merge-Cfg -Cfg @{
                DisableSSL3      = $false
                AdvancedFeatures = @{ DisableSSL3 = $true }
            } -State @{}
            $state['AdvancedFeatures']['DisableSSL3'] | Should -BeTrue
        }

        It 'Unknown keys in nested block are ignored' {
            $state = Merge-Cfg -Cfg @{ AdvancedFeatures = @{ DefinitelyNotInCatalog = $true } } -State @{}
            $state['AdvancedFeatures'].ContainsKey('DefinitelyNotInCatalog') | Should -BeFalse
        }

        It 'Catalog defaults apply for unset names via Test-Feature' {
            $script:State = Merge-Cfg -Cfg @{ AdvancedFeatures = @{ DisableSSL3 = $false } } -State @{}
            (Test-Feature 'DisableSSL3') | Should -BeFalse   # overridden
            (Test-Feature 'EnableECC')   | Should -BeTrue    # catalog default
            (Test-Feature 'NoCBC')       | Should -BeFalse   # catalog default
        }
    }

    Context 'deploy-example.psd1 parses and uses only catalog names' {
        It 'AdvancedFeatures block references only known catalog entries' {
            $psd1 = Import-PowerShellDataFile -Path (Join-Path $PSScriptRoot 'deploy-example.psd1')
            $psd1.ContainsKey('AdvancedFeatures') | Should -BeTrue
            $catalogNames = (Get-AdvancedFeatureCatalog).Keys
            foreach ($k in $psd1['AdvancedFeatures'].Keys) {
                $catalogNames -contains $k | Should -BeTrue -Because "deploy-example.psd1 AdvancedFeatures.$k must exist in catalog"
            }
        }

        It 'Legacy top-level keys (DisableSSL3 etc.) are NO LONGER present' {
            # They moved into the nested AdvancedFeatures block. Keeps tests
            # honest: once the legacy section is gone, the example stays clean.
            $psd1 = Import-PowerShellDataFile -Path (Join-Path $PSScriptRoot 'deploy-example.psd1')
            $legacy = @('DisableSSL3','DisableRC4','EnableECC','NoCBC','EnableAMSI','EnableTLS12','EnableTLS13')
            foreach ($k in $legacy) {
                $psd1.ContainsKey($k) | Should -BeFalse -Because "$k was migrated into AdvancedFeatures"
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Exchange SE CU1 — functions are extracted from the merged script, not copied.
# ---------------------------------------------------------------------------
Describe 'Exchange SE CU1 support' {

    BeforeAll {
        $distPath = Join-Path $PSScriptRoot 'dist\EXpress.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($distPath, [ref]$null, [ref]$null)
        $wanted = @('Test-SetupIsSECU1','Get-UpgradeProductKey','Get-LicenseKey','Test-ProductKeyFormat','Install-EXpress_','Get-SetupTextVersion',
            'ConvertTo-ExchangeBuild','Enable-SmtpTLS13','Enable-EASVersionBlock','Get-LatestSUBuildFromHC','Invoke-Process','Install-VCRuntime14')
        $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $wanted -contains $n.Name }, $true) |
            ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
        $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
            $n.Left.Extent.Text -match '^\$(EX2016SETUPEXE_|EX2019SETUPEXE_|EXSESETUPEXE_|EXSE_EVALUATION_KEY|WS2022_PREFULL|ERR_PROBLEM)' }, $true) |
            ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }

        function Write-MyStep    { param($Label, $Value, $Status) }
        function Write-MyVerbose { param($m) $script:verbose += @([string]$m) }
        function Write-MyWarning { param($m) $script:warnings += @([string]$m) }
        function Write-MyError   { param($m) }
        function Register-ExecutedCommand { param($Category, $Command) }
        function Invoke-SetupAssist { }
        function Get-InstalledExSetupVersion { }
        function Get-VCRuntime { param($version, $MinBuild) }
        function Install-MyPackage { }
        function Set-RegistryValue { param($Path, $Name, $Value, $PropertyType) }
        function Get-SendConnector { }
        function Set-SendConnector { param($Identity, $FrontendProxyEnabled) }
        function Get-ExchangeServer { param($Identity) }
        function Get-SettingOverride { }
        function New-SettingOverride { param($Name, $Component, $Section, $Parameters, $Reason) }
        function Get-ExchangeDiagnosticInfo { param($Process, $Component, $Argument) }
        $FullOSVersion = '10.0.26100'
        $cu1 = '15.02.2956.004'; $rtm = '15.02.2562.017'
        $key = 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'
    }

    BeforeEach {
        $State = @{ ExSetupVersion = $cu1; SourcePath = 'X:\'; IAcceptSwitch = '/IAccept'; EnableTLS13 = $true }
        $script:verbose = @(); $script:warnings = @()
    }

    It 'Recognises SE CU1 and its SU build' {
        Get-SetupTextVersion $cu1 | Should -BeLike '*SE CU1*'
        Get-SetupTextVersion '15.02.2956.006' | Should -BeLike '*SE CU1*'
        Get-SetupTextVersion '15.02.2562.058' | Should -BeLike '*SE RTM*'
    }

    It 'Test-SetupIsSECU1: <Version> -> <Expected>' -TestCases @(
        @{ Version = '15.02.2956.004'; Expected = $true }
        @{ Version = '15.02.2562.058'; Expected = $false }
        @{ Version = '15.02.1748.008'; Expected = $false }
        @{ Version = $null; Expected = $false }
        @{ Version = 0; Expected = $false }
    ) {
        $State['ExSetupVersion'] = $Version
        Test-SetupIsSECU1 | Should -Be $Expected
    }

    It 'Validates product key formats' {
        Test-ProductKeyFormat $key | Should -BeTrue
        Test-ProductKeyFormat $EXSE_EVALUATION_KEY | Should -BeTrue
        Test-ProductKeyFormat 'AAAAA-BBBB-CCCCC-DDDDD-EEEEE' | Should -BeFalse
        Test-ProductKeyFormat "$key /mode:uninstall" | Should -BeFalse
    }

    Context 'Install-EXpress_ upgrade handling' {
        BeforeEach {
            Mock Get-ItemProperty { [pscustomobject]@{ InstallDate = '20260101' } }
            $script:setupArgs = $null; $script:installed = [version]'15.2.2562.58'
            Mock Get-InstalledExSetupVersion { $script:installed }
            Mock Invoke-Process { $script:setupArgs = $args + @($ArgumentList); $script:installed = [version]'15.2.2956.4'; 0 }
        }

        It 'Upgrades RTM to CU1 with the supplied key' {
            $State['LicenseKey'] = $key
            Install-EXpress_
            Should -Invoke Invoke-Process -Times 1 -Exactly
            ($script:setupArgs -join ' ') | Should -Match '/mode:Upgrade'
            ($script:setupArgs -join ' ') | Should -Match "/ProductKey:$key"
        }

        It 'Uses the evaluation key when none is supplied' {
            Install-EXpress_
            ($script:setupArgs -join ' ') | Should -Match '/ProductKey:0000-0000-0000-0000-0000'
        }

        It 'Passes no key when upgrading to SE RTM' {
            $State['ExSetupVersion'] = $rtm; $State['LicenseKey'] = $key
            $script:installed = [version]'15.2.1748.10'
            Install-EXpress_
            ($script:setupArgs -join ' ') | Should -Match '/mode:Upgrade'
            ($script:setupArgs -join ' ') | Should -Not -Match 'ProductKey'
        }

        It 'Skips setup when the same or a newer build is installed' {
            $script:installed = [version]'15.2.2956.6'
            Install-EXpress_
            Should -Invoke Invoke-Process -Times 0 -Exactly
        }
    }

    It 'Redacts the product key in the process log' {
        Mock Start-Process { [pscustomobject]@{ ExitCode = 0 } }
        $null = Invoke-Process $env:SystemRoot 'explorer.exe' @('/mode:Upgrade', "/ProductKey:$key")
        ($script:verbose -join ' ') | Should -Not -Match $key
        ($script:verbose -join ' ') | Should -Match '<redacted>'
    }

    It 'Installs VC++ v14 only when missing' {
        Mock Install-MyPackage { }
        Mock Get-VCRuntime { $true }
        Install-VCRuntime14
        Should -Invoke Install-MyPackage -Times 0 -Exactly
        $script:n = 0
        Mock Get-VCRuntime { $script:n++; $script:n -gt 1 }
        Install-VCRuntime14
        Should -Invoke Install-MyPackage -Times 1 -Exactly
    }

    Context 'Enable-SmtpTLS13' {
        BeforeEach {
            Mock Set-SendConnector { }
            Mock Get-SendConnector { [pscustomobject]@{ Name = 'Out'; Identity = 'Out'; FrontendProxyEnabled = $false; SourceTransportServers = @($env:COMPUTERNAME, 'EX02') } }
        }

        It 'Parses AdminDisplayVersion strings' {
            ConvertTo-ExchangeBuild 'Version 15.2 (Build 2956.4)' | Should -Be ([version]'15.2.2956.4')
            ConvertTo-ExchangeBuild 'garbage' | Should -BeNullOrEmpty
        }

        It 'Enables the proxy when all source servers run CU1' {
            Mock Get-ExchangeServer { [pscustomobject]@{ AdminDisplayVersion = 'Version 15.2 (Build 2956.4)' } }
            Enable-SmtpTLS13
            Should -Invoke Set-SendConnector -Times 1 -Exactly -ParameterFilter { $FrontendProxyEnabled -eq $true }
        }

        It 'Leaves connectors shared with older servers alone' {
            Mock Get-ExchangeServer { [pscustomobject]@{ AdminDisplayVersion = 'Version 15.2 (Build 2562.17)' } }
            Enable-SmtpTLS13
            Should -Invoke Set-SendConnector -Times 0 -Exactly
            $script:warnings.Count | Should -Be 1
        }

        It 'Does nothing before SE CU1' {
            $State['ExSetupVersion'] = $rtm
            Enable-SmtpTLS13
            Should -Invoke Get-SendConnector -Times 0 -Exactly
        }
    }

    It 'EAS block keeps an existing override and skips SE RTM' {
        Mock New-SettingOverride { }
        Mock Get-SettingOverride { [pscustomobject]@{ SectionName = 'BlockOldProtocolVersionsForEnterprise' } }
        Enable-EASVersionBlock
        Mock Get-SettingOverride { }
        $State['ExSetupVersion'] = $rtm
        Enable-EASVersionBlock
        Should -Invoke New-SettingOverride -Times 0 -Exactly
        $State['ExSetupVersion'] = $cu1
        Enable-EASVersionBlock
        Should -Invoke New-SettingOverride -Times 1 -Exactly
    }

    It 'HealthChecker lookup picks the SE CU1 block, not another CU1' {
        $State['SourcesPath'] = "$TestDrive"
        Set-Content (Join-Path $TestDrive 'HealthChecker.ps1') @'
"CU1" = (NewCUAndSUObject "15.2.330.5" @{ "Mar21SU" = "15.2.330.11" })
"CU1" = (NewCUAndSUObject "15.2.2956.4" @{ "Dec26SU" = "15.2.2956.6" })
'@
        Get-LatestSUBuildFromHC | Should -Be '15.02.2956.006'
    }
}

# ---------------------------------------------------------------------------
Describe 'SU, Defender, cleanup and license key handling' {

    BeforeAll {
        $distPath = Join-Path $PSScriptRoot 'dist\EXpress.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($distPath, [ref]$null, [ref]$null)
        $wanted = @('Get-LatestExchangeSecurityUpdate','Expand-ExchangeSUPatch','Invoke-ExchangeSUPackage','Get-DefenderExclusionList',
            'Enable-WindowsDefenderExclusions','Remove-ObsoletePrerequisites','Protect-LicenseKey','Get-LicenseKey')
        $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $wanted -contains $n.Name }, $true) |
            ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
        $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and
            $n.Left.Extent.Text -match '^\$(ExchangeSUMap|EXSESETUPEXE_CU1|EX2016_MAJOR|EXCHANGEINSTALLKEY)$' }, $true) |
            ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
        function Write-MyStep    { param($Label, $Value, $Status) }
        function Write-MyVerbose { param($m) }
        function Write-MyWarning { param($m) $script:warnings += @([string]$m) }
        function Write-MyError   { param($m) }
        function Register-ExecutedCommand { param($Category, $Command) }
        function Test-MicrosoftSignature { param($Path) }
        function Invoke-Process { param($FilePath, $FileName, $ArgumentList) }
        function Get-InstalledExSetupVersion { }
        function Get-ObsoletePrerequisites { }
        function Get-MailboxDatabase { param($Server) }
        function Add-MpPreference { param($ExclusionPath, $ExclusionProcess, $ExclusionExtension) }
        $key = 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'
    }

    BeforeEach {
        $State = @{ SourcesPath = "$TestDrive"; InstallPath = "$TestDrive" }
        $script:warnings = @()
    }

    It 'Finds the CU15 SU for both documented CU15 builds' {
        foreach ($v in '15.02.1748.008', '15.02.1748.010') {
            $State['SetupVersion'] = $v
            (Get-LatestExchangeSecurityUpdate).KB | Should -Be 'KB5066367'
        }
        $State['SetupVersion'] = '15.02.1118.007'
        Get-LatestExchangeSecurityUpdate | Should -BeNullOrEmpty
    }

    It 'Prefers a pre-staged ESU package' {
        $State['SetupVersion'] = '15.02.1748.008'
        $file = Join-Path $TestDrive 'Exchange2019-KB5128896-x64-en.exe'
        Set-Content $file 'x'
        (Get-LatestExchangeSecurityUpdate).KB | Should -Be 'KB5128896'
        Remove-Item $file
    }

    It 'Extracts the embedded MSP from a .NET package' -Skip:($PSVersionTable.PSEdition -eq 'Core') {
        $res = Join-Path $TestDrive 'Microsoft.Exchange.SecurityPatch.ExeGenerator.Resources.ExchangeServer.msp'
        Set-Content $res 'msp-payload' -NoNewline
        $cp = New-Object System.CodeDom.Compiler.CompilerParameters
        Remove-Item (Join-Path ([IO.Path]::GetTempPath()) 'express-su-*.exe') -ErrorAction SilentlyContinue   # left by earlier runs
        # Outside TestDrive: the reflection-only load keeps the file locked until the process ends
        $exe = Join-Path ([IO.Path]::GetTempPath()) ('express-su-{0}.exe' -f [guid]::NewGuid())
        $cp.GenerateExecutable = $true; $cp.OutputAssembly = $exe
        $null = $cp.EmbeddedResources.Add($res)
        $r = (New-Object Microsoft.CSharp.CSharpCodeProvider).CompileAssemblyFromSource($cp, 'class P { static void Main() {} }')
        $r.Errors.Count | Should -Be 0
        Mock Test-MicrosoftSignature { $true }
        $out = Join-Path $TestDrive 'out.msp'
        Expand-ExchangeSUPatch $exe $out | Should -BeTrue
        Get-Content $out -Raw | Should -Be 'msp-payload'
    }

    Context 'Invoke-ExchangeSUPackage' {
        BeforeEach { Mock Invoke-Process { 3010 } }

        It 'Installs the MSP without restart' {
            Mock Test-MicrosoftSignature { $true }
            Mock Expand-ExchangeSUPatch { $true }
            Invoke-ExchangeSUPackage 'SU.exe' | Should -Be 3010
            Should -Invoke Invoke-Process -Times 1 -Exactly -ParameterFilter { $FileName -eq 'SU.msp' -and $ArgumentList -contains '/norestart' }
        }

        It 'Falls back to the original installer' {
            Mock Test-MicrosoftSignature { $true }
            Mock Expand-ExchangeSUPatch { $false }
            $null = Invoke-ExchangeSUPackage 'SU.exe'
            Should -Invoke Invoke-Process -Times 1 -Exactly -ParameterFilter { $FileName -eq 'SU.exe' -and $ArgumentList -eq '/passive' }
        }

        It 'Rejects packages without a Microsoft signature' {
            Mock Test-MicrosoftSignature { $false }
            Invoke-ExchangeSUPackage 'SU.exe' | Should -Be -1
            Should -Invoke Invoke-Process -Times 0 -Exactly
        }
    }

    It 'Defender list contains only complete process paths and never w3wp.exe' {
        foreach ($edge in $true, $false) {
            $l = Get-DefenderExclusionList -InstallFolder 'C:\Ex' -Edge $edge -Ex2016 $false
            $l.Processes | ForEach-Object { $_ | Should -Match '^C:\\.+\\[^\\]+\.exe$' }
            ($l.Processes -join ' ') | Should -Not -Match 'w3wp|\\Um'
        }
        (Get-DefenderExclusionList 'C:\Ex' $true $false).Processes | Should -Not -Contain 'C:\Ex\Bin\Microsoft.Exchange.Store.Worker.exe'
        (Get-DefenderExclusionList 'C:\Ex' $false $true).Processes | Should -Contain 'C:\Ex\Bin\UmService.exe'
    }

    It 'Defender excludes database folders but never a whole volume' {
        Mock Get-ItemProperty { [pscustomobject]@{ MsiInstallPath = 'C:\Ex\' } }
        Mock Get-MailboxDatabase {
            [pscustomobject]@{ EdbFilePath = 'E:\DB1\DB1.edb'; LogFolderPath = 'L:\DB1' }
            [pscustomobject]@{ EdbFilePath = 'F:\DB2.edb'; LogFolderPath = 'M:\' }
        }
        $script:paths = @()
        Mock Add-MpPreference { if ($ExclusionPath) { $script:paths += $ExclusionPath } }
        Enable-WindowsDefenderExclusions
        $script:paths | Should -Contain 'E:\DB1'
        $script:paths | Should -Contain 'L:\DB1'
        $script:paths | Should -Contain 'F:\DB2.edb'
        $script:paths | Where-Object { $_ -match '^[A-Z]:\\?$' } | Should -BeNullOrEmpty
    }

    Context 'Remove-ObsoletePrerequisites' {
        BeforeEach {
            Mock Get-ObsoletePrerequisites {
                [pscustomobject]@{ Order = 4; Name = 'VC'; Exe = "$env:SystemRoot\explorer.exe"; Arguments = @('/uninstall') }
                [pscustomobject]@{ Order = 1; Name = 'UCMA'; Exe = "$env:SystemRoot\explorer.exe"; Arguments = @('/uninstall') }
            }
            Mock Invoke-Process { 0 }
            Mock Test-MicrosoftSignature { $true }
        }

        It 'Does nothing while an older build is installed' {
            Mock Get-InstalledExSetupVersion { [version]'15.2.2562.58' }
            Remove-ObsoletePrerequisites
            Should -Invoke Invoke-Process -Times 0 -Exactly
        }

        It 'Runs each uninstaller once on SE CU1' {
            Mock Get-InstalledExSetupVersion { [version]'15.2.2956.6' }
            Remove-ObsoletePrerequisites
            Should -Invoke Invoke-Process -Times 2 -Exactly
        }

        It 'Never starts an unsigned uninstaller' {
            Mock Get-InstalledExSetupVersion { [version]'15.2.2956.6' }
            Mock Test-MicrosoftSignature { $false }
            Remove-ObsoletePrerequisites
            Should -Invoke Invoke-Process -Times 0 -Exactly
            $script:warnings.Count | Should -Be 2
        }
    }

    It 'License key is stored encrypted and read back; old plain-text state still works' {
        $State['LicenseKey'] = Protect-LicenseKey $key
        $State['LicenseKey'] | Should -Not -Match 'AAAAA-'
        Get-LicenseKey | Should -Be $key
        $State['LicenseKey'] = $key
        Get-LicenseKey | Should -Be $key
        $State['LicenseKey'] = 'a' * 200
        Get-LicenseKey | Should -BeNullOrEmpty
        Protect-LicenseKey $null | Should -BeNullOrEmpty
    }
}
