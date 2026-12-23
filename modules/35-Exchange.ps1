    function Test-SetupIsSECU1 {
        # $true when the selected Exchange media is SE CU1 or later (new prerequisites, product key, SMTP TLS 1.3).
        $setupVer = $null
        if (-not [System.Version]::TryParse([string]$State['ExSetupVersion'], [ref]$setupVer)) { return $false }
        return $setupVer -ge [System.Version]$EXSESETUPEXE_CU1
    }

    function Get-InstalledExSetupVersion {
        # Version of the locally installed Exchange (bin\ExSetup.exe, includes SU level), or $null.
        $installDir = (Get-ItemProperty -Path $EXCHANGEINSTALLKEY -Name MsiInstallPath -ErrorAction SilentlyContinue).MsiInstallPath
        if (-not $installDir) { return $null }
        $installedVer = $null
        if ([System.Version]::TryParse([string](Get-DetectedFileVersion (Join-Path $installDir 'bin\ExSetup.exe')), [ref]$installedVer)) { return $installedVer }
        return $null
    }

    function Test-ProductKeyFormat( [string]$Key) {
        # Five groups; Microsoft documents both 5-character keys and the 4-character evaluation key.
        return $Key -match '^([A-Z0-9]{5}(-[A-Z0-9]{5}){4}|[A-Z0-9]{4}(-[A-Z0-9]{4}){4})$'
    }

    function Get-UpgradeProductKey( [System.Version]$InstalledVersion) {
        # Upgrading to SE CU1+ requires a new SE product key once. Returns the key for setup.exe,
        # the evaluation key when none was supplied, or $null when setup needs no key.
        if (-not (Test-SetupIsSECU1)) { return $null }
        $key = Get-LicenseKey
        if ($key) { return $key }
        if ($InstalledVersion -and $InstalledVersion -ge [System.Version]$EXSESETUPEXE_CU1) { return $null }
        return $EXSE_EVALUATION_KEY
    }

    function Test-MicrosoftSignature( [string]$Path) {
        $sig = Get-AuthenticodeSignature -LiteralPath $Path -ErrorAction SilentlyContinue
        return [bool]($sig -and $sig.Status -eq 'Valid' -and $sig.SignerCertificate.Subject -match '(^|,\s*)CN=Microsoft Corporation(,|$)')
    }

    function Get-ObsoletePrerequisites {
        # UCMA 4.0 (incl. its speech components) and VC++ 2012/2013 x64 — not used by Exchange SE CU1+.
        foreach ($root in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall') {
            foreach ($pkg in @(Get-ItemProperty -Path "$root\*" -ErrorAction SilentlyContinue)) {
                if ($pkg.Publisher -ne 'Microsoft Corporation') { continue }
                $id = [string]$pkg.PSChildName
                if ($id -eq 'UCMA4') {
                    $exe = Join-Path $env:ProgramFiles 'Microsoft UCMA 4.0\Runtime\Uninstaller\Setup.exe'
                    [pscustomobject]@{ Order = 1; Name = $pkg.DisplayName; Exe = $exe; Arguments = @('/uninstall', '/quiet', '/norestart') }
                }
                elseif ($id -notmatch '^\{[0-9A-Fa-f-]{36}\}$') { continue }
                elseif ($pkg.DisplayName -match '^Microsoft Server Speech (Recognition Language\s*[-–]\s*TELE \(en-US\)|Text To Speech Voice \(en-US, Helen\)|Platform VXML Runtime \(x64\)|Platform Runtime \(x64\))$') {
                    # Platform Runtime last: the other speech packages depend on it
                    $order = if ($pkg.DisplayName -like '*Platform Runtime*') { 3 } else { 2 }
                    [pscustomobject]@{ Order = $order; Name = $pkg.DisplayName; Exe = "$env:SystemRoot\System32\msiexec.exe"; Arguments = @('/x', $id, '/quiet', '/norestart') }
                }
                elseif ($pkg.DisplayName -match '^Microsoft Visual C\+\+ (2012|2013) Redistributable \(x64\)') {
                    [pscustomobject]@{ Order = 4; Name = $pkg.DisplayName; Exe = "$env:ProgramData\Package Cache\$id\vcredist_x64.exe"; Arguments = @('/uninstall', '/quiet', '/norestart') }
                }
            }
        }
    }

    function Remove-ObsoletePrerequisites {
        # Opt-in. Gated on the INSTALLED build: older Exchange versions still need these packages.
        $installedVer = Get-InstalledExSetupVersion
        if (-not $installedVer -or $installedVer -lt [System.Version]$EXSESETUPEXE_CU1) {
            Write-MyVerbose 'Obsolete prerequisite cleanup requires an installed Exchange SE CU1+ — skipped'
            return
        }
        $done = @{}
        # Re-read after each removal: the UCMA uninstaller may remove its speech components itself
        while ($pkg = Get-ObsoletePrerequisites | Where-Object { -not $done[$_.Name] } | Sort-Object Order | Select-Object -First 1) {
            $done[$pkg.Name] = $true
            if (-not (Test-Path -LiteralPath $pkg.Exe) -or -not (Test-MicrosoftSignature $pkg.Exe)) {
                Write-MyWarning ('{0}: uninstaller missing or not Microsoft-signed — remove manually' -f $pkg.Name)
                continue
            }
            $rc = Invoke-Process (Split-Path $pkg.Exe -Parent) (Split-Path $pkg.Exe -Leaf) $pkg.Arguments
            if ($rc -in 0, 3010) { Write-MyStep -Label 'Obsolete prerequisite' -Value ('removed: {0}' -f $pkg.Name) -Status OK }
            else { Write-MyWarning ('{0}: removal failed (exit code {1})' -f $pkg.Name, $rc) }
        }
        if ($done.Count -eq 0) { Write-MyVerbose 'No obsolete prerequisites found' }
    }

    function Protect-LicenseKey( [string]$Key) {
        # DPAPI (user+machine bound), like the other secrets in the state file
        if (-not $Key) { return $null }
        return ConvertTo-SecureString -String $Key.Trim() -AsPlainText -Force | ConvertFrom-SecureString
    }

    function Get-LicenseKey {
        $stored = [string]$State['LicenseKey']
        if (-not $stored) { return $null }
        # State files written before v1.4.0 contain the key in plain text
        if ($stored -notmatch '^[0-9a-fA-F]{64,}$') { return $stored.Trim().ToUpperInvariant() }
        try { return ([System.Net.NetworkCredential]::new('', (ConvertTo-SecureString $stored -ErrorAction Stop)).Password).ToUpperInvariant() }
        catch {
            Write-MyWarning 'LicenseKey in the state file cannot be decrypted (different user or computer). Specify -LicenseKey again.'
            return $null
        }
    }

    function Install-EXpress_ {
        $ver = $State['MajorSetupVersion']
        Write-MyStep -Label 'Exchange Server' -Value ('installing ({0})' -f $ver) -Status Run
        $PresenceKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{CD981244-E9B8-405A-9026-6AEB9DCEF1F1}'

        $installedVer = $null
        if (Get-ItemProperty -Path $PresenceKey -Name InstallDate -ErrorAction SilentlyContinue) {
            # Skip only when the installed build is at/above the media build; older builds are upgraded in place.
            $installedVer = Get-InstalledExSetupVersion
            if ($State['Recover'] -or -not $installedVer -or $installedVer -ge [System.Version]$State['ExSetupVersion']) {
                Write-MyStep -Label 'Exchange Server' -Value 'already installed (setup skipped)' -Status OK
                return
            }
            Write-MyStep -Label 'Exchange Server' -Value ('upgrading {0} -> {1}' -f $installedVer, $State['ExSetupVersion']) -Status Info
            $State['Upgrade'] = $true
        }

        if ( $State['Recover']) {
            Write-MyStep -Label 'Setup mode' -Value 'recover' -Status Info
            $Params = '/mode:RecoverServer', $State['IAcceptSwitch'], '/DoNotStartTransport', '/InstallWindowsComponents'
            if ( $State['TargetPath']) {
                $Params += "/TargetDir:`"$($State['TargetPath'])`""
            }
        }
        else {
            if ( $State['Upgrade']) {
                Write-MyStep -Label 'Setup mode' -Value 'upgrade' -Status Info
                $Params = '/mode:Upgrade', $State['IAcceptSwitch']
                $upgradeKey = Get-UpgradeProductKey $installedVer
                if ($upgradeKey) { $Params += "/ProductKey:$upgradeKey" }
            }
            else {
                $roles = @()
                if ( $State['InstallEdge']) {
                    $roles = 'EdgeTransport'
                }
                else {
                    $roles = 'Mailbox'
                }
                $RolesParm = $roles -join ','
                if ([string]::IsNullOrEmpty( $RolesParm)) {
                    $RolesParm = 'Mailbox'
                }
                $Params = '/mode:install', "/roles:$RolesParm", $State['IAcceptSwitch'], '/DoNotStartTransport', '/InstallWindowsComponents'
                if ( $State['InstallMailbox']) {
                    if ( $State['InstallMDBName']) {
                        $Params += "/MdbName:$($State['InstallMDBName'])"
                    }
                    if ( $State['InstallMDBDBPath']) {
                        $Params += "/DBFilePath:`"$($State['InstallMDBDBPath'])\$($State['InstallMDBName']).edb`""
                    }
                    if ( $State['InstallMDBLogPath']) {
                        $Params += "/LogFolderPath:`"$($State['InstallMDBLogPath'])`""
                    }
                }
                if ( $State['TargetPath']) {
                    $Params += "/TargetDir:`"$($State['TargetPath'])`""
                }
                if ( $State['DoNotEnableEP']) {
                    $Params += "/DoNotEnableEP"
                }
                if ( $State['DoNotEnableEP_FEEWS']) {
                    $Params += "/DoNotEnableEP_FEEWS"
                }
            }
        }

        $res = Invoke-Process $State['SourcePath'] 'setup.exe' $Params
        if ( $res -ne 0 -or -not( Get-ItemProperty -Path $PresenceKey -Name InstallDate -ErrorAction SilentlyContinue)) {
            Write-MyError 'Exchange Setup exited with non-zero value or Install info missing from registry: Please consult the Exchange setup log, i.e. C:\ExchangeSetupLogs\ExchangeSetup.log'
            Invoke-SetupAssist
            exit $ERR_PROBLEMEXCHANGESETUP
        }
        if ($installedVer) {
            $upgradedVer = Get-InstalledExSetupVersion
            if (-not $upgradedVer -or $upgradedVer -lt [System.Version]$State['ExSetupVersion']) {
                Write-MyError ('Exchange upgrade could not be verified: installed build is {0}, expected {1}. Please consult C:\ExchangeSetupLogs\ExchangeSetup.log' -f $upgradedVer, $State['ExSetupVersion'])
                exit $ERR_PROBLEMEXCHANGESETUP
            }
        }
    }

    function Initialize-Exchange {
        # Returns $true if PrepareAD was executed, $false if already up-to-date (skip).
        if ($State['InstallEdge']) { return $false }

        $params = @()
        if ($State['MajorSetupVersion'] -ge $EX2019_MAJOR) {
            $MinFFL = $EX2019_MINFORESTLEVEL
            $MinDFL = $EX2019_MINDOMAINLEVEL
        }
        else {
            $MinFFL = $EX2016_MINFORESTLEVEL
            $MinDFL = $EX2016_MINDOMAINLEVEL
        }

        Write-MyVerbose 'Checking whether Active Directory preparation is required'
        if ($null -ne (Test-ExchangeOrganization $State['OrganizationName'])) {
            Write-MyStep -Label 'Exchange organization' -Value ("'$($State['OrganizationName'])' does not exist — PrepareAD required") -Status Info
            $params += '/PrepareAD', "/OrganizationName:`"$($State['OrganizationName'])`""
            $State['NewExchangeOrg'] = $true   # org created by this run — Enable-AccessNamespaceMailConfig may run
            Save-State $State
        }
        else {
            # Org already exists in this forest — flag it so Phase 5 can adjust defaults for
            # org-wide settings (MaxMessageSize, IANA timezone) that risk overwriting admin choices.
            $State['ExistingOrg'] = $true
            Save-State $State
            $forestlvl = Get-ExchangeForestLevel
            $domainlvl = Get-ExchangeDomainLevel
            Write-MyStep -Label 'Forest Schema / Domain' -Value ('{0} (min {1}) / {2} (min {3})' -f $forestlvl, $MinFFL, $domainlvl, $MinDFL)
            if (($forestlvl -lt $MinFFL) -or ($domainlvl -lt $MinDFL)) {
                Write-MyStep -Label 'AD schema/domain' -Value 'below minimum — PrepareAD required' -Status Info
                $params += '/PrepareAD'
            }
            else {
                Write-MyStep -Label 'Active Directory' -Value 'already prepared (skipping PrepareAD)' -Status OK
                return $false
            }
        }

        Write-MyStep -Label 'PrepareAD' -Value ('org: {0}' -f $State['OrganizationName']) -Status Run
        $params += $State['IAcceptSwitch']
        $exitCode = Invoke-Process $State['SourcePath'] 'setup.exe' $params
        if ($exitCode -ne 0) {
            Write-MyError "Exchange setup /PrepareAD failed with exit code $exitCode. Please consult the Exchange setup log, i.e. C:\ExchangeSetupLogs\ExchangeSetup.log"
            exit $ERR_PROBLEMADPREPARE
        }
        if (($null -eq (Test-ExchangeOrganization $State['OrganizationName'])) -or
            ((Get-ExchangeForestLevel) -lt $MinFFL) -or
            ((Get-ExchangeDomainLevel) -lt $MinDFL)) {
            Write-MyError 'Problem updating schema, domain or Exchange organization. Please consult the Exchange setup log, i.e. C:\ExchangeSetupLogs\ExchangeSetup.log'
            exit $ERR_PROBLEMADPREPARE
        }
        return $true
    }

