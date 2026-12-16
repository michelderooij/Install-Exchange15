# Install-Exchange15

## Overview

This script automates the unattended installation of Microsoft Exchange Server 2019 and Exchange Server SE on Windows Server 2019 through 2025.

It handles the full installation lifecycle: Windows features, prerequisites (.NET, VC++ runtimes, IIS components), Active Directory preparation, Exchange setup, and post-configuration hardening. With the `-AutoPilot` switch, the script manages automatic reboots and logon cycles, tracking progress in a JSON state file so it can resume exactly where it left off.

Point `-InstallPath` at a central UNC share to share prerequisites and downloads across multiple servers.

## Supported Versions

| Exchange Version | Minimum OS | Maximum OS |
|---|---|---|
| Exchange 2019 CU10–CU14 | Windows Server 2019 (Desktop or Core) | Windows Server 2022 (Desktop or Core) |
| Exchange 2019 CU15 | Windows Server 2019 (Desktop or Core) | Windows Server 2025 (Desktop or Core) |
| Exchange Server SE RTM and CU1 | Windows Server 2019 (Desktop or Core) | Windows Server 2025 (Desktop or Core) |

Exchange 2016 and earlier installation media and Windows Server 2016 are not supported. Exchange 2019 is out of support and should be upgraded to Exchange Server SE.

## Requirements

- Windows PowerShell 5.1
- Domain-joined system (Edge Server role is the exception)
- An account with local administrator rights
- When using `-AutoPilot`: the account must be able to configure auto-logon
- When creating a new Exchange organization (`-Organization`): Schema Admin and Enterprise Admin rights
- Static IP address (Azure-hosted VMs with the Azure Guest Agent are exempt)

## Key Parameters

| Parameter | Description |
|---|---|
| `-SourcePath` | Path to Exchange setup EXE folder or ISO file |
| `-Organization` | Exchange organization name to create. Omit to skip AD preparation. |
| `-InstallEdge` | Install the Edge Transport server role instead of Mailbox |
| `-AutoPilot` | Fully automated mode — handles reboots and resumes automatically |
| `-Credentials` | Credentials AutoPilot uses for automatic logon after each reboot |
| `-InstallPath` | Working folder for state file, logs, and downloaded prerequisites (default: `C:\Install`) |
| `-MDBName` | Name of the initial mailbox database |
| `-MDBDBPath` | Path for the mailbox database file |
| `-MDBLogPath` | Path for the mailbox database transaction logs |
| `-TargetPath` | Exchange binaries installation path (default: `C:\Program Files\Microsoft\Exchange Server\V15`) |
| `-SCP` | Autodiscover Service Connection Point URL to set after installation. Use `-` to clear. |
| `-IncludeFixes` | Install additional recommended hotfixes and security updates |
| `-ProductKey` | Product key for an upgrade to Exchange SE CU1 or later, in `XXXX-XXXX-XXXX-XXXX-XXXX` format |
| `-Cleanup` | Remove obsolete prerequisites after SE CU1 or later setup; check other application dependencies first |
| `-SkipRolesCheck` | Skip the Schema Admin and Enterprise Admin membership checks |
| `-DisableSSL3` | Disable SSL 3.0 |
| `-DisableRC4` | Disable the RC4 cipher suite |
| `-EnableECC` | Enable ECC certificate support before SE CU1; ECC is enabled by default in SE CU1 |
| `-NoCBC` | Do not enable AES256-CBC-encrypted content support |
| `-NoEASBlock` | Do not create the organization-wide SE CU1 block for EAS versions older than 16.1 |
| `-EnableTLS12` | Enable TLS 1.2 |
| `-EnableTLS13` | Enable TLS 1.3 on Windows Server 2022/2025 with Exchange 2019 CU15 or later |
| `-EnableAMSI` | Enable AMSI body scanning for ECP, EWS, OWA, and PowerShell virtual directories |
| `-DisableTLS10` | Disable TLS 1.0 |
| `-DisableTLS11` | Disable TLS 1.1 |
| `-DisableInsecureRenegotiation` | Disallow insecure TLS renegotiation (`AllowInsecureRenegoClients` and `AllowInsecureRenegoServers` set to 0) |
| `-DisableWeakCiphers` | Disable weak SCHANNEL ciphers: NULL, DES 56/56, RC4 40/128, RC4 56/128, RC4 64/128, RC4 128/128, Triple DES 168 |
| `-DisableWeakHashAlgorithms` | Disable weak SCHANNEL hash algorithms: MD5 and SHA-1 |
| `-DisableNonForwardSecretKeyExchange` | Disable non-forward-secret key exchange (PKCS/static RSA) |
| `-DisableCredentialGuard` | Disable Credential Guard (`LsaCfgFlags` and `EnableVirtualizationBasedSecurity` set to 0) |
| `-NoSetup` | Install prerequisites only; skip Exchange setup |
| `-Recover` | Run in RecoverServer mode |
| `-NoNet481` | Prevent installation of .NET 4.8.1; install .NET 4.8 if needed |
| `-DoNotEnableEP` | Skip enabling Extended Protection (Exchange 2019 CU14+) |
| `-DoNotEnableEP_FEEWS` | Skip enabling Extended Protection on the Front-End EWS virtual directory (Exchange 2019 CU14+) |
| `-Lock` | Lock the workstation screen during installation |
| `-DiagnosticData` | Set the initial diagnostic data collection mode |

## Usage Examples

The TLS switches leave their protocol unchanged when omitted. Explicitly specify `$false` to reverse a switch, for example `-EnableTLS13:$false` disables TLS 1.3 and `-DisableTLS10:$false` enables TLS 1.0. An unsupported TLS 1.3 request produces a warning and leaves TLS 1.3 unchanged.

**Basic AutoPilot install with a new Exchange organization (using splatting):**
```powershell
$Cred=Get-Credential

$DB= 'MDB{0}' -f ($env:COMPUTERNAME[-1])

$Params = @{
    Organization                   = 'Fabrikam'
    SourcePath                     = 'C:\Install\ExchangeServerSE-x64.iso'
    InstallPath                    = 'C:\Install'
    TargetPath                     = 'C:\Program Files\Microsoft\Exchange Server\V15'
    Credentials                    = $Cred
    AutoPilot                      = $true
    MDBName                        = $DB
    MDBDBPath                      = 'C:\ExchangeDatabases\{0}\DB' -f $DB
    MDBLogPath                     = 'C:\ExchangeDatabases\{0}\Log' -f $DB
    SCP                            = 'https://autodiscover.fabrikam.com/autodiscover/autodiscover.xml'
    IncludeFixes                   = $true
    DisableSSL3                    = $true
    DisableRC4                     = $true
    DisableTLS10                   = $true
    DisableTLS11                   = $true
    DisableInsecureRenegotiation   = $true
    DisableWeakCiphers             = $true
    DisableWeakHashAlgorithms      = $true
    EnableTLS12                    = $true
    EnableECC                      = $true
    EnableAMSI                     = $true
    DisableNonForwardSecretKeyExchange = $true
    DiagnosticData                 = $true
    DisableCredentialGuard         = $true
    Verbose                        = $true
}

& .\Install-Exchange15.ps1 @Params
```

**Install from ISO with an additional mailbox database:**
```powershell
.\Install-Exchange15.ps1 -MDBName MDB3 `
    -MDBDBPath C:\MailboxData\MDB3\DB\MDB3.edb -MDBLogPath C:\MailboxData\MDB3\Log `
    -AutoPilot -SourcePath D:\Install\ExchangeServer2019-x64-CU15.ISO -Verbose
```

**Resume AutoPilot using saved credentials (state file already present):**
```powershell
$Cred = Get-Credential
.\Install-Exchange15.ps1 -AutoPilot -Credentials $Cred
```

**RecoverServer mode:**
```powershell
.\Install-Exchange15.ps1 -Recover -AutoPilot -SourcePath \\server1\sources\ExchangeServerSE-RTM
```

**Prerequisites only (no setup):**
```powershell
.\Install-Exchange15.ps1 -NoSetup -AutoPilot -InstallPath \\server1\exfiles -SourcePath \\server1\sources\ExchangeServerSE-RTM
```

## Installation Phases

The script runs in six sequential phases. In AutoPilot mode, the system reboots after each phase before the next one begins.

| Phase | Name | What the script does |
|---|---|---|
| 1 | Windows prerequisites | Detects the OS and Exchange version; installs all required Windows roles and features (IIS, RSAT, clustering tools, WCF activation, etc.). Reboots when complete. |
| 2 | Runtime prerequisites | Installs .NET Framework prerequisites, Visual C++ v14 for SE CU1 or the older required runtimes for earlier versions, and IIS URL Rewrite for Mailbox servers. |
| 3 | Exchange prerequisites & AD preparation | Installs UCMA for pre-CU1 Mailbox servers; when you specify `-Organization`, runs Exchange `/PrepareAD`. For Edge servers: sets the primary DNS suffix. |
| 4 | Exchange setup | Runs `setup.exe` to install Exchange. When you specify `-SCP`, the script pre-configures or clears the Autodiscover Service Connection Point so the server does not receive client traffic until setup completes. Reboots when complete. |
| 5 | Post-installation configuration | Configures Windows Defender exclusions; sets the high-performance power plan; disables NIC power management; tunes the pagefile and TCP settings; applies the requested TLS configuration (TLS 1.2, TLS 1.3, disable SSL 3.0, disable RC4, disable TLS 1.0, disable TLS 1.1); applies optional SCHANNEL hardening (insecure renegotiation, weak ciphers, weak hash algorithms, non-forward-secret key exchange); disables Credential Guard when requested; enables ECC and/or AMSI when requested; installs additional recommended security updates when you specify `-IncludeFixes`. Reboots when complete. |
| 6 | Finalization | Re-enables Exchange transport services and the Autodiscover app pool; performs IIS health checks for OWA, ECP, EWS, Autodiscover, ActiveSync, OAB, MAPI, and RPC endpoints; re-enables UAC and IE Enhanced Security Configuration; removes auto-logon; locks the workstation when you specify `-Lock`. |

The script does not detect, enter or exit Exchange maintenance mode. Arrange maintenance and DAG failover outside the script. If an earlier script version already placed a server in maintenance, restore its component, database activation and cluster state manually.

### SE CU1 post-configuration

- On Windows Server 2022 and 2025, `-EnableTLS13` enables TLS 1.3. On SE CU1, it also enables Edge SMTP TLS 1.3 or frontend proxying for Mailbox send connectors that list this server as a source, but only when all configured source servers are on SE CU1 or later. Connectors with older or unknown source server versions are skipped with a warning. Send connector changes affect every source server on a shared connector. Review mail flow and test compatibility before deploying.
- On Edge, an existing nonempty `Tls13AdditionalProcesses` value other than `EdgeTransport` is preserved, and the script warns that manual configuration is required.
- Unless `-NoEASBlock` is specified, a Mailbox server creates an organization-wide override blocking EAS protocol versions older than 16.1. This requires appropriate Exchange RBAC permissions. Existing conflicting overrides are left unchanged with a warning. The script refreshes variant configuration and restarts W3SVC and WAS; other servers may require replication, refresh, and restart before the change applies.
- The legacy ECC registry value is removed only when set to `1`. Older Visual C++ runtimes on upgrades are reported but not removed unless `-Cleanup` is specified.
- `-Cleanup` removes UCMA 4.0, its Lync Server 2013 bootstrapper and default English speech components, and the Visual C++ 2012 and 2013 x64 redistributables. It does not remove x86 runtimes or additional speech languages. These components may be used by other software; verify there are no other dependencies before using this switch. Cleanup uses Windows Installer or the verified Microsoft-signed cached redistributable uninstaller and stops if a package cannot be removed safely.
- If cleanup cannot identify a package, inspect its uninstall registration and publisher before removing it manually; do not bypass the identity checks. Cleanup validates all selected packages before removing any of them. A `UCMA4` runtime installer registration is removed using its verified Microsoft-signed uninstaller, and the runtime and uninstaller registrations are checked afterward. A missing, nonstandard or unverifiable UCMA uninstaller requires manual removal.
- For an upgrade from a version before SE CU1 to SE CU1 or later, supply `-ProductKey` or the script uses the evaluation key and warns that a product key is needed within 180 days. A specified key is also passed on later SE upgrades. Omitting it on an already upgraded server preserves its existing licensing. Microsoft documents an exception for hybrid management servers; review [Microsoft's product key guidance](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/upgrade-to-exchange-server-se-cu1) before upgrading.
- The product key is encrypted in the state file for the current Windows account and is redacted from the script's parameter and process logs. Resume using the same account. Exchange Setup receives the key on its command line, which can be visible to local process inspectors and may be logged by Setup.

### Windows Defender exclusions

Phase 5 applies role-specific exclusions based on Microsoft's [Set-ExchAVExclusions script](https://github.com/microsoft/CSS-Exchange/blob/main/Setup/SetExchAVExclusions/Set-ExchAVExclusions.ps1). It uses the installed Exchange path and discovers configured database, transport, queue and log locations through Exchange Management Shell and the transport configuration. Executables are excluded as both files and processes. Existing exclusions are preserved; obsolete exclusions from earlier runs are not removed.

Defender being disabled produces a warning, but exclusions are still configured. Discovery or configuration failures stop the phase instead of silently leaving incomplete exclusions. On DAG members, the script warns that the witness directory needs exclusions on the witness server; it does not configure that server.

### Security updates

`-IncludeFixes` installs the configured security update for SE CU1, SE RTM or Exchange 2019 CU13-CU15. It uses an EXE already in `InstallPath` before attempting a download, extracts its signed MSP and installs it without an automatic restart, logging to the Exchange installation's `Logging\Update\msi` folder. The EXE must also be Microsoft-signed. For Exchange 2019 CU15 and CU14, place the authorized ESU EXE `Exchange2019-KB5128896-x64-en.exe` or `Exchange2019-KB5128897-x64-en.exe`, respectively, in `InstallPath`. If an ESU package is missing, the script warns and continues without installing it. Restart after installation; the update is verified after the next reboot. Exchange 2019 no longer receives security updates and should be considered permanently vulnerable.

## Required Permissions

| Scenario | Required permissions |
|---|---|
| All scenarios | Run the script in an **elevated PowerShell session** (Run as Administrator) |
| Domain-joined Mailbox installation | **Schema Admins** and **Enterprise Admins** group membership (the script checks at startup; use `-SkipRolesCheck` to bypass) |
| New Exchange organization (`-Organization`) | Schema Admins and Enterprise Admins (as above) |
| AutoPilot mode | The script verifies the supplied credentials before the first reboot; they must be valid domain credentials. The account must also have rights to configure the local auto-logon registry keys. |
| AD preparation only | Run the script under an account that is a member of Schema Admins and Enterprise Admins |
| Edge Server installation | Local administrator only — Edge servers are not domain-joined; the script skips the Schema/Enterprise Admin check automatically |
| Shared install path (`-InstallPath \\server\share`) | The account running the script needs read/write access to the UNC share |

## How AutoPilot Works

1. The script configures auto-logon for the supplied credentials and registers itself in RunOnce.
2. After each phase that requires a reboot, the system restarts and the script resumes automatically.
3. The script tracks progress in a JSON state file named `<ComputerName>_Install-Exchange15.ps1_state.json` in `InstallPath`.
4. The script writes a transcript log to `<ComputerName>_Install-Exchange15.ps1_<timestamp>.log` in `InstallPath`.
5. On completion, the script removes auto-logon and locks the workstation if you specified `-Lock`.

The verbose preference is saved in the state file and restored when installation resumes after a reboot. Specify `-Verbose` or `-Verbose:$false` when resuming to override the saved preference for the remaining installation.

AutoPilot temporarily stores logon credentials on the server. An unexpected power loss can leave them behind; check the server before returning it to service. If prompted after an interruption, resume using the account that ran the previous phase. Existing state files from older script versions cannot be resumed with this version; keep the original file and use the original script to complete that installation.

To monitor progress, tail the transcript log or watch the desktop wallpaper, which shows the current phase.

## License

This project is licensed under the MIT License — see [LICENSE.md](LICENSE.md) for details.

## Changelog

See [CHANGELOG.md](CHANGELOG.md) for the full version history.

## More Information

Original blog article: [Exchange v15 Unattended Setup](https://eightwone.com/2013/02/18/exchange-2013-unattended-installation-script/)
