#Requires -Version 5.1
<#
    .SYNOPSIS
    Installs or upgrades Exchange Server 2019 or Exchange Server SE.

    Michel de Rooij
    michel@eightwone.com

    THIS CODE IS MADE AVAILABLE AS IS, WITHOUT WARRANTY OF ANY KIND. THE ENTIRE
    RISK OF THE USE OR THE RESULTS FROM THE USE OF THIS CODE REMAINS WITH THE USER.

    Version 4.31.0, December 13, 2026

    Thanks to Maarten Piederiet, Thomas Stensitzki, Brian Reid, Martin Sieber, Sebastiaan Brozius, Bobby West,`
    Pavel Andreev, Rob Whaley, Simon Poirier, Brenle, Eric Vegter and everyone else who provided feedback
    or contributed in other ways.

    .DESCRIPTION
    Installs prerequisites and Exchange Server, with optional Active Directory preparation and
    post-installation configuration. AutoPilot resumes installation after reboots using the supplied
    credentials. Installation progress is saved in InstallPath, which can be a shared UNC location.

    .LINK
    http://eightwone.com

    .NOTES

    Requirements:
    - Supported Operating Systems
      - Windows Server 2019 (Desktop or Core)
      - Windows Server 2022 (Desktop or Core)
      - Windows Server 2025 (Desktop or Core)
    - Domain-joined system, except for Edge Server Role
    - "AutoPilot" mode requires account with elevated administrator privileges
    - When you let the script prepare AD, the account needs proper permissions

    .REVISIONS
    See CHANGELOG.md in the repository root for the full revision history.

    .PARAMETER Organization
    Specifies name of the Exchange organization to create. When omitted, the step
    to prepare Active Directory (PrepareAD) will be skipped.

    .PARAMETER InstallEdge
    Specifies you want to install the Edge server role (Exchange 2019/SE).

    .PARAMETER EdgeDNSSuffix
    Specifies the DNS suffix you want to use on your EDGE

    .PARAMETER MDBName (optional)
    Specifies name of the initially created database.

    .PARAMETER MDBDBPath (optional)
    Specifies database path of the initially created database. Requires MDBName.

    .PARAMETER MDBLogPath (optional)
    Specifies log path of the initially created database. Requires MDBName.

    .PARAMETER InstallPath (optional)
    Specifies (temporary) location of where to store prerequisites files, log
    files, etc. Default location is C:\Install.

    .PARAMETER NoSetup (optional)
    Specifies you don't want to setup Exchange (prepare/prerequisites only). Note that you
    still need to specify the location of Exchange setup, which is used to determine
    its version and which prerequisites should be installed.

    .PARAMETER SourcePath
    Specifies location of the Exchange installation files (setup.exe) or the location of
    the Exchange installation ISO. This ISO will be mounted during installation.

    .PARAMETER TargetPath
    Specifies the location where to install the Exchange binaries.

    .PARAMETER AutoPilot (switch)
    Specifies you want to automatically restart and logon using Account specified. When
    not specified, you will need to restart, logon and start the script again manually.
    You also need to use the InstallPath parameter when used before, so the script knows where
    to pick up the state file.

    .PARAMETER Credentials
    Specifies credentials to use for automatic logon. Use DOMAIN\User or user@domain. When
    not specified, you will be prompted to enter credentials.

    .PARAMETER IncludeFixes (optional)
    Depending on operating system and detected Exchange version to install, will download
    and install additional recommended Exchange hotfixes. Security update installers are
    extracted and installed without an automatic restart.

    .PARAMETER ProductKey (optional)
    Product key for an upgrade to Exchange SE CU1 or later, in the form XXXX-XXXX-XXXX-XXXX-XXXX.
    If omitted for the first upgrade to SE CU1 or later, setup uses the evaluation key.

    .PARAMETER Cleanup (optional)
    After Exchange SE CU1 or later setup, removes UCMA 4.0, its default speech and bootstrapper
    components, and Visual C++ 2012/2013 x64 redistributables. Check other application dependencies first.

    .PARAMETER SkipRolesCheck (optional)
    Instructs script not to check for Schema Admin and Enterprise Admin roles.

    .PARAMETER NONET481 (optional)
    Prevents installing .NET Framework 4.8.1 and uses 4.8 when deploying Exchange 2019 CU14+
    on supported Operating Systems.

    .PARAMETER DoNotEnableEP (optional)
    Do not enable Extended Protection on Exchange 2019 CU14+

    .PARAMETER DoNotEnableEP_FEEWS (optional)
    Do not enable Extended Protection on the Front-End EWS virtual directory on Exchange 2019 CU14+

    .PARAMETER DisableSSL3 (optional)
    Disables SSL3 after setup.

    .PARAMETER DisableRC4 (optional)
    Disables RC4 after setup.

    .PARAMETER EnableECC (optional)
    Configures Elliptic Curve Cryptography support after setup.

    .PARAMETER NoCBC (optional)
    Prevents configuring AES256-CBC-encrypted content support after setup.

    .PARAMETER NoEASBlock (optional)
    Prevents configuring the organization-wide block of EAS versions older than 16.1 on Exchange SE CU1.

    .PARAMETER EnableAMSI (optional)
    Configure AMSI body scanning for ECP, EWS, OWA and PowerShell (adjust as necessary in-code)

    .PARAMETER DisableTLS10 (optional)
    Disables TLS 1.0 after setup. Explicitly specify $false to enable it; omit to leave it unchanged.

    .PARAMETER DisableTLS11 (optional)
    Disables TLS 1.1 after setup. Explicitly specify $false to enable it; omit to leave it unchanged.

    .PARAMETER DisableInsecureRenegotiation (optional)
    Disables insecure TLS renegotiation (sets AllowInsecureRenegoClients and AllowInsecureRenegoServers to 0) after setup.

    .PARAMETER DisableWeakCiphers (optional)
    Disables weak SCHANNEL ciphers (NULL, DES 56/56, RC4 variants, Triple DES 168) after setup.

    .PARAMETER DisableWeakHashAlgorithms (optional)
    Disables weak SCHANNEL hash algorithms (MD5, SHA-1) after setup.

    .PARAMETER DisableNonForwardSecretKeyExchange (optional)
    Disables non-forward-secret key exchange (PKCS/static RSA) after setup.

    .PARAMETER DisableCredentialGuard (optional)
    Disables Credential Guard by setting LsaCfgFlags and EnableVirtualizationBasedSecurity to 0 after setup.

    .PARAMETER EnableTLS12 (optional)
    Enables TLS 1.2 after setup. Explicitly specify $false to disable it; omit to leave it unchanged.

    .PARAMETER EnableTLS13 (optional)
    Enables TLS 1.3 on Windows Server 2022/2025 with Exchange 2019 CU15 or later.
    Explicitly specify $false to disable it; omit to leave it unchanged.

    .PARAMETER Recover
    Runs Exchange setup in RecoverServer mode.

    .PARAMETER SCP (optional)
    Reconfigures Autodiscover Service Connection Point record for this server post-setup, i.e.
    https://autodiscover.contoso.com/autodiscover/autodiscover.xml. If you want to remove
    the record, set it to '-'.

    .PARAMETER Lock (optional)
    Locks system when running script.

    .PARAMETER DiagnosticData (optional)
    Switch determines initial Data Collection mode for deploying Exchange 2019 CU11 or later.

    .PARAMETER Phase
    Internal Use Only :)

    .EXAMPLE
    $Cred=Get-Credential
    .\Install-Exchange15.ps1 -Organization Fabrikam -MDBDBPath C:\MailboxData\MDB1\DB -MDBLogPath C:\MailboxData\MDB1\Log -MDBName MDB1 -InstallPath C:\Install -AutoPilot -Credentials $Cred -SourcePath '\\server\share\Exchange 2019\ExchangeServer2019-x64-cu14' -SCP https://autodiscover.fabrikam.com/autodiscover/autodiscover.xml -Verbose

    .EXAMPLE
    .\Install-Exchange15.ps1 -MDBName MDB3 -MDBDBPath C:\MailboxData\MDB3\DB\MDB3.edb -MDBLogPath C:\MailboxData\MDB3\Log -AutoPilot -SourcePath D:\Install\ExchangeServer2019-x64-CU14.ISO -Verbose

    .EXAMPLE
    $Cred=Get-Credential
    .\Install-Exchange15.ps1 -AutoPilot -Credentials $Cred

    .EXAMPLE
    .\Install-Exchange15.ps1 -Recover -AutoPilot -SourcePath \\server1\sources\ExchangeServerSE

    .EXAMPLE
    .\Install-Exchange15.ps1 -NoSetup -AutoPilot -InstallPath \\server1\exfiles -SourcePath \\server1\sources\ex2019cu14

#>
[cmdletbinding(DefaultParameterSetName = 'AutoPilot')]
param(
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [ValidatePattern(('(?# Organization Name can only consist of upper or lowercase A-Z, 0-9, spaces - not at beginning or end, hyphen or dash characters, up to 64 characters in length, and cannot be empty)^[a-zA-Z0-9\-\–\—][a-zA-Z0-9\-\–\—\ ]{1,62}[a-zA-Z0-9\-\–\—]$'))]
    [string]$Organization,
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [switch]$InstallEdge,
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [string]$EdgeDNSSuffix,
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [switch]$Recover,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [string]$MDBName,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [string]$MDBDBPath,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [string]$MDBLogPath,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'AutoPilot')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [string]$InstallPath = 'C:\Install',
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [ValidateScript({ if ((Test-Path -Path $_ -PathType Container) -or (Get-DiskImage -ImagePath $_)) { $true } else { throw ('Specified source path or image {0} not found or inaccessible' -f $_) } })]
    [string]$SourcePath,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [string]$TargetPath,
    [parameter( Mandatory = $true, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [switch]$NoSetup,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [switch]$AutoPilot,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [System.Management.Automation.PsCredential]$Credentials,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$IncludeFixes,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [string]$ProductKey,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$Cleanup,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$NoNet481,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DoNotEnableEP,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DoNotEnableEP_FEEWS,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableSSL3,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableRC4,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$EnableECC,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$NoCBC,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$NoEASBlock,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$EnableAMSI,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableTLS10,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableTLS11,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableInsecureRenegotiation,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableWeakCiphers,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableWeakHashAlgorithms,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableNonForwardSecretKeyExchange,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DisableCredentialGuard,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$EnableTLS12,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$EnableTLS13,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [ValidateScript({ ($_ -eq '') -or ($_ -eq '-') -or (([System.URI]$_).AbsoluteUri -ne $null) })]
    [String]$SCP = '',
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$DiagnosticData,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$Lock,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [Switch]$SkipRolesCheck,
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'M')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'E')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'NoSetup')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'AutoPilot')]
    [parameter( Mandatory = $false, ValueFromPipelineByPropertyName = $false, ParameterSetName = 'Recover')]
    [ValidateRange(0, 6)]
    [int]$Phase
)

process {

    $ScriptVersion = '4.31.0'

    $ERR_OK = 0
    $ERR_PROBLEMADPREPARE = 1001
    $ERR_UNEXPECTEDOS = 1002
    $ERR_UNEXPTECTEDPHASE = 1003
    $ERR_PROBLEMADDINGFEATURE = 1004
    $ERR_NOTDOMAINJOINED = 1005
    $ERR_NOFIXEDIPADDRESS = 1006
    $ERR_CANTCREATETEMPFOLDER = 1007
    $ERR_UNKNOWNROLESSPECIFIED = 1008
    $ERR_NOACCOUNTSPECIFIED = 1009
    $ERR_RUNNINGNONADMINMODE = 1010
    $ERR_AUTOPILOTNOSTATEFILE = 1011
    $ERR_ADMIXEDMODE = 1012
    $ERR_ADFORESTLEVEL = 1013
    $ERR_INVALIDCREDENTIALS = 1014
    $ERR_MDBDBLOGPATH = 1016
    $ERR_MISSINGORGANIZATIONNAME = 1017
    $ERR_ORGANIZATIONNAMEMISMATCH = 1018
    $ERR_RUNNINGNONENTERPRISEADMIN = 1019
    $ERR_RUNNINGNONSCHEMAADMIN = 1020
    $ERR_COULDNOTDETERMINEADSITE = 1021
    $ERR_UNSUPPORTEDPSVERSION = 1022
    $ERR_PROBLEMPACKAGEDL = 1120
    $ERR_PROBLEMPACKAGESETUP = 1121
    $ERR_PROBLEMPACKAGEEXTRACT = 1122
    $ERR_BADFORESTLEVEL = 1151
    $ERR_BADDOMAINLEVEL = 1152
    $ERR_MISSINGEXCHANGESETUP = 1201
    $ERR_PROBLEMEXCHANGESETUP = 1202
    $ERR_PROBLEMEXCHANGESERVEREXISTS = 1203
    $ERR_EX19EX2013COEXIST = 1204
    $ERR_UNSUPPORTEDEX = 1205

    $COUNTDOWN_TIMER = 10
    $STATE_VERSION = 1
    $DOMAIN_MIXEDMODE = 0
    # Minimum FFL/DFL levels
    $EX2019_MINFORESTLEVEL = 17003
    $EX2019_CU10MINDOMAINLEVEL = 13241
    $EX2019_CU11MINDOMAINLEVEL = 13242
    $EX2019_CU12MINDOMAINLEVEL = 13243

    # Exchange Versions
    $EX2019_MAJOR = '15.2'

    # Exchange Install registry key
    $EXCHANGEINSTALLKEY = "HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\Setup"

    # Supported Exchange versions (setup.exe)
    $EX2019SETUPEXE_CU10 = '15.02.0922.007'
    $EX2019SETUPEXE_CU11 = '15.02.0986.005'
    $EX2019SETUPEXE_CU12 = '15.02.1118.007'
    $EX2019SETUPEXE_CU13 = '15.02.1258.012'
    $EX2019SETUPEXE_CU14 = '15.02.1544.004'
    $EX2019SETUPEXE_CU15 = '15.02.1748.008'
    $EXSESETUPEXE_RTM = '15.02.2562.017'
    $EXSESETUPEXE_CU1 = '15.02.2956.004'

    # Supported Operating Systems
    $WS2019_PREFULL = '10.0.17709'
    $WS2022_PREFULL = '10.0.20348'
    $WS2025_PREFULL = '10.0.26100'

    # .NET Framework Versions
    $NETVERSION_48 = 528040
    $NETVERSION_481 = 533320

    # FFL
    $FFL_2003 = 2
    $FFL_2008 = 3
    $FFL_2008R2 = 4
    $FFL_2012 = 5
    $FFL_2012R2 = 6
    $FFL_2016 = 7
    $FFL_2025 = 10

    function Save-State( $State) {
        Write-MyVerbose "Saving state information to $StateFile"
        $ResolvedStateFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($StateFile)
        $Serializable = @{}
        $State.GetEnumerator() | ForEach-Object {
            if ($_.Value -is [System.Management.Automation.SwitchParameter]) {
                $Serializable[$_.Name] = $_.Value.IsPresent
            }
            elseif ($_.Value -is [System.Security.SecureString]) {
                $Serializable[$_.Name] = $_.Value | ConvertFrom-SecureString
            }
            else {
                $Serializable[$_.Name] = $_.Value
            }
        }
        $TemporaryFile = Join-Path (Split-Path $ResolvedStateFile -Parent) ('.{0}.{1}.tmp' -f (Split-Path $ResolvedStateFile -Leaf), [guid]::NewGuid())
        try {
            $Serializable | ConvertTo-Json -Depth 10 -ErrorAction Stop | Set-Content -LiteralPath $TemporaryFile -Encoding UTF8 -ErrorAction Stop
            if (Test-Path -LiteralPath $ResolvedStateFile -ErrorAction Stop) {
                [System.IO.File]::Replace($TemporaryFile, $ResolvedStateFile, [System.Management.Automation.Language.NullString]::Value)
            }
            else {
                [System.IO.File]::Move($TemporaryFile, $ResolvedStateFile)
            }
        }
        finally {
            if (Test-Path -LiteralPath $TemporaryFile) {
                Remove-Item -LiteralPath $TemporaryFile -Force -ErrorAction Stop
            }
        }
    }

    function Restore-State() {
        $State = @{}
        if (Test-Path -LiteralPath $StateFile -ErrorAction Stop) {
            $json = Get-Content -LiteralPath $StateFile -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            if ($json -isnot [PSCustomObject] -or
                ($json.StateVersion -isnot [int] -and $json.StateVersion -isnot [long]) -or
                $json.StateVersion -ne $STATE_VERSION) {
                throw "Unsupported or invalid installation state in $StateFile. The file was not changed; use the original script to resume that installation."
            }
            foreach ($Name in @('InstallPath', 'SourcePath', 'ExSetupVersion', 'TranscriptFile')) {
                if ($json.$Name -isnot [string] -or [string]::IsNullOrWhiteSpace($json.$Name)) {
                    throw "Invalid installation state in ${StateFile}: $Name is missing or invalid. The file was not changed."
                }
            }
            foreach ($Name in @('InstallPhase', 'LastSuccessfulPhase')) {
                if (($json.$Name -isnot [int] -and $json.$Name -isnot [long]) -or $json.$Name -lt 0 -or $json.$Name -gt 6) {
                    throw "Invalid installation state in ${StateFile}: $Name is missing or invalid. The file was not changed."
                }
            }
            foreach ($Name in @('EnableTLS12', 'EnableTLS13', 'DisableTLS10', 'DisableTLS11')) {
                if ($null -ne $json.$Name -and $json.$Name -isnot [bool]) {
                    throw "Invalid installation state in ${StateFile}: $Name must be true, false, or omitted. The file was not changed."
                }
            }
            if ($null -ne $json.UseTrialProductKey -and $json.UseTrialProductKey -isnot [bool]) {
                throw "Invalid product key state in $StateFile. The file was not changed."
            }
            foreach ($Property in $json.PSObject.Properties) {
                $value = $Property.Value
                if ($Property.Name -eq 'ProductKey' -and $null -ne $value -and
                    ($value -isnot [string] -or $value.Length -eq 0)) {
                    throw "Invalid product key state in $StateFile. The file was not changed."
                }
                if (($Property.Name -like '*Password' -or $Property.Name -eq 'ProductKey') -and $value -is [string] -and $value.Length -gt 0) {
                    $value = ConvertTo-SecureString $value -ErrorAction Stop
                }
                $State[$Property.Name] = $value
            }
            Write-Verbose "State information loaded from $StateFile"
        }
        else {
            Write-Verbose "No state file found at $StateFile"
        }
        return $State
    }

    function Get-SetupTextVersion( $FileVersion) {
        $Versions = @{
            $EX2019SETUPEXE_CU10 = 'Exchange Server 2019 CU10'
            $EX2019SETUPEXE_CU11 = 'Exchange Server 2019 CU11'
            $EX2019SETUPEXE_CU12 = 'Exchange Server 2019 CU12'
            $EX2019SETUPEXE_CU13 = 'Exchange Server 2019 CU13'
            $EX2019SETUPEXE_CU14 = 'Exchange Server 2019 CU14'
            $EX2019SETUPEXE_CU15 = 'Exchange Server 2019 CU15'
            $EXSESETUPEXE_RTM    = 'Exchange Server SE RTM'
            $EXSESETUPEXE_CU1    = 'Exchange Server SE CU1'
        }
        $res = "Unsupported version (build $FileVersion)"
        $Versions.GetEnumerator() | Sort-Object -Property { [System.Version]$_.Name } | ForEach-Object {
            if ( [System.Version]$FileVersion -ge [System.Version]$_.Name) {
                $res = '{0} (build {1})' -f $_.Value, $FileVersion
            }
        }
        return $res
    }

    function Get-DetectedFileVersion( $File) {
        $res = 0
        if ( Test-Path $File) {
            $res = (Get-Command $File).FileVersionInfo.ProductVersion
        }
        else {
            $res = 0
        }
        return $res
    }

    function Get-InstalledExchangeVersion {
        $SetupPath = (Get-ItemProperty -Path $EXCHANGEINSTALLKEY -Name MsiInstallPath -ErrorAction Stop).MsiInstallPath
        $Version = Get-DetectedFileVersion (Join-Path $SetupPath 'bin\ExSetup.exe')
        $ParsedVersion = $null
        if (-not [version]::TryParse([string]$Version, [ref]$ParsedVersion)) {
            throw 'Cannot determine the installed Exchange version.'
        }
        return $ParsedVersion
    }

    function Get-RequiredExchangeDomainLevel ([version]$Version) {
        if ($Version -ge [version]$EX2019SETUPEXE_CU12) {
            return $EX2019_CU12MINDOMAINLEVEL
        }
        if ($Version -ge [version]$EX2019SETUPEXE_CU11) {
            return $EX2019_CU11MINDOMAINLEVEL
        }
        return $EX2019_CU10MINDOMAINLEVEL
    }

    function Write-MyOutput( $Text) {
        Write-Output $Text
        $Location = Split-Path $State['TranscriptFile'] -Parent
        if ( Test-Path $Location) {
            Write-Output "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.ffff')] $Text" | Out-File $State['TranscriptFile'] -Append -ErrorAction SilentlyContinue
        }
    }

    function Write-MyWarning( $Text) {
        Write-Warning $Text
        $Location = Split-Path $State['TranscriptFile'] -Parent
        if ( Test-Path $Location) {
            Write-Output "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.ffff')] [WARNING] $Text" | Out-File $State['TranscriptFile'] -Append -ErrorAction SilentlyContinue
        }
    }

    function Write-MyError( $Text) {
        Write-Error $Text
        $Location = Split-Path $State['TranscriptFile'] -Parent
        if ( Test-Path $Location) {
            Write-Output "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.ffff')] [ERROR] $Text" | Out-File $State['TranscriptFile'] -Append -ErrorAction SilentlyContinue
        }
    }

    function Write-MyVerbose( $Text) {
        Write-Verbose $Text
        $Location = Split-Path $State['TranscriptFile'] -Parent
        if ( Test-Path $Location) {
            Write-Output "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.ffff')] [VERBOSE] $Text" | Out-File $State['TranscriptFile'] -Append -ErrorAction SilentlyContinue
        }
    }

    function Write-MyDebug( $Text) {
        Write-Debug $Text
        $Location = Split-Path $State['TranscriptFile'] -Parent
        if ( Test-Path $Location) {
            Write-Output "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.ffff')] [DEBUG] $Text" | Out-File $State['TranscriptFile'] -Append -ErrorAction SilentlyContinue
        }
    }

    function Get-PSExecutionPolicy {
        $PSPolicyKey = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\PowerShell' -Name ExecutionPolicy -ErrorAction SilentlyContinue
        if ( $PSPolicyKey) {
            Write-MyWarning "PowerShell Execution Policy is set to $($PSPolicyKey.ExecutionPolicy) through GPO"
        }
        else {
            Write-MyVerbose 'PowerShell Execution Policy not configured through GPO'
        }
        return $PSPolicyKey
    }

    function Get-MyPackage () {
        param ( [String]$Package, [String]$URL, [String]$FileName, [String]$InstallPath)
        $res = $true
        if ( !( Test-Path $(Join-Path $InstallPath $Filename))) {
            if ( $URL) {
                Write-MyOutput "Package $Package not found, downloading to $FileName" | Out-Host
                try {
                    Write-MyVerbose "Source: $URL"
                    Start-BitsTransfer -Source $URL -Destination $(Join-Path $InstallPath $Filename) -ErrorAction Stop
                }
                catch {
                    Write-MyError 'Problem downloading package from URL'
                    $res = $false
                }
            }
            else {
                Write-MyWarning "$FileName not present, skipping"
                $res = $false
            }
        }
        else {
            Write-MyVerbose "Located $Package ($InstallPath\$FileName)"
        }
        return $res
    }

    function Test-Admin {
        $currentPrincipal = New-Object System.Security.Principal.WindowsPrincipal( [Security.Principal.WindowsIdentity]::GetCurrent() )
        return $currentPrincipal.IsInRole( [Security.Principal.WindowsBuiltInRole]::Administrator )
    }

    function Test-SchemaAdmin {
        $FRNC = Get-ForestRootNC
        $ADRootSID = ([ADSI]"LDAP://$FRNC").ObjectSID[0]
        $SID = (New-Object System.Security.Principal.SecurityIdentifier ($ADRootSID, 0)).Value.toString()
        return [Security.Principal.WindowsIdentity]::GetCurrent().Groups | Where-Object { $_.Value -eq "$SID-518" }
    }

    function Test-EnterpriseAdmin {
        $FRNC = Get-ForestRootNC
        $ADRootSID = ([ADSI]"LDAP://$FRNC").ObjectSID[0]
        $SID = (New-Object System.Security.Principal.SecurityIdentifier ($ADRootSID, 0)).Value.toString()
        return [Security.Principal.WindowsIdentity]::GetCurrent().Groups | Where-Object { $_.Value -eq "$SID-519" }
    }

    function Test-ServerCore {
        (Get-ItemProperty -Path 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion' -Name 'InstallationType' -ErrorAction SilentlyContinue).InstallationType -eq 'Server Core'
    }

    function Test-RebootPending {
        $Pending = $False
        if ( Get-ItemProperty -Path 'HKLM:\System\CurrentControlSet\Control\Session Manager' -Name 'PendingFileRenameOperations' -ErrorAction SilentlyContinue) {
            $Pending = $True
        }
        if ( Test-Path 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending' -ErrorAction SilentlyContinue) {
            $Pending = $True
        }
        return $Pending
    }

    function Enable-RunOnce {
        Write-MyOutput 'Set script to run once after reboot'
        $QuotedInstallPath = '"' + ($InstallPath -replace '(\\+)$', '$1$1') + '"'
        $RunOnce = '"{0}" -NoProfile -ExecutionPolicy Unrestricted -File "{1}" -InstallPath {2}' -f (Join-Path $PSHome 'powershell.exe'), $ScriptFullName, $QuotedInstallPath
        Write-MyVerbose "RunOnce: $RunOnce"
        New-ItemProperty -Path 'HKLM:\Software\Microsoft\Windows\CurrentVersion\RunOnce' -Name "$ScriptName" -Value "$RunOnce" -Force -ErrorAction Stop | Out-Null
    }

    function Disable-UAC {
        Write-MyVerbose 'Disabling User Account Control'
        New-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name EnableLUA -Value 0 -ErrorAction SilentlyContinue | Out-Null
    }

    function Enable-UAC {
        Write-MyVerbose 'Enabling User Account Control'
        New-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name EnableLUA -Value 1 -ErrorAction SilentlyContinue | Out-Null
    }

    function Disable-IEESC {
        Write-MyOutput 'Disabling IE Enhanced Security Configuration'
        $AdminKey = 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A7-37EF-4b3f-8CFC-4F3A74704073}'
        $UserKey = 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A8-37EF-4b3f-8CFC-4F3A74704073}'
        New-Item -Path (Split-Path $AdminKey -Parent) -Name (Split-Path $AdminKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
        Set-ItemProperty -Path $AdminKey -Name 'IsInstalled' -Value 0 -Force | Out-Null
        New-Item -Path (Split-Path $UserKey -Parent) -Name (Split-Path $UserKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
        Set-ItemProperty -Path $UserKey -Name 'IsInstalled' -Value 0 -Force | Out-Null
        if ( Get-Process -Name explorer.exe -ErrorAction SilentlyContinue) {
            Stop-Process -Name Explorer
        }
    }

    function Enable-IEESC {
        Write-MyVerbose 'Enabling IE Enhanced Security Configuration'
        $AdminKey = 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A7-37EF-4b3f-8CFC-4F3A74704073}'
        $UserKey = 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A8-37EF-4b3f-8CFC-4F3A74704073}'
        New-Item -Path (Split-Path $AdminKey -Parent) -Name (Split-Path $AdminKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
        Set-ItemProperty -Path $AdminKey -Name 'IsInstalled' -Value 1 -Force | Out-Null
        New-Item -Path (Split-Path $UserKey -Parent) -Name (Split-Path $UserKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
        Set-ItemProperty -Path $UserKey -Name 'IsInstalled' -Value 1 -Force | Out-Null
        if ( Get-Process -Name explorer.exe -ErrorAction SilentlyContinue) {
            Stop-Process -Name Explorer
        }
    }

    function Get-FullDomainAccount {
        $PlainTextAccount = $State['AdminAccount']
        if ( $PlainTextAccount.indexOf('\') -gt 0) {
            $Parts = $PlainTextAccount.split('\')
            $Domain = $Parts[0]
            $UserName = $Parts[1]
            return "$Domain\$UserName"
        }
        else {
            if ( $PlainTextAccount.indexOf('@') -gt 0) {
                return $PlainTextAccount
            }
            else {
                $Domain = $env:USERDOMAIN
                $UserName = $PlainTextAccount
                return "$Domain\$UserName"
            }
        }
    }

    function Test-LocalCredential {
        [CmdletBinding()]
        param
        (
            [string]$UserName,
            [string]$ComputerName = $env:COMPUTERNAME,
            [SecureString]$Password
        )
        if (!($UserName) -or ($Password.Length -eq 0)) {
            Write-Warning 'Test-LocalCredential: Please specify both user name and password'
        }
        else {
            Add-Type -AssemblyName System.DirectoryServices.AccountManagement
            $DS = New-Object System.DirectoryServices.AccountManagement.PrincipalContext('machine', $ComputerName)
            $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Password)
            try {
                $DS.ValidateCredentials($UserName, [Runtime.InteropServices.Marshal]::PtrToStringAuto($ptr))
            }
            finally {
                [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
            }
        }
    }

    function Test-Credentials {
        $SecurePassword = $State['AdminPassword']
        $FullPlainTextAccount = Get-FullDomainAccount
        try {
            if ( $State['InstallEdge']) {
                $Username = $FullPlainTextAccount.split("\")[-1]
                return $( Test-LocalCredential -UserName $Username -Password $SecurePassword)
            }
            else {
                $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecurePassword)
                try {
                    $dc = New-Object DirectoryServices.DirectoryEntry( $Null, $FullPlainTextAccount, [Runtime.InteropServices.Marshal]::PtrToStringAuto($ptr))
                }
                finally {
                    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
                }
                if ($dc.Name) {
                    return $true
                }
                else {
                    return $false
                }
            }

        }
        catch {
            return $false
        }
        return $false
    }

    function Enable-AutoLogon {
        Write-MyVerbose 'Enabling Automatic Logon'
        $Pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($State['AdminPassword'])
        try {
            $PlainTextPassword = [Runtime.InteropServices.Marshal]::PtrToStringAuto($Pointer)
            $WinlogonKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
            Set-ItemProperty -Path $WinlogonKey -Name DefaultUserName -Value $State['AdminAccount'] -Force -ErrorAction Stop | Out-Null
            Set-ItemProperty -Path $WinlogonKey -Name DefaultPassword -Value $PlainTextPassword -Force -ErrorAction Stop | Out-Null
            Set-ItemProperty -Path $WinlogonKey -Name AutoAdminLogon -Value 1 -Force -ErrorAction Stop | Out-Null
        }
        finally {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($Pointer)
            $PlainTextPassword = $null
        }
    }

    function Disable-AutoLogon {
        Write-MyVerbose 'Disabling Automatic Logon'
        $WinlogonKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
        $Names = (Get-Item -Path $WinlogonKey -ErrorAction Stop).GetValueNames()
        $Failures = New-Object 'System.Collections.Generic.List[string]'
        foreach ($Name in @('AutoAdminLogon', 'DefaultPassword', 'DefaultUserName')) {
            if ($Names -contains $Name) {
                try {
                    Remove-ItemProperty -Path $WinlogonKey -Name $Name -ErrorAction Stop
                }
                catch {
                    $Failures.Add(('Failed to remove {0}: {1}' -f $Name, $_.Exception.Message))
                }
            }
        }
        if ($Failures.Count) {
            throw ($Failures -join '; ')
        }
    }

    function Get-OpenFileSecurityWarningState {
        $Settings = @(
            @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Associations'; Name = 'LowRiskFileTypes' },
            @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Attachments'; Name = 'SaveZoneInformation' },
            @{ Path = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Associations'; Name = 'LowRiskFileTypes' },
            @{ Path = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Attachments'; Name = 'SaveZoneInformation' }
        )
        foreach ($Setting in $Settings) {
            $Item = $null
            if (Test-Path -LiteralPath $Setting.Path -ErrorAction Stop) {
                $Item = Get-Item -LiteralPath $Setting.Path -ErrorAction Stop
            }
            $Exists = $null -ne $Item -and $Item.GetValueNames() -contains $Setting.Name
            [PSCustomObject]@{
                Path   = $Setting.Path
                Name   = $Setting.Name
                Exists = $Exists
                Kind   = if ($Exists) { [string]$Item.GetValueKind($Setting.Name) } else { $null }
                Value  = if ($Exists) { $Item.GetValue($Setting.Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) } else { $null }
            }
        }
    }

    function Test-OpenFileSecurityWarningState {
        $Allowed = @{
            'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Associations|LowRiskFileTypes'   = $true
            'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Attachments|SaveZoneInformation' = $true
            'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Associations|LowRiskFileTypes'   = $true
            'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Attachments|SaveZoneInformation' = $true
        }
        foreach ($Setting in @($State['FileSecurityPolicy'])) {
            $Key = '{0}|{1}' -f $Setting.Path, $Setting.Name
            if (-not $Allowed.ContainsKey($Key) -or $Setting.Exists -isnot [bool] -or
                ($Setting.Exists -and $Setting.Kind -notin @('String', 'ExpandString', 'Binary', 'DWord', 'MultiString', 'QWord', 'None'))) {
                return $false
            }
            $Allowed.Remove($Key)
        }
        return $Allowed.Count -eq 0
    }

    function Disable-OpenFileSecurityWarning {
        Write-MyVerbose 'Disabling File Security Warning dialog'
        if (-not (Test-OpenFileSecurityWarningState)) {
            throw 'Invalid file security policy snapshot in installation state.'
        }
        foreach ($Setting in $State['FileSecurityPolicy']) {
            if ($Setting.Path -like 'HKCU:*') {
                if (-not (Test-Path -LiteralPath $Setting.Path -ErrorAction Stop)) {
                    New-Item -Path $Setting.Path -Force -ErrorAction Stop | Out-Null
                }
                if ($Setting.Name -eq 'LowRiskFileTypes') {
                    New-ItemProperty -Path $Setting.Path -Name $Setting.Name -Value '.exe;.msp;.msu;.msi' -PropertyType String -Force -ErrorAction Stop | Out-Null
                }
                else {
                    New-ItemProperty -Path $Setting.Path -Name $Setting.Name -Value 1 -PropertyType DWord -Force -ErrorAction Stop | Out-Null
                }
            }
            elseif ($Setting.Exists) {
                Remove-ItemProperty -Path $Setting.Path -Name $Setting.Name -ErrorAction Stop
            }
        }
    }

    function Enable-OpenFileSecurityWarning {
        Write-MyVerbose 'Restoring File Security Warning settings'
        if (-not (Test-OpenFileSecurityWarningState)) {
            throw 'Invalid file security policy snapshot in installation state.'
        }
        foreach ($Setting in $State['FileSecurityPolicy']) {
            if ($Setting.Exists) {
                if (-not (Test-Path -LiteralPath $Setting.Path -ErrorAction Stop)) {
                    New-Item -Path $Setting.Path -Force -ErrorAction Stop | Out-Null
                }
                $Item = Get-Item -Path $Setting.Path -ErrorAction Stop
                $Value = switch ($Setting.Kind) {
                    'Binary' { , [byte[]]$Setting.Value }
                    'None' { , [byte[]]$Setting.Value }
                    'MultiString' { , [string[]]$Setting.Value }
                    'DWord' { [int]$Setting.Value }
                    'QWord' { [long]$Setting.Value }
                    default { $Setting.Value }
                }
                $Item.SetValue($Setting.Name, $Value, [Microsoft.Win32.RegistryValueKind]$Setting.Kind)
            }
            elseif (Test-Path -LiteralPath $Setting.Path -ErrorAction Stop) {
                $Item = Get-Item -LiteralPath $Setting.Path -ErrorAction Stop
                if ($Item.GetValueNames() -contains $Setting.Name) {
                    Remove-ItemProperty -Path $Setting.Path -Name $Setting.Name -ErrorAction Stop
                }
            }
        }
    }

    function Invoke-Extract ( $FilePath, $FileName) {
        Write-MyVerbose "Extracting $FilePath\$FileName to $FilePath"
        if ( Test-Path $(Join-Path $FilePath $Filename)) {
            $TempNam = "$(Join-Path $FilePath $Filename).zip"
            Copy-Item $(Join-Path $FilePath $Filename) "$TempNam" -Force
            $shellApplication = New-Object -com shell.application
            $zipPackage = $shellApplication.NameSpace( $TempNam)
            $destFolder = $shellApplication.NameSpace( $FilePath)
            $destFolder.CopyHere( $zipPackage.Items(), 0x10)
            Remove-Item $TempNam
        }
        else {
            Write-MyWarning "$FilePath\$FileName not found"
        }
    }

    function Invoke-Process ( $FilePath, $FileName, $ArgumentList) {
        $rval = 0
        $FullName = Join-Path $FilePath $FileName
        if ( Test-Path $FullName) {
            switch ( ([io.fileinfo]$Filename).extension.ToUpper()) {
                '.MSU' {
                    $ArgumentList += @( '"' + $FullName + '"')
                    $ArgumentList += @( '/f')
                    $Cmd = "$env:SystemRoot\System32\WUSA.EXE"
                }
                '.MSI' {
                    $ArgumentList += @( '/i')
                    $ArgumentList += @( '"' + $FullName + '"')
                    $Cmd = "MSIEXEC.EXE"
                }
                '.MSP' {
                    $ArgumentList += @( '/update')
                    $ArgumentList += @( '"' + $FullName + '"')
                    $Cmd = 'MSIEXEC.EXE'
                }
                default {
                    $Cmd = $FullName
                }
            }
            $DisplayArguments = @($ArgumentList | ForEach-Object {
                    if ($_ -match '^/ProductKey:') { '/ProductKey:<redacted>' } else { $_ }
                })
            Write-MyVerbose "Executing $Cmd $($DisplayArguments -Join ' ')"
            $rval = ( Start-Process -FilePath $Cmd -ArgumentList $ArgumentList -NoNewWindow -PassThru -Wait).Exitcode
            Write-MyVerbose "Process exited with code $rval"
        }
        else {
            Write-MyWarning "$FullName not found"
            $rval = -1
        }
        return $rval
    }
    function Get-ForestRootNC {
        return ([ADSI]'LDAP://RootDSE').rootDomainNamingContext.toString()
    }
    function Get-RootNC {
        try {
            return ([ADSI]'').distinguishedName.toString()
        }
        catch {
            return $null
        }
    }

    function Get-ForestConfigurationNC {
        return ([ADSI]'LDAP://RootDSE').configurationNamingContext.toString()
    }

    function Get-ForestFunctionalLevel {
        $CNC = Get-ForestConfigurationNC
        try {
            $rval = ( ([ADSI]"LDAP://cn=partitions,$CNC").get('msDS-Behavior-Version') )
        }
        catch {
            Write-MyError "Can't read Forest schema version, operator possibly not member of Schema Admin group"
        }
        return $rval
    }

    function Test-DomainNativeMode {
        $NC = Get-RootNC
        return( ([ADSI]"LDAP://$NC").ntMixedDomain )
    }

    function Get-ExchangeOrganization {
        $CNC = Get-ForestConfigurationNC
        try {
            $ExOrgContainer = [ADSI]"LDAP://CN=Microsoft Exchange,CN=Services,$CNC"
            $rval = ($ExOrgContainer.PSBase.Children | Where-Object { $_.objectClass -eq 'msExchOrganizationContainer' }).Name
        }
        catch {
            Write-MyVerbose "Can't find Exchange Organization object"
            $rval = $null
        }
        return $rval
    }

    function Get-ExchangeForestLevel {
        $CNC = Get-ForestConfigurationNC
        return ( ([ADSI]"LDAP://CN=ms-Exch-Schema-Version-Pt,CN=Schema,$CNC").rangeUpper )
    }

    function Get-ExchangeDomainLevel {
        $NC = Get-RootNC
        return( ([ADSI]"LDAP://CN=Microsoft Exchange System Objects,$NC").objectVersion )
    }

    function Clear-AutodiscoverServiceConnectionPoint( [string]$Name, [switch]$Wait) {
        $ConfigNC = Get-ForestConfigurationNC
        if ($Wait) {
            $ScriptBlock = {
                param($ServerName, $ConfigNC)
                do {
                    if ($null -ne $ConfigNC) {
                        $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
                        $LDAPSearch.SearchRoot = 'LDAP://{0}' -f $ConfigNC
                        $LDAPSearch.Filter = '(&(cn={0})(objectClass=serviceConnectionPoint)(serviceClassName=ms-Exchange-AutoDiscover-Service)(|(keywords=67661d7F-8FC4-4fa7-BFAC-E1D7794C1F68)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596)))' -f $ServerName

                        $Results = $LDAPSearch.FindAll()
                        if ($Results.Count -gt 0) {
                            $Results | ForEach-Object {
                                Write-Output ('Removing object {0}' -f $_.Path)
                                try {
                                    ([ADSI]($_.Path)).DeleteTree()
                                    Write-Output ('Successfully cleared AutodiscoverServiceConnectionPoint for {0}' -f $ServerName)
                                }
                                catch {
                                    Write-Error ('Problem clearing AutodiscoverServiceConnectionPoint for {0}: {1}' -f $ServerName, $Error[0].ExceptionMessage)
                                }
                            }
                            return $true
                        }
                        else {
                            Write-Output ('[VERBOSE] AutodiscoverServiceConnectionPoint not found for {0}, waiting a bit ..' -f $ServerName)
                            Start-Sleep -Seconds 10
                        }
                    }
                } while ($true)
            }

            if (-not $Global:BackgroundJobs) {
                $Global:BackgroundJobs = @()
            }
            $Job = Start-Job -ScriptBlock $ScriptBlock -ArgumentList $Name, $ConfigNC -Name ('Clear-AutodiscoverSCP-{0}' -f $Name)
            $Global:BackgroundJobs += $Job
            Write-MyOutput ('Started background job to clear AutodiscoverServiceConnectionPoint for {0} (Job ID: {1})' -f $Name, $Job.Id)
        }
        else {
            $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
            $LDAPSearch.SearchRoot = 'LDAP://{0}' -f $ConfigNC
            $LDAPSearch.Filter = '(&(cn={0})(objectClass=serviceConnectionPoint)(serviceClassName=ms-Exchange-AutoDiscover-Service)(|(keywords=67661d7F-8FC4-4fa7-BFAC-E1D7794C1F68)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596)))' -f $Name
            $LDAPSearch.FindAll() | ForEach-Object {

                Write-MyVerbose ('Removing object {0}' -f $_.Path)
                try {
                    ([ADSI]($_.Path)).DeleteTree()
                }
                catch {
                    Write-MyError ('Problem clearing serviceBindingInformation property on {0}: {1}' -f $_.Path, $Error[0].ExceptionMessage)
                }
            }
        }
    }

    function Set-AutodiscoverServiceConnectionPoint( [string]$Name, [string]$ServiceBinding, [switch]$Wait) {
        $ConfigNC = Get-ForestConfigurationNC
        if ($Wait) {
            $ScriptBlock = {
                param($ServerName, $ConfigNC, $serviceBindingValue)
                do {
                    if ($null -ne $ConfigNC) {
                        $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
                        $LDAPSearch.SearchRoot = 'LDAP://{0}' -f $ConfigNC
                        $LDAPSearch.Filter = '(&(cn={0})(objectClass=serviceConnectionPoint)(serviceClassName=ms-Exchange-AutoDiscover-Service)(|(keywords=67661d7F-8FC4-4fa7-BFAC-E1D7794C1F68)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596)))' -f $ServerName

                        $Results = $LDAPSearch.FindAll()
                        if ($Results.Count -gt 0) {
                            $Results | ForEach-Object {
                                Write-Output ('Setting serviceBindingInformation on {0} to {1}' -f $_.Path, $ServiceBindingValue)
                                try {
                                    $SCPObj = $_.GetDirectoryEntry()
                                    $null = $SCPObj.Put('serviceBindingInformation', $ServiceBindingValue)
                                    $SCPObj.SetInfo()
                                    Write-Output ('Successfully set AutodiscoverServiceConnectionPoint for {0}' -f $ServerName)
                                }
                                catch {
                                    Write-Error ('Problem setting AutodiscoverServiceConnectionPoint for {0}: {1}' -f $ServerName, $Error[0].ExceptionMessage)
                                }
                            }
                            return $true
                        }
                        else {
                            Write-Output ('[VERBOSE] AutodiscoverServiceConnectionPoint not found for {0}, waiting a bit ..' -f $ServerName)
                            Start-Sleep -Seconds 10
                        }
                    }
                } while ($true)
            }

            if (-not $Global:BackgroundJobs) {
                $Global:BackgroundJobs = @()
            }
            $Job = Start-Job -ScriptBlock $ScriptBlock -ArgumentList $Name, $ConfigNC, $ServiceBinding -Name ('Set-AutodiscoverSCP-{0}' -f $Name)
            $Global:BackgroundJobs += $Job
            Write-MyVerbose ('Started background job to clear AutodiscoverServiceConnectionPoint for {0} (Job ID: {1})' -f $Name, $Job.Id)
        }
        else {
            $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
            $LDAPSearch.SearchRoot = 'LDAP://{0}' -f $ConfigNC
            $LDAPSearch.Filter = '(&(cn={0})(objectClass=serviceConnectionPoint)(serviceClassName=ms-Exchange-AutoDiscover-Service)(|(keywords=67661d7F-8FC4-4fa7-BFAC-E1D7794C1F68)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596)))' -f $Name
            $LDAPSearch.FindAll() | ForEach-Object {
                Write-MyVerbose ('Setting serviceBindingInformation on {0} to {1}' -f $_.Path, $ServiceBinding)
                try {
                    $SCPObj = $_.GetDirectoryEntry()
                    $null = $SCPObj.Put( 'serviceBindingInformation', $ServiceBinding)
                    $SCPObj.SetInfo()
                }
                catch {
                    Write-MyError ('Problem setting serviceBindingInformation property on {0}: {1}' -f $_.Path, $Error[0].ExceptionMessage)
                }
            }
        }
    }

    function Test-ExistingExchangeServer( [string]$Name) {
        $CNC = Get-ForestConfigurationNC
        $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
        $LDAPSearch.SearchRoot = "LDAP://$CNC"
        $LDAPSearch.Filter = "(&(cn=$Name)(objectClass=msExchExchangeServer))"
        $Results = $LDAPSearch.FindAll()
        return ($Results.Count -gt 0)
    }

    function Get-LocalFQDNHostname {
        return ([System.Net.Dns]::GetHostByName(($env:computerName))).HostName
    }

    function Get-ADSite {
        try {
            return [System.DirectoryServices.ActiveDirectory.ActiveDirectorySite]::GetComputerSite()
        }
        catch {
            return $null
        }
    }

    function Get-ExchangeServerObjects {
        $CNC = Get-ForestConfigurationNC
        $LDAPSearch = New-Object System.DirectoryServices.DirectorySearcher
        $LDAPSearch.SearchRoot = "LDAP://$CNC"
        $LDAPSearch.Filter = "(objectCategory=msExchExchangeServer)"
        $LDAPSearch.PropertiesToLoad.Add("cn") | Out-Null
        $LDAPSearch.PropertiesToLoad.Add("msExchCurrentServerRoles") | Out-Null
        $LDAPSearch.PropertiesToLoad.Add("serialNumber") | Out-Null
        $Results = $LDAPSearch.FindAll()
        $Results | ForEach-Object {
            [pscustomobject][ordered]@{
                CN                       = $_.Properties.cn[0]
                msExchCurrentServerRoles = $_.Properties.msexchcurrentserverroles[0]
                serialNumber             = $_.Properties.serialnumber[0]
            }
        }
    }

    function Set-EdgeDNSSuffix ([string]$DNSSuffix) {
        Write-MyVerbose ('Setting Primary DNS Suffix to {0}' -f $DNSSuffix)
        #https://technet.microsoft.com/library%28EXCHG.150%29/ms.exch.setupreadiness.FqdnMissing.aspx?f=255&MSPPError=-2147217396
        #Update primary DNS Suffix for FQDN
        Set-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters\" -Name Domain -Value $DNSSuffix
        Set-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters\" -Name "NV Domain" -Value $DNSSuffix

    }

    function Import-ExchangeModule {
        Write-MyVerbose 'Loading Exchange PowerShell module'
        if ( -not ( Get-Command Connect-ExchangeServer -ErrorAction SilentlyContinue)) {
            $SetupPath = (Get-ItemProperty -Path $EXCHANGEINSTALLKEY -Name MsiInstallPath -ErrorAction SilentlyContinue).MsiInstallPath
            if ( ($State['InstallEdge'] -eq $true -and $SetupPath -and (Test-Path $(Join-Path $SetupPath "\bin\Exchange.ps1"))) -or ($State['InstallEdge'] -eq $false -and $SetupPath -and (Test-Path $(Join-Path $SetupPath "\bin\RemoteExchange.ps1")))) {
                if ( $State['InstallEdge']) {
                    Add-PSSnapin Microsoft.Exchange.Management.PowerShell.E2010
                    . "$SetupPath\bin\Exchange.ps1" | Out-Null
                }
                else {
                    Add-PSSnapin Microsoft.Exchange.Management.PowerShell.E2010
                    . "$SetupPath\bin\Exchange.ps1" | Out-Null
                    #                    . "$SetupPath\bin\RemoteExchange.ps1" | Out-Null
                    #                    try {
                    #                        Connect-ExchangeServer (Get-LocalFQDNHostname)
                    #                    }
                    #                    catch {
                    #                        Write-MyError 'Problem loading Exchange module'
                    #                    }
                }


            }
            else {
                Write-MyWarning "Can't determine installation path to load Exchange module"
            }
        }
        else {
            Write-MyWarning 'Exchange module already loaded'
        }
    }

    function Install-Exchange15_ {
        $ver = $State['MajorSetupVersion']
        Write-MyOutput "Installing Microsoft Exchange Server ($ver)"
        $PresenceKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{CD981244-E9B8-405A-9026-6AEB9DCEF1F1}'

        if ( $State['Recover']) {
            Write-MyOutput 'Wil run Setup in recover mode'
            $Params = '/mode:RecoverServer', $State['IAcceptSwitch'], '/DoNotStartTransport', '/InstallWindowsComponents'
            if ( $State['TargetPath']) {
                $Params += "/TargetDir:`"$($State['TargetPath'])`""
            }
        }
        else {
            if ( $State['Upgrade']) {
                Write-MyOutput 'Will run Setup in upgrade mode'
                $Params = '/mode:Upgrade', $State['IAcceptSwitch']
                if ([version]$State['ExSetupVersion'] -ge [version]$EXSESETUPEXE_CU1) {
                    $TrialKey = '0000-0000-0000-0000-0000'
                    $Key = $null
                    if ($State['ProductKey']) {
                        if ($State['ProductKey'] -isnot [System.Security.SecureString]) {
                            throw 'Invalid product key state.'
                        }
                        $Pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($State['ProductKey'])
                        try {
                            $Key = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($Pointer)
                        }
                        finally {
                            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($Pointer)
                        }
                        if ($Key -notmatch '\A[A-Za-z0-9]{4}(-[A-Za-z0-9]{4}){4}\z') {
                            throw 'ProductKey must contain five groups of four alphanumeric characters.'
                        }
                    }
                    else {
                        if ($null -eq $State['UseTrialProductKey']) {
                            $State['UseTrialProductKey'] = (Get-InstalledExchangeVersion) -lt [version]$EXSESETUPEXE_CU1
                            Save-State $State
                        }
                        if ($State['UseTrialProductKey']) {
                            $Key = $TrialKey
                        }
                    }
                    if ($Key) {
                        if ($Key -eq $TrialKey) {
                            Write-MyWarning 'No ProductKey specified, using trial key. You will have 180 days to configure a product key, and will be limited to 5 mailbox databases.'
                        }
                        $Params += "/ProductKey:$Key"
                    }
                }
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
                if ([string]::IsNullOrEmpty( $RolesParam)) {
                    $RolesParam = 'Mailbox'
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
            exit $ERR_PROBLEMEXCHANGESETUP
        }
    }

    function Initialize-Exchange {
        if (!$State['InstallEdge']) {
            $params = @()
            Write-MyOutput 'Checking Exchange organization existence'
            if (-not (Get-ExchangeOrganization)) {
                $params += '/PrepareAD', "/OrganizationName:`"$($State['OrganizationName'])`""
            }
            else {
                $params += '/PrepareAD'
            }
        }
        if ($params.count -gt 0) {
            if (!$State['InstallEdge']) {
                Write-MyOutput "Preparing AD, Exchange organization will be $($State['OrganizationName'])"
            }
            $params += $State['IAcceptSwitch']
            $Result = Invoke-Process $State['SourcePath'] 'setup.exe' $params
            $MinDFL = Get-RequiredExchangeDomainLevel ([version]$State['ExSetupVersion'])
            if ( $Result -ne 0 -or -not (Get-ExchangeOrganization) -or
                ( (Get-ExchangeForestLevel) -lt $EX2019_MINFORESTLEVEL) -or
                ( (Get-ExchangeDomainLevel) -lt $MinDFL)) {
                Write-MyError 'Problem updating schema, domain or Exchange organization. Please consult the Exchange setup log, i.e. C:\ExchangeSetupLogs\ExchangeSetup.log'
                exit $ERR_PROBLEMADPREPARE
            }
        }
        else {
            Write-MyWarning "Exchange organization $($State['OrganizationName']) already exists, skipping this step"
        }
    }

    function Install-WindowsFeatures( $MajorOSVersion) {
        Write-MyOutput 'Configuring Windows Features'

        if ( $State['InstallEdge']) {
            $Feats = [array]'ADLDS'
        }
        else {
            $Feats = 'Server-Media-Foundation', 'NET-Framework-45-Core', 'NET-Framework-45-ASPNET',
            'NET-WCF-HTTP-Activation45', 'NET-WCF-Pipe-Activation45', 'NET-WCF-TCP-Activation45',
            'NET-WCF-TCP-PortSharing45', 'RPC-over-HTTP-proxy', 'RSAT-Clustering',
            'RSAT-Clustering-CmdInterface', 'RSAT-Clustering-PowerShell', 'WAS-Process-Model',
            'Web-Asp-Net45', 'Web-Basic-Auth', 'Web-Client-Auth', 'Web-Digest-Auth',
            'Web-Dir-Browsing', 'Web-Dyn-Compression', 'Web-Http-Errors', 'Web-Http-Logging',
            'Web-Http-Redirect', 'Web-Http-Tracing', 'Web-ISAPI-Ext', 'Web-ISAPI-Filter',
            'Web-Metabase', 'Web-Mgmt-Service', 'Web-Net-Ext45', 'Web-Request-Monitor',
            'Web-Server', 'Web-Stat-Compression', 'Web-Static-Content', 'Web-Windows-Auth',
            'Web-WMI', 'RSAT-ADDS'

            if ( !( Test-ServerCore)) {
                $Feats += 'RSAT-Clustering-Mgmt', 'Web-Mgmt-Console', 'Windows-Identity-Foundation'
            }
        }
        $Feats += 'Bits'

        $Result = Install-WindowsFeature $Feats -ErrorAction Stop
        if (-not $Result.Success) {
            Write-MyError "Windows feature installation failed: $($Result.ExitCode)"
            exit $ERR_PROBLEMADDINGFEATURE
        }

        $PendingFeatures = @()
        foreach ( $Feat in $Feats) {
            $Feature = Get-WindowsFeature -Name $Feat -ErrorAction Stop
            if ($Feature.Installed) {
                continue
            }
            if ($Result.RestartNeeded -eq 'Yes' -and $Feature.InstallState -eq 'InstallPending') {
                $PendingFeatures += $Feat
            }
            else {
                Write-MyError "Feature $Feat appears not to be installed"
                exit $ERR_PROBLEMADDINGFEATURE
            }
        }
        $State['PendingWindowsFeatures'] = $PendingFeatures

        'NET-WCF-MSMQ-Activation45', 'MSMQ' | ForEach-Object {
            if ( Get-WindowsFeature -Name $_) {
                Write-MyOutput ('Removing obsolete feature {0}' -f $_)
                Remove-WindowsFeature -Name $_
            }
        }
    }

    function Test-MyPackage( $PackageID) {
        # Some packages are released using different GUIDs, specify more than 1 using '|'
        $PackageSet = $PackageID.split('|')
        $PresenceKey = $null
        foreach ( $ID in $PackageSet) {
            Write-MyVerbose "Checking if package $ID is installed .."
            $PresenceKey = (Get-CimInstance -ClassName Win32_QuickFixEngineering | Where-Object { $_.HotfixID -eq $ID }).HotfixID
            if ( !( $PresenceKey)) {
                $PresenceKey = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$ID" -Name 'DisplayName' -ErrorAction SilentlyContinue).DisplayName
                if (!( $PresenceKey)) {
                    # Alternative (seen KB2803754, 2802063 register here)
                    $PresenceKey = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\$ID" -Name 'DisplayName' -ErrorAction SilentlyContinue).DisplayName
                    if ( !( $PresenceKey)) {
                        # Alternative (eg Office2010FilterPack SP1)
                        $PresenceKey = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\$ID" -Name 'DisplayName' -ErrorAction SilentlyContinue).DisplayName
                        if ( !( $PresenceKey)) {
                            # Check for installed Exchange IUs
                            $IUPath = 'Exchange 2019'
                            $PresenceKey = (Get-ItemProperty -Path ('HKLM:\Software\Microsoft\Updates\{0}\{1}' -f $IUPath, $ID) -Name 'PackageName' -ErrorAction SilentlyContinue).PackageName
                        }
                    }
                }
            }
        }
        return $PresenceKey
    }

    function Install-MyPackage {
        param ( [String]$PackageID, [string]$Package, [String]$FileName, [String]$OnlineURL, [array]$Arguments, [switch]$NoDownload)

        if ( $PackageID) {
            Write-MyOutput "Processing $Package ($PackageID)"
            $PresenceKey = Test-MyPackage $PackageID
        }
        else {
            # Just install, don't detect
            Write-MyOutput "Processing $Package"
            $PresenceKey = $false
        }
        $RunFrom = $State['InstallPath']
        if ( !( $PresenceKey )) {

            if ( $FileName.contains('|')) {
                # Filename contains filename (dl) and package name (after extraction)
                $PackageFile = ($FileName.Split('|'))[1]
                $FileName = ($FileName.Split('|'))[0]
                if ( !( Get-MyPackage $Package '' $FileName $RunFrom)) {
                    # Download & Extract
                    if ( !( Get-MyPackage $Package $OnlineURL $PackageFile $RunFrom)) {
                        Write-MyError "Problem downloading/accessing $Package"
                        exit $ERR_PROBLEMPACKAGEDL
                    }
                    Write-MyOutput "Extracting Hotfix Package $Package"
                    Invoke-Extract $RunFrom $PackageFile

                    if ( !( Get-MyPackage $Package $OnlineURL $PackageFile $RunFrom)) {
                        Write-MyError "Problem downloading/accessing $Package"
                        exit $ERR_PROBLEMPACKAGEEXTRACT
                    }
                }
            }
            else {
                if ( $NoDownload) {
                    $RunFrom = Split-Path -Path $OnlineURL -Parent
                    Write-MyVerbose "Will run $FileName straight from $RunFrom"
                }
                if ( !( Get-MyPackage $Package $OnlineURL $FileName $RunFrom)) {
                    Write-MyError "Problem downloading/accessing $Package"
                    exit $ERR_PROBLEMPACKAGEDL
                }
            }

            Write-MyOutput "Installing $Package from $RunFrom"
            $rval = Invoke-Process $RunFrom $FileName $Arguments

            if ( $PackageID) {
                $PresenceKey = Test-MyPackage $PackageID
            }
            else {
                # Don't check post-installation
                $PresenceKey = $true
            }
            if ($rval -in @(0, 3010, 1638, -2145124329) -and
                ($rval -in @(3010, -2145124329) -or $PresenceKey)) {
                switch ( $rval) {
                    3010: {
                        Write-MyVerbose "Installation $Package successful, reboot required"
                    }
                    -2145124329: {
                        Write-MyVerbose "$Package not applicable or blocked - ignoring"
                    }
                    default: {
                        Write-MyVerbose "Installation $Package successful"
                    }
                }
            }
            else {
                Write-MyError "Problem installing $Package - For fixes, check $($ENV:WINDIR)\WindowsUpdate.log; For .NET Framework issues, check 'Microsoft .NET Framework 4 Setup' HTML document in $($ENV:TEMP)"
                exit $ERR_PROBLEMPACKAGESETUP
            }
        }
        else {
            Write-MyVerbose "$Package already installed"
        }
    }

    function Get-FFLText( $FFL = 0) {
        $FFLlevels = @{
            0           = 'Unknown or unsupported'
            $FFL_2003   = '2003'
            $FFL_2008   = '2008'
            $FFL_2008R2 = '2008R2'
            $FFL_2012   = '2012'
            $FFL_2012R2 = '2012R2'
            $FFL_2016   = '2016'
            $FFL_2025   = '2025'
        }
        return ($FFLlevels.GetEnumerator() | Where-Object { $FFL -ge $_.Name } | Sort-Object Name -Descending | Select-Object -First 1).Value
    }

    function Get-NetVersionText( $NetVersion = 0) {
        $NETversions = @{
            0               = 'Unknown or unsupported'
            $NETVERSION_48  = '4.8'
            $NETVERSION_481 = '4.8.1'
        }
        return ($NetVersions.GetEnumerator() | Where-Object { $NetVersion -ge $_.Name } | Sort-Object Name -Descending | Select-Object -First 1).Value
    }

    function Get-NETVersion {
        $NetVersion = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
        return [int]$NetVersion
    }

    function Set-NETFrameworkInstallBlock {
        param ( [String]$Version, [String]$KB, [string]$Key)
        $RegKey = 'HKLM:\Software\Microsoft\NET Framework Setup\NDP\WU'
        $RegName = ('BlockNetFramework{0}' -f $Key)
        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            if ( -not (Test-Path $RegKey -ErrorAction SilentlyContinue)) {
                Write-MyOutput ('Set installation blockade for .NET Framework {0} ({1})' -f $Version, $KB)
                New-Item -Path (Split-Path $RegKey -Parent) -Name (Split-Path $RegKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
            }
        }
        New-ItemProperty -Path $RegKey -Name $RegName -Value 1 -ErrorAction SilentlyContinue | Out-Null
        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            Write-MyError "Unable to set registry entry $RegKey\$RegName"
        }
    }

    function Remove-NETFrameworkInstallBlock {
        param ( [String]$Version, [String]$KB, [string]$Key)
        $RegKey = 'HKLM:\Software\Microsoft\NET Framework Setup\NDP\WU'
        $RegName = ('BlockNetFramework{0}' -f $Key)
        if ( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue) {
            Write-MyOutput ('Remove installation blockade for .NET Framework {0} ({1})' -f $Version, $KB)
            Remove-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue | Out-Null
        }
        if ( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue) {
            Write-MyError "Unable to set registry entry $RegKey\$RegName"
        }
    }

    function Test-Preflight {
        Write-MyOutput 'Performing preflight checks'

        if ([version]$FullOSVersion -lt [version]$WS2019_PREFULL) {
            Write-MyError 'Windows Server 2019 or later is required.'
            exit $ERR_UNEXPECTEDOS
        }

        $State['ExSetupVersion'] = Get-DetectedFileVersion (Join-Path $State['SourcePath'] 'Setup\ServerRoles\Common\ExSetup.exe')
        $SetupVersion = $null
        if (-not [version]::TryParse([string]$State['ExSetupVersion'], [ref]$SetupVersion)) {
            Write-MyError 'Cannot determine the Exchange setup version from the source media.'
            exit $ERR_MISSINGEXCHANGESETUP
        }
        if ($SetupVersion.Major -ne 15 -or $SetupVersion.Minor -ne 2 -or $SetupVersion -lt [version]$EX2019SETUPEXE_CU10) {
            Write-MyError 'Unsupported version of Exchange detected. Exchange 2016 and earlier are not supported; use Exchange 2019 CU10 or later, or Exchange SE.'
            exit $ERR_UNSUPPORTEDEX
        }
        $State['MajorSetupVersion'] = [decimal]$EX2019_MAJOR
        $State['MinorSetupVersion'] = [decimal]('{0}.{1}' -f $SetupVersion.Build, $SetupVersion.Revision)
        $State['SetupVersionText'] = Get-SetupTextVersion ($SetupVersion.ToString())
        Write-MyOutput ('ExSetup version: {0}' -f $State['SetupVersionText'])

        $Computer = Get-LocalFQDNHostname
        if ( $Computer) {
            Write-MyOutput "Computer name is $Computer"
        }

        Write-MyOutput 'Checking temporary installation folder'
        mkdir $State['InstallPath'] -ErrorAction SilentlyContinue | Out-Null
        if ( !( Test-Path $State['InstallPath'])) {
            Write-MyError "Can't create temporary folder $($State['InstallPath'])"
            exit $ERR_CANTCREATETEMPFOLDER
        }

        Write-MyOutput "Operating System is $($MajorOSVersion).$($MinorOSVersion)"
        Write-MyOutput ('Server core mode: {0}' -f (Test-ServerCore))

        $NetVersion = Get-NETVersion
        $NetVersionText = Get-NetVersionText $NetVersion
        Write-MyOutput ".NET Framework is $NetVersion ($NetVersionText)"

        if (! ( Test-Admin)) {
            Write-MyError 'Script requires running in elevated mode'
            exit $ERR_RUNNINGNONADMINMODE
        }
        else {
            Write-MyOutput 'Script running in elevated mode'
        }

        if ( $State['AutoPilot']) {
            if ( -not( $State['AdminAccount'] -and $State['AdminPassword'])) {
                try {
                    $Script:Credentials = Get-Credential -UserName ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) -Message 'Enter credentials to use'
                    $State['AdminAccount'] = $Credentials.UserName
                    $State['AdminPassword'] = $Credentials.Password
                }
                catch {
                    Write-MyError 'AutoPilot specified but no or improper credentials provided'
                    exit $ERR_NOACCOUNTSPECIFIED
                }
            }
            Write-MyOutput 'Checking provided credentials'
            if ( Test-Credentials) {
                Write-MyOutput 'Credentials seem valid'
            }
            else {
                Write-MyError "Provided credentials don't seem to be valid"
                exit $ERR_INVALIDCREDENTIALS
            }
        }

        if ( $State["SkipRolesCheck"] -or $State['InstallEdge']) {
            Write-MyOutput 'SkipRolesCheck: Skipping validation of Schema & Enterprise Administrators membership'
        }
        else {
            if (! ( Test-SchemaAdmin)) {
                Write-MyError 'Current user is not member of Schema Administrators'
                exit $ERR_RUNNINGNONSCHEMAADMIN
            }
            else {
                Write-MyOutput 'User is member of Schema Administrators'
            }

            if (! ( Test-EnterpriseAdmin)) {
                Write-MyError 'User is not member of Enterprise Administrators'
                exit $ERR_RUNNINGNONENTERPRISEADMIN
            }
            else {
                Write-MyOutput 'User is member of Enterprise Administrators'
            }
        }
        if (!$State['InstallEdge']) {
            $ADSite = Get-ADSite
            if ( $ADSite) {
                Write-MyOutput "Computer is located in AD site $ADSite"
            }
            else {
                Write-MyError 'Could not determine Active Directory site'
                exit $ERR_COULDNOTDETERMINEADSITE
            }

            $ExOrg = Get-ExchangeOrganization
            if ( $ExOrg) {
                if ( $State['OrganizationName']) {
                    if ( $State['OrganizationName'] -ne $ExOrg) {
                        Write-MyError "OrganizationName mismatches with discovered Exchange Organization name ($ExOrg, expected $($State['OrganizationName']))"
                        exit $ERR_ORGANIZATIONNAMEMISMATCH
                    }
                }
                Write-MyOutput "Exchange Organization is: $ExOrg"
            }
            else {
                if ( $State['OrganizationName']) {
                    Write-MyOutput "Exchange Organization will be: $($State['OrganizationName'])"
                }
                else {
                    Write-MyError 'OrganizationName not specified and no Exchange Organization discovered'
                    exit $ERR_MISSINGORGANIZATIONNAME
                }
            }
        }
        Write-MyOutput 'Checking if we can access Exchange setup ..'

        if (! (Test-Path (Join-Path $State['SourcePath'] "setup.exe"))) {
            Write-MyError "Can't find Exchange setup at $($State['SourcePath'])"
            exit $ERR_MISSINGEXCHANGESETUP
        }
        else {
            Write-MyOutput "Exchange setup located at $(Join-Path $($State['SourcePath']) "setup.exe")"
        }

        if ( !($State['InstallEdge']) -and [System.Version]$SetupVersion -ge $EX2019SETUPEXE_CU15) {
            $Ex2013Exists = Get-ExchangeServerObjects | Where-Object { $_.serialNumber[0] -like 'Version 15.0*' }
            if ( $Ex2013Exists) {
                Write-MyError ('Exchange 2013 detected: {0}. Exchange 2019 CU15 or later cannot co-exist with Exchange 2013' -f ($Ex2013Exists | Select-Object Name) -join ',')
                exit $ERR_EX19EX2013COEXIST
            }
        }

        if ( [System.Version]$FullOSVersion -ge $WS2025_PREFULL -and [System.Version]$SetupVersion -lt $EX2019SETUPEXE_CU15) {
            Write-MyError 'Windows Server 2025 is only supported for Exchange 2019 CU15 or later.'
            exit $ERR_UNEXPECTEDOS
        }

        if ( [System.Version]$FullOSVersion -ge $WS2022_PREFULL -and [System.Version]$FullOSVersion -lt $WS2025_PREFULL -and [System.Version]$SetupVersion -lt $EX2019SETUPEXE_CU12) {
            Write-MyError 'Windows Server 2022 is only supported for Exchange Server 2019 CU12 or later'
            exit $ERR_UNEXPECTEDOS
        }

        if ( $State['NoSetup'] -or $State['Recover'] -or $State['Upgrade']) {
            Write-MyOutput 'Not checking roles (NoSetup, Recover or Upgrade mode)'
        }
        else {
            Write-MyOutput 'Checking roles to install'
            if ( !( $State['InstallMailbox']) -and !($State['InstallEdge']) ) {
                Write-MyError 'No roles specified to install'
                exit $ERR_UNKNOWNROLESSPECIFIED
            }
        }

        if ( $State["MajorSetupVersion"] -eq $EX2019_MAJOR -and [System.Version]$State["SetupVersion"] -lt [System.Version]$EX2019SETUPEXE_CU14 ) {
            if ( $State['DoNotEnableEP']) {
                Write-MyWarning 'DoNotEnableEP is not supported with this Exchange version, ignoring this switch'
                $State['DoNotEnableEP'] = $false
            }
            if ( $State['DoNotEnableEP_FEEWS']) {
                Write-MyWarning 'DoNotEnableEP_FEEWS is not supported with this Exchange version, ignoring this switch'
                $State['DoNotEnableEP_FEEWS'] = $false
            }
        }

        if ( ($State["MajorSetupVersion"] -eq $EX2019_MAJOR) -and [System.Version]$State["SetupVersion"] -ge [System.Version]$EX2019SETUPEXE_CU11 ) {
            if ( $State['DiagnosticData']) {
                $State['IAcceptSwitch'] = '/IAcceptExchangeServerLicenseTerms_DiagnosticDataON'
                Write-MyOutput 'Will deploy Exchange with Data Collection enabled'
            }
            else {
                $State['IAcceptSwitch'] = '/IAcceptExchangeServerLicenseTerms_DiagnosticDataOFF'
            }
        }
        else {
            $State['IAcceptSwitch'] = '/IAcceptExchangeServerLicenseTerms'
        }

        if ( !($State['InstallEdge'])) {
            if ( ( Test-ExistingExchangeServer $env:computerName) -and ($State["InstallPhase"] -eq 1)) {
                if ( $State['Recover']) {
                    Write-MyOutput 'Recovery mode specified, Exchange server object found'
                }
                else {
                    if ( Test-Path $EXCHANGEINSTALLKEY) {
                        Write-MyOutput 'Existing Exchange server object found in Active Directory, and installation seems present - switching to Upgrade mode'
                        $State['Upgrade'] = $true
                    }
                    else {
                        Write-MyError 'Existing Exchange server object found in Active Directory, but installation missing - please use Recover switch to recover a server'
                        exit $ERR_PROBLEMEXCHANGESERVEREXISTS
                    }
                }
            }

            Write-MyOutput 'Checking domain membership status ..'
            if (! ( Get-CimInstance -ClassName Win32_ComputerSystem).PartOfDomain) {
                Write-MyError 'System is not domain-joined'
                exit $ERR_NOTDOMAINJOINED
            }
        }
        else {
            if ( ($State["InstallPhase"] -eq 1)) {
                if ( Test-Path $EXCHANGEINSTALLKEY) {
                    Write-MyOutput 'Exchange installation found - switching to Upgrade mode'
                    $State['Upgrade'] = $true
                }
            }
        }
        if ($State['Upgrade'] -or (Test-Path $EXCHANGEINSTALLKEY)) {
            try {
                $InstalledVersion = Get-InstalledExchangeVersion
            }
            catch {
                Write-MyError "Cannot determine the installed Exchange version: $_"
                exit $ERR_UNSUPPORTEDEX
            }
            if ($InstalledVersion.Major -ne 15 -or $InstalledVersion.Minor -ne 2) {
                Write-MyError 'Unsupported version of Exchange detected. Exchange 2016 and earlier cannot be upgraded in place.'
                exit $ERR_UNSUPPORTEDEX
            }
        }
        Write-MyOutput 'Checking NIC configuration ..'
        if (! (Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True AND DHCPEnabled=False')) {
            $AzureHosted = Get-Service | Where-Object { $_.Name -ieq 'Windows Azure Guest Agent' -or $_.Name -ieq 'Windows Azure Network Agent' -or $_.Name -ieq 'Windows Azure Telemetry Service' }
            if ( -not $AzureHosted) {
                Write-MyError "System doesn't have a static IP addresses configured"
                exit $ERR_NOFIXEDIPADDRESS
            }
            else {
                Write-MyOutput 'Ignoring absence of static IP address assignment(s) as Azure service(s) are present.'
            }
        }
        else {
            Write-MyVerbose 'Static IP address(es) assigned.'
        }
        if ( $State['TargetPath']) {
            $Location = Split-Path $State['TargetPath'] -Qualifier
            Write-MyOutput 'Checking installation path ..'
            if ( !(Test-Path $Location)) {
                Write-MyError "MDB log location unavailable: ($Location)"
                exit $ERR_MDBDBLOGPATH
            }
        }
        if ( $State['InstallMDBLogPath']) {
            $Location = Split-Path $State['InstallMDBLogPath'] -Qualifier
            Write-MyOutput 'Checking MDB log path ..'
            if ( !(Test-Path $Location)) {
                Write-MyError "MDB log location unavailable: ($Location)"
                exit $ERR_MDBDBLOGPATH
            }
        }
        if ( $State['InstallMDBDBPath']) {
            $Location = Split-Path $State['InstallMDBDBPath'] -Qualifier
            Write-MyOutput 'Checking MDB database path ..'
            if ( !(Test-Path $Location)) {
                Write-MyError "MDB database location unavailable: ($Location)"
                exit $ERR_MDBDBLOGPATH
            }
        }
        if ( !($State['InstallEdge'])) {
            Write-MyOutput 'Checking Exchange Forest Schema Version'
            $minFFL = $EX2019_MINFORESTLEVEL
            $minDFL = Get-RequiredExchangeDomainLevel $SetupVersion
            $EFL = Get-ExchangeForestLevel
            if ( $EFL) {
                Write-MyOutput "Exchange Forest Schema Version is $EFL"
            }
            else {
                Write-MyOutput 'Active Directory is not prepared'
            }
            if ( $EFL -lt $minFFL) {
                if ( $State['InstallPhase'] -eq 4) {
                    # Only check before starting setup
                    Write-MyError "Minimum required FFL version is $minFFL, aborting"
                    exit $ERR_BADFORESTLEVEL
                }
            }

            Write-MyOutput 'Checking Exchange Domain Version'
            $EDV = Get-ExchangeDomainLevel
            if ( $EDV) {
                Write-MyOutput "Exchange Domain Version is $EDV"
            }
            if ( $EDV -lt $minDFL) {
                if ( $State['InstallPhase'] -eq 4) {
                    # Only check before starting setup
                    Write-MyError "Minimum required DFL version is $minDFL, aborting"
                    exit $ERR_BADDOMAINLEVEL
                }
            }

            Write-MyOutput 'Checking domain mode'
            if ( Test-DomainNativeMode -eq $DOMAIN_MIXEDMODE) {
                Write-MyError 'Domain is in mixed mode, native mode is required'
                exit $ERR_ADMIXEDMODE
            }
            else {
                Write-MyOutput 'Domain is in native mode'
            }

            Write-MyOutput 'Checking Forest Functional Level'
            $FFL = Get-ForestFunctionalLevel
            if ( $FFL -lt $FFL_2012R2) {
                Write-MyError ('Exchange Server 2019 or later requires Forest Functionality Level 2012R2 ({0}).' -f $FFL)
                exit $ERR_ADFORESTLEVEL
            }
            Write-MyOutput ('Forest Functional Level is {0} ({1})' -f $FFL, (Get-FFLText $FFL))
        }
        if ( Get-PSExecutionPolicy) {
            # Referring to http://support.microsoft.com/kb/2810617/en
            Write-MyWarning 'PowerShell Execution Policy is configured through GPO and may prohibit Exchange Setup. Clearing entry.'
            Remove-ItemProperty -Path HKLM:\SOFTWARE\Policies\Microsoft\Windows\PowerShell -Name ExecutionPolicy -Force
        }
    }

    function Cleanup {
        Write-MyOutput "Cleaning up .."

        if ( Get-WindowsFeature Bits) {
            Write-MyOutput "Removing BITS feature"
            Remove-WindowsFeature Bits
        }
        Write-MyVerbose "Removing state file $Statefile"
        Remove-Item $Statefile
    }

    function Invoke-LockScreen {
        Write-MyVerbose 'Locking system'
        rundll32.exe user32.dll, LockWorkStation
    }

    function Enable-HighPerformancePowerPlan {
        Write-MyVerbose 'Configuring Power Plan'
        $null = Start-Process -FilePath 'powercfg.exe' -ArgumentList ('/setactive', '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c') -NoNewWindow -PassThru -Wait
        $CurrentPlan = Get-CimInstance -Namespace root\cimv2\power -ClassName Win32_PowerPlan | Where-Object { $_.IsActive }
        Write-MyOutput "Power Plan active: $($CurrentPlan.ElementName)"
    }

    function Disable-NICPowerManagement {
        # http://support.microsoft.com/kb/2740020
        Write-MyVerbose 'Disabling Power Management on Network Adapters'
        # Find physical adapters that are OK and are not disabled
        $NICs = Get-CimInstance -ClassName Win32_NetworkAdapter | Where-Object { $_.AdapterTypeId -eq 0 -and $_.PhysicalAdapter -and $_.ConfigManagerErrorCode -eq 0 -and $_.ConfigManagerErrorCode -ne 22 }
        foreach ( $NIC in $NICs) {
            $PNPDeviceID = ($NIC.PNPDeviceID).ToUpper()
            $NICPowerMgt = Get-CimInstance -ClassName MSPower_DeviceEnable -Namespace root\wmi | Where-Object { $_.instancename -match [regex]::escape( $PNPDeviceID) }
            if ($NICPowerMgt.Enable) {
                Set-CimInstance -InputObject $NICPowerMgt -Property @{Enable = $false }
                $NICPowerMgt = Get-CimInstance -ClassName MSPower_DeviceEnable -Namespace root\wmi | Where-Object { $_.instancename -match [regex]::escape( $PNPDeviceID) }
                if ($NICPowerMgt.Enable) {
                    Write-MyError "Problem disabling power management on $($NIC.Name) ($PNPDeviceID)"
                }
                else {
                    Write-MyOutput "Disabled power management on $($NIC.Name) ($PNPDeviceID)"
                }
            }
            else {
                Write-MyVerbose "Power management already disabled on $($NIC.Name) ($PNPDeviceID)"
            }
        }
    }

    function Set-Pagefile {
        Write-MyVerbose 'Checking Pagefile Configuration'
        $CS = Get-CimInstance -ClassName Win32_ComputerSystem
        if ($CS.AutomaticManagedPagefile) {
            Write-MyVerbose 'System configured to use Automatic Managed Pagefile, reconfiguring'
            try {
                $InstalledMem = $CS.TotalPhysicalMemory
                $DesiredSize = [int]($InstalledMem / 4 / 1MB)
                Write-MyVerbose ('Configuring PageFile to 25% of Total Memory: {0}MB' -f $DesiredSize)
                Set-CimInstance -InputObject $CS -Property @{AutomaticManagedPagefile = $false }
                $CPF = Get-CimInstance -ClassName Win32_PageFileSetting
                Set-CimInstance -InputObject $CPF -Property @{InitialSize = $DesiredSize; MaximumSize = $DesiredSize }
            }
            catch {
                Write-MyError "Problem reconfiguring pagefile: $($ERROR[0])"
            }
            $CPF = Get-CimInstance -ClassName Win32_PageFileSetting
            Write-MyOutput "Pagefile set to manual, initial/maximum size: $($CPF.InitialSize)MB / $($CPF.MaximumSize)MB"
        }
        else {
            Write-MyVerbose 'Manually configured page file, skipping configuration'
        }
    }

    function Set-TCPSettings {
        Write-MyVerbose 'Configuring RPC Timeout setting'
        $RegKey = "HKLM:\Software\Policies\Microsoft\Windows NT\RPC"
        $RegName = "MinimumConnectionTimeout"
        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            if ( -not (Test-Path $RegKey -ErrorAction SilentlyContinue)) {
                New-Item -Path (Split-Path $RegKey -Parent) -Name (Split-Path $RegKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
            }
        }
        Write-MyOutput 'Setting RPC Timeout to 120 seconds'
        New-ItemProperty -Path $RegKey -Name $RegName -Value 120 -ErrorAction SilentlyContinue | Out-Null

        Write-MyVerbose 'Configuring Keep-Alive Timeout setting'
        $RegKey = "HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters"
        $RegName = "KeepAliveTime"
        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            if ( -not (Test-Path $RegKey -ErrorAction SilentlyContinue)) {
                New-Item -Path (Split-Path $RegKey -Parent) -Name (Split-Path $RegKey -Leaf) -ErrorAction SilentlyContinue | Out-Null
            }
        }
        Write-MyOutput 'Setting Keep-Alive Timeout to 15 minutes'
        New-ItemProperty -Path $RegKey -Name $RegName -Value 900000 -ErrorAction SilentlyContinue | Out-Null
    }

    function Disable-SSL3 {
        # SSL3 disabling/Poodle, https://support.microsoft.com/en-us/kb/187498
        Write-MyVerbose 'Disabling SSL3 protocol for services'
        $RegKey = "HKLM:\System\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\SSL 3.0\Server"
        $RegName = "Enabled"
        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            if ( -not (Test-Path $RegKey -ErrorAction SilentlyContinue)) {
                New-Item -Path (Split-Path $RegKey -Parent) -Name (Split-Path $RegKey -Leaf) -Force -ErrorAction SilentlyContinue | Out-Null
            }
        }
        Write-MyVerbose "Setting registry $RegKey\$RegName to 0"
        New-ItemProperty -Path $RegKey -Name $RegName -Value 0 -ErrorAction SilentlyContinue -Force | Out-Null
    }

    function Disable-RC4 {
        # https://support.microsoft.com/en-us/kb/2868725
        # Note: Can't use regular New-Item as registry path contains '/' (always interpreted as path splitter)
        Write-MyVerbose 'Disabling RC4 protocol for services'
        $RC4Keys = @('RC4 128/128', 'RC4 40/128', 'RC4 56/128')
        $RegKey = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Ciphers'
        $RegName = "Enabled"
        foreach ( $RC4Key in $RC4Keys) {
            if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
                if ( -not (Test-Path $RegKey -ErrorAction SilentlyContinue)) {
                    $RegHandle = (Get-Item 'HKLM:\').OpenSubKey( $RegKey, $true)
                    $RegHandle.CreateSubKey( $RC4Key) | Out-Null
                    $RegHandle.Close()
                }
            }
            Write-MyVerbose "Setting registry $RegKey\$RegName\RC4Key to 0"
            New-ItemProperty -Path (Join-Path (Join-Path 'HKLM:\' $RegKey) $RC4Key) -Name $RegName -Value 0 -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }

    function Enable-ECC {
        # https://learn.microsoft.com/en-us/exchange/architecture/client-access/certificates?view=exchserver-2019#elliptic-curve-cryptography-certificates-support-in-exchange-server
        Write-MyVerbose 'Enabling Elliptic Curve Cryptography support'

        $RegKey = 'HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\Diagnostics'
        $RegName = 'EnableEccCertificateSupport'

        if ( -not( Get-ItemProperty -Path $RegKey -Name $RegName -ErrorAction SilentlyContinue)) {
            Write-MyVerbose ('Setting {0}\{1} to 1' -f $RegKey, $RegName)
            New-ItemProperty -Path $RegKey -Name $RegName -Value 1 -Type String -Force -ErrorAction SilentlyContinue
        }

        # If overrides were configured, disable these (obsolete and not fully supporting ECC)
        $Override = Get-SettingOverride | Where-Object { ($_.SectionName -eq "ECCCertificateSupport") -and ($_.Parameters -eq "Enabled=true") }
        if ( $Override) {
            Write-MyVerbose ('Override for ECC found, removing (obsolete)')
            $Override | Remove-SettingOverride
            Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh
            Restart-Service -Name W3SVC, WAS -Force
        }
        else {
            Write-MyVerbose ('No override configuration for ECC found')
        }
    }

    function Remove-LegacyECC {
        $RegKey = 'HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\Diagnostics'
        $RegName = 'EnableEccCertificateSupport'
        if (Test-Path $RegKey) {
            $Properties = Get-ItemProperty -Path $RegKey -ErrorAction Stop
            $Property = $Properties.PSObject.Properties[$RegName]
            if ($null -ne $Property) {
                if ([string]$Property.Value -eq '1') {
                    Remove-ItemProperty -Path $RegKey -Name $RegName -ErrorAction Stop
                    Write-MyOutput 'Removed the legacy ECC certificate support registry value.'
                }
                else {
                    Write-MyWarning "Retaining the existing $RegName value; it is not enabled."
                }
            }
        }
    }

    function Enable-CU1SmtpTLS13 {
        if ($State['InstallEdge']) {
            $RegKey = 'HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\Diagnostics'
            $RegName = 'Tls13AdditionalProcesses'
            if (-not (Test-Path $RegKey)) {
                New-Item -Path $RegKey -Force -ErrorAction Stop | Out-Null
            }
            $Properties = Get-ItemProperty -Path $RegKey -ErrorAction Stop
            $Property = $Properties.PSObject.Properties[$RegName]
            if ($null -eq $Property -or [string]::IsNullOrWhiteSpace([string]$Property.Value)) {
                New-ItemProperty -Path $RegKey -Name $RegName -Value 'EdgeTransport' -PropertyType String -Force -ErrorAction Stop | Out-Null
            }
            elseif ([string]$Property.Value -ne 'EdgeTransport') {
                Write-MyWarning "Cannot configure $RegName without overwriting existing process settings. Configure EdgeTransport manually."
                return
            }
            Write-MyOutput 'SMTP TLS 1.3 is configured for Edge Transport.'
        }
        else {
            $LocalServer = Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction Stop
            $ResolvedSources = @{}
            foreach ($Connector in @(Get-SendConnector -ErrorAction Stop)) {
                $Sources = @($Connector.SourceTransportServers)
                $MatchesLocal = $false
                $AllSourcesReady = $true
                foreach ($Source in $Sources) {
                    $SourceKey = [string]$Source
                    if (-not $ResolvedSources.ContainsKey($SourceKey)) {
                        $ResolvedSources[$SourceKey] = Get-ExchangeServer -Identity $Source -ErrorAction Stop
                    }
                    $SourceServer = $ResolvedSources[$SourceKey]
                    if ($SourceServer.Guid -eq $LocalServer.Guid) {
                        $MatchesLocal = $true
                    }
                    $SourceVersion = $null
                    $DisplayVersion = $SourceServer.AdminDisplayVersion
                    if (-not [version]::TryParse(('{0}.{1}.{2}.{3}' -f $DisplayVersion.Major, $DisplayVersion.Minor, $DisplayVersion.Build, $DisplayVersion.Revision), [ref]$SourceVersion) -or
                        $SourceVersion -lt [version]$EXSESETUPEXE_CU1) {
                        $AllSourcesReady = $false
                    }
                }
                if ($MatchesLocal) {
                    if ($Sources.Count -gt 1) {
                        Write-MyWarning ("Send connector {0} is shared by source servers: {1}" -f $Connector.Name, ($Sources -join ', '))
                    }
                    if (-not $Connector.FrontendProxyEnabled) {
                        if (-not $AllSourcesReady) {
                            Write-MyWarning ("Skipping frontend proxy for send connector {0}; all source servers must be on Exchange SE CU1 or later with a known version." -f $Connector.Name)
                            continue
                        }
                        Set-SendConnector -Identity $Connector.Identity -FrontendProxyEnabled $true -ErrorAction Stop
                        Write-MyOutput ("Enabled frontend proxy for send connector {0}; all source servers are Exchange SE CU1 or later." -f $Connector.Name)
                    }
                }
            }
        }
    }

    function Enable-EASVersionBlock {
        $Name = 'BlockOldEASProtocolVersions'
        $Section = 'BlockOldProtocolVersionsForEnterprise'
        $Parameters = @('Enabled=true', 'BlockedbyProtocolVersionsForEnterprise=20,21,25,120,121,140,141,160')
        $Overrides = @(Get-SettingOverride -ErrorAction Stop | Where-Object {
                $_.Name -eq $Name -or ($_.ComponentName -eq 'ActiveSync' -and $_.SectionName -eq $Section)
            })
        if ($Overrides.Count -gt 0) {
            $Equivalent = @($Overrides | Where-Object {
                    $CurrentParameters = @($_.Parameters | ForEach-Object { ($_ -replace '\s', '').ToLowerInvariant() } | Sort-Object)
                    $_.ComponentName -eq 'ActiveSync' -and $_.SectionName -eq $Section -and
                    -not $_.Server -and -not $_.MinVersion -and -not $_.MaxVersion -and
                    $CurrentParameters.Count -eq 2 -and
                    ($CurrentParameters -join '|') -eq (($Parameters | ForEach-Object { $_.ToLowerInvariant() } | Sort-Object) -join '|')
                })
            if ($Overrides.Count -ne 1 -or $Equivalent.Count -ne 1) {
                Write-MyWarning 'A conflicting ActiveSync version override exists; leaving it unchanged.'
                return
            }
            Write-MyOutput 'ActiveSync protocol version block already exists.'
        }
        else {
            New-SettingOverride -Name $Name -Component ActiveSync -Section $Section -Parameters $Parameters -Reason 'Block EAS protocol versions older than 16.1' -ErrorAction Stop | Out-Null
            Write-MyOutput 'Created the organization-wide ActiveSync protocol version block.'
        }
        Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh -ErrorAction Stop | Out-Null
        Restart-Service -Name W3SVC, WAS -Force -ErrorAction Stop
    }

    function Write-OlderVCRuntimes {
        $Paths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
        )
        $Found = $false
        foreach ($Path in $Paths) {
            if (Test-Path $Path) {
                foreach ($Package in @(Get-ItemProperty -Path (Join-Path $Path '*') -ErrorAction Stop | Where-Object {
                            $_.DisplayName -match '^Microsoft Visual C\+\+ (2012|2013).*Redistributable'
                        })) {
                    $Found = $true
                    Write-MyWarning ("Older runtime remains installed: {0} {1}. Remove only after checking other dependencies." -f $Package.DisplayName, $Package.DisplayVersion)
                }
            }
        }
        if (-not $Found) {
            Write-MyOutput 'No Visual C++ 2012 or 2013 Redistributables detected.'
        }
    }

    function Get-ObsoletePrerequisites {
        $Paths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
        )
        $Registrations = New-Object 'System.Collections.Generic.List[object]'
        foreach ($Path in $Paths) {
            if (-not (Test-Path -LiteralPath $Path -ErrorAction Stop)) {
                continue
            }
            foreach ($Package in @(Get-ItemProperty -Path (Join-Path $Path '*') -ErrorAction Stop)) {
                $Registrations.Add([pscustomobject]@{ Parent = $Path; Package = $Package })
            }
        }
        $UcmaInstallers = @($Registrations | Where-Object {
                $_.Package.PSChildName -eq 'UCMA4' -and
                $_.Package.DisplayName -match '^Microsoft Unified Communications Managed API 4\.0,? (Core )?Runtime( 64-bit)?$'
            })
        if ($UcmaInstallers.Count -gt 1) {
            throw 'Multiple UCMA4 installer registrations were found. Cannot safely remove UCMA automatically.'
        }
        $UcmaInstaller = if ($UcmaInstallers.Count -eq 1) { $UcmaInstallers[0] } else { $null }
        foreach ($Registration in $Registrations) {
            $Path = $Registration.Parent
            $Package = $Registration.Package
            $Name = [string]$Package.DisplayName
            $Order = switch -Regex ($Name) {
                '^Microsoft Unified Communications Managed API 4\.0,? (Core )?Runtime( 64-bit)?$' { 1; break }
                '^Microsoft Lync Server 2013, Bootstrapper Prerequisites Installer Package$' { 2; break }
                '^Microsoft Server Speech (Recognition Language\s*[-–]\s*TELE \(en-US\)|Text To Speech Voice \(en-US, Helen\))$' { 3; break }
                '^Microsoft Server Speech Platform VXML Runtime \(x64\)$' { 4; break }
                '^Microsoft Server Speech Platform Runtime \(x64\)$' { 5; break }
                '^Microsoft Visual C\+\+ (2012|2013) Redistributable \(x64\)( - .+)?$' { 6; break }
                default { 0 }
            }
            if (-not $Order) {
                continue
            }
            $ProductCode = [guid]::Empty
            if ($Package.Publisher -ne 'Microsoft Corporation') {
                throw "Cannot safely identify cleanup package ${Name}: publisher is missing or is not Microsoft Corporation. Check its registration under $Path. No cleanup packages were removed."
            }
            if ($Order -eq 1 -and $Package.PSChildName -eq 'UCMA4') {
                $ProgramFiles = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)
                $Executable = Join-Path $ProgramFiles 'Microsoft UCMA 4.0\Runtime\Uninstaller\Setup.exe'
                if ($Package.UninstallString -notmatch '^\s*"([^"]+)"\s+/uninstall\s*$' -or
                    [System.IO.Path]::GetFullPath($Matches[1]) -ine [System.IO.Path]::GetFullPath($Executable)) {
                    throw 'UCMA 4.0 Runtime uninstaller registration does not match the expected executable. Remove it manually.'
                }
                if (-not (Test-Path -LiteralPath $Executable -PathType Leaf -ErrorAction Stop)) {
                    throw 'UCMA 4.0 Runtime uninstaller was not found. Remove it manually.'
                }
                $File = Get-Item -LiteralPath $Executable -ErrorAction Stop
                $Signature = Get-AuthenticodeSignature -LiteralPath $Executable -ErrorAction Stop
                if ($File.VersionInfo.ProductName -ne 'Microsoft Lync Server 2013' -or
                    $File.VersionInfo.OriginalFilename -ne 'Setup.exe' -or
                    $Signature.Status -ne 'Valid' -or
                    $Signature.SignerCertificate.Subject -notmatch '(^|,\s*)CN=Microsoft Corporation(,|$)') {
                    throw 'UCMA 4.0 Runtime uninstaller could not be verified. Remove it manually.'
                }
                $RegistryPaths = @((Join-Path $Path 'UCMA4'))
                foreach ($Root in $Paths) {
                    foreach ($Code in @('{41D635FE-4F9D-47F7-8230-9B29D6D42D31}', '{ED98ABF5-B6BF-47ED-92AB-1CDCAB964447}', '{A41CBE7D-949C-41DD-9869-ABBD99D753DA}')) {
                        $RegistryPaths += Join-Path $Root $Code
                    }
                }
                [pscustomobject]@{
                    Name          = $Name
                    ProductCode   = $null
                    RegistryPath  = Join-Path $Path 'UCMA4'
                    RegistryPaths = $RegistryPaths
                    Executable    = $Executable
                    Order         = $Order
                    UcmaInstaller = $true
                }
                continue
            }
            if ($Package.PSChildName -notmatch '^\{[0-9a-fA-F-]{36}\}$' -or
                -not [guid]::TryParse($Package.PSChildName, [ref]$ProductCode) -or $ProductCode -eq [guid]::Empty) {
                throw "Cannot safely identify cleanup package ${Name}: its registry key is not a valid MSI product code. Check its registration under $Path. No cleanup packages were removed."
            }
            $ProductCode = $ProductCode.ToString('B').ToUpperInvariant()
            $RegistryPath = Join-Path $Path $ProductCode
            if ($Order -eq 1 -and $UcmaInstaller -and
                $ProductCode -in @('{41D635FE-4F9D-47F7-8230-9B29D6D42D31}', '{ED98ABF5-B6BF-47ED-92AB-1CDCAB964447}')) {
                if ($Package.WindowsInstaller -ne 1) {
                    throw "Cleanup package $Name is not registered as a Windows Installer product. Remove it manually."
                }
                continue
            }
            if ($Order -eq 1 -and $ProductCode -eq '{41D635FE-4F9D-47F7-8230-9B29D6D42D31}') {
                throw 'UCMA 4.0 Runtime uninstaller registration is missing. Repair or remove UCMA manually.'
            }
            if ($Order -eq 6) {
                $Executable = Join-Path (Join-Path (Join-Path $env:ProgramData 'Package Cache') $ProductCode) 'vcredist_x64.exe'
                if (-not (Test-Path -LiteralPath $Executable -PathType Leaf -ErrorAction Stop)) {
                    throw "Cached uninstaller for $Name was not found. Remove it manually."
                }
                $File = Get-Item -LiteralPath $Executable -ErrorAction Stop
                $Signature = Get-AuthenticodeSignature -LiteralPath $Executable -ErrorAction Stop
                if ($File.VersionInfo.ProductName -ne $Name -or $File.VersionInfo.OriginalFilename -ne 'vcredist_x64.exe' -or
                    $Signature.Status -ne 'Valid' -or
                    $Signature.SignerCertificate.Subject -notmatch '(^|,\s*)CN=Microsoft Corporation(,|$)') {
                    throw "Cached uninstaller for $Name could not be verified. Remove it manually."
                }
            }
            else {
                if ($Package.WindowsInstaller -ne 1) {
                    throw "Cleanup package $Name is not registered as a Windows Installer product. Remove it manually."
                }
                $Executable = Join-Path (Join-Path $env:SystemRoot 'System32') 'msiexec.exe'
            }
            [pscustomobject]@{
                Name         = $Name
                ProductCode  = $ProductCode
                RegistryPath = $RegistryPath
                Executable   = $Executable
                Order        = $Order
            }
        }
    }

    function Remove-ObsoletePrerequisites {
        if ($State['PendingCleanupPackages']) {
            Confirm-ObsoletePrerequisiteRemoval
            Save-State $State
        }
        $Packages = @(Get-ObsoletePrerequisites | Sort-Object Order)
        if ($Packages.Count -eq 0) {
            Write-MyOutput 'No obsolete Exchange prerequisites detected.'
            return
        }
        foreach ($Package in $Packages) {
            Write-MyOutput "Removing obsolete prerequisite: $($Package.Name)"
            $Arguments = if ($Package.UcmaInstaller) {
                @('/uninstall', '/quiet', '/norestart')
            }
            elseif ($Package.Order -eq 6) {
                @('/uninstall', '/quiet', '/norestart')
            }
            else {
                @('/x', $Package.ProductCode, '/quiet', '/norestart')
            }
            $Result = Invoke-Process (Split-Path $Package.Executable -Parent) (Split-Path $Package.Executable -Leaf) $Arguments
            $RegistryPaths = if ($Package.UcmaInstaller) { $Package.RegistryPaths } else { @($Package.RegistryPath) }
            if ($Result -eq 3010) {
                $State['PendingCleanupPackages'] = @($State['PendingCleanupPackages'] | Where-Object { $_ }) + @($RegistryPaths)
                Save-State $State
                Write-MyOutput "Removal of $($Package.Name) requires a reboot."
            }
            elseif ($Result -ne 0) {
                throw "Removal of $($Package.Name) failed with exit code $Result."
            }
            else {
                foreach ($RegistryPath in $RegistryPaths) {
                    if (Test-Path -LiteralPath $RegistryPath -ErrorAction Stop) {
                        throw "Removal of $($Package.Name) did not remove its registration: $RegistryPath"
                    }
                }
            }
        }
    }

    function Confirm-ObsoletePrerequisiteRemoval {
        foreach ($Path in @($State['PendingCleanupPackages'] | Where-Object { $_ })) {
            if ($Path -notmatch '^HKLM:\\SOFTWARE\\(WOW6432Node\\)?Microsoft\\Windows\\CurrentVersion\\Uninstall\\(\{[0-9A-Fa-f-]{36}\}|UCMA4)$') {
                throw 'Invalid pending prerequisite cleanup state.'
            }
            if (Test-Path -LiteralPath $Path -ErrorAction Stop) {
                throw "Prerequisite removal is incomplete after reboot: $Path"
            }
        }
        $null = $State.Remove('PendingCleanupPackages')
    }

    function Get-LatestExchangeSecurityUpdate ([version]$Version) {
        if ($Version.Major -ne 15 -or $Version.Minor -ne 2) {
            return
        }
        switch ($Version.Build) {
            2956 {
                return [pscustomobject]@{
                    Name     = 'Exchange SE CU1 December 2026 SU'
                    Version  = [version]'15.2.2956.6'
                    FileName = 'ExchangeSubscriptionEdition-KB5133456-x64-en.exe'
                    Url      = 'https://download.microsoft.com/download/a492c8c1-6950-40a7-a2cc-304d046611c8/ExchangeSubscriptionEdition-KB5133456-x64-en.exe'
                    KB       = 'KB5133456'
                }
            }
            2562 {
                return [pscustomobject]@{
                    Name     = 'Exchange SE RTM December 2026 SU'
                    Version  = [version]'15.2.2562.58'
                    FileName = 'ExchangeSubscriptionEdition-KB5133455-x64-en.exe'
                    Url      = 'https://download.microsoft.com/download/14a7556c-526f-432a-aba1-6defc3f0b63f/ExchangeSubscriptionEdition-KB5133455-x64-en.exe'
                    KB       = 'KB5133455'
                }
            }
            1748 {
                return [pscustomobject]@{
                    Name     = 'Exchange 2019 CU15 SU12'
                    Version  = [version]'15.2.1748.55'
                    FileName = 'Exchange2019-KB5128896-x64-en.exe'
                    Url      = $null
                    KB       = 'KB5128896'
                }
            }
            1544 {
                return [pscustomobject]@{
                    Name     = 'Exchange 2019 CU14 SU15'
                    Version  = [version]'15.2.1544.50'
                    FileName = 'Exchange2019-KB5128897-x64-en.exe'
                    Url      = $null
                    KB       = 'KB5128897'
                }
            }
            1258 {
                return [pscustomobject]@{
                    Name     = 'Exchange 2019 CU13 SU7 V2'
                    Version  = [version]'15.2.1258.39'
                    FileName = 'Exchange2019-KB5049233-x64-en.exe'
                    Url      = 'https://download.microsoft.com/download/4/e/5/4e5cbbcc-5894-457d-88c4-c0b2ff7f208f/Exchange2019-KB5049233-x64-en.exe'
                    KB       = 'KB5049233'
                }
            }
        }
    }

    function Expand-ExchangeSecurityUpdate ([string]$PackagePath, [string]$PatchPath) {
        $Signature = Get-AuthenticodeSignature -LiteralPath $PackagePath -ErrorAction Stop
        if ($Signature.Status -ne 'Valid' -or
            $Signature.SignerCertificate.Subject -notmatch '(^|,\s*)CN=Microsoft Corporation(,|$)') {
            throw "Exchange security update installer signature is not valid or not Microsoft-signed: $PackagePath"
        }

        $Assembly = [System.Reflection.Assembly]::ReflectionOnlyLoadFrom($PackagePath)
        if ([System.IO.Path]::GetFullPath($Assembly.Location) -ine [System.IO.Path]::GetFullPath($PackagePath)) {
            throw "A different Exchange security update installer is already loaded: $($Assembly.Location)"
        }
        $ResourceName = 'Microsoft.Exchange.SecurityPatch.ExeGenerator.Resources.ExchangeServer.msp'
        $Resource = $Assembly.GetManifestResourceStream($ResourceName)
        if (-not $Resource) {
            throw "Exchange security update installer does not contain the expected patch: $PackagePath"
        }
        try {
            $Patch = [System.IO.File]::Open($PatchPath, [System.IO.FileMode]::Truncate, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
            try {
                $Resource.CopyTo($Patch)
            }
            finally {
                $Patch.Dispose()
            }
        }
        finally {
            $Resource.Dispose()
        }

        $Signature = Get-AuthenticodeSignature -LiteralPath $PatchPath -ErrorAction Stop
        if ($Signature.Status -ne 'Valid' -or
            $Signature.SignerCertificate.Subject -notmatch '(^|,\s*)CN=Microsoft Corporation(,|$)') {
            throw "Extracted Exchange security update patch signature is not valid or not Microsoft-signed: $PatchPath"
        }
    }

    function Install-LatestExchangeSecurityUpdate ([version]$Version) {
        $Update = Get-LatestExchangeSecurityUpdate $Version
        if (-not $Update) {
            Write-MyWarning "No current security update is configured for Exchange build $Version."
            return
        }
        if ($Version -ge $Update.Version) {
            Write-MyOutput "$($Update.Name) or a later update is already installed."
            return
        }
        $PackagePath = Join-Path $State['InstallPath'] $Update.FileName
        if (-not (Test-Path $PackagePath -PathType Leaf)) {
            if (-not $Update.Url) {
                Write-MyWarning ("Latest security update for {0} ({1}) was not found in {2} and is not available from public sources." -f $Update.Name, $Update.KB, $State['InstallPath'])
                return
            }
            Import-Module BITSTransfer -ErrorAction Stop
            Write-MyOutput "Downloading $($Update.Name)."
            Start-BitsTransfer -Source $Update.Url -Destination $PackagePath -ErrorAction Stop
        }
        $ExchangePath = (Get-ItemProperty -Path $EXCHANGEINSTALLKEY -Name MsiInstallPath -ErrorAction Stop).MsiInstallPath
        $LogDirectory = Join-Path $ExchangePath 'Logging\Update\msi'
        New-Item -Path $LogDirectory -ItemType Directory -Force -ErrorAction Stop | Out-Null
        $LogPath = Join-Path $LogDirectory ('ExchangeUpdate_{0}_{1}.log' -f (Get-Date -Format 'yyyy-MM-dd-HHmmss'), [guid]::NewGuid())
        $PatchName = 'ExchangeSecurityUpdate-{0}.msp' -f [guid]::NewGuid()
        $PatchDirectory = [System.IO.Path]::GetTempPath()
        $PatchPath = Join-Path $PatchDirectory $PatchName
        $Patch = [System.IO.File]::Open($PatchPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        $Patch.Dispose()
        try {
            Write-MyOutput "Extracting $($Update.Name)."
            Expand-ExchangeSecurityUpdate $PackagePath $PatchPath
            $Result = Invoke-Process $PatchDirectory $PatchName @('/passive', '/norestart', '/l*vx', ('"{0}"' -f $LogPath))
            if ($Result -notin @(0, 3010)) {
                throw "$($Update.Name) installation failed with exit code $Result."
            }
        }
        finally {
            [System.IO.File]::Delete($PatchPath)
        }
        $State['PendingSecurityUpdateVersion'] = $Update.Version.ToString()
        Write-MyOutput "$($Update.Name) installer completed. Its version will be verified after reboot."
    }

    function Enable-CBC {
        # https://support.microsoft.com/en-us/topic/enable-support-for-aes256-cbc-encrypted-content-in-exchange-server-august-2023-su-add63652-ee17-4428-8928-ddc45339f99e
        Write-MyVerbose 'Enabling AES256-CBC mode of encryption support'

        $Override = Get-SettingOverride | Where-Object { ($_.SectionName -eq "EnableEncryptionAlgorithmCBC") -and ($_.Parameters -eq "Enabled=True") }
        if ( $Override) {
            Write-MyVerbose ('Configuration for CBC already configured')
        }
        else {
            New-SettingOverride -Name "EnableEncryptionAlgorithmCBC" -Parameters @("Enabled=True") -Component Encryption -Reason "Enable CBC encryption" -Section EnableEncryptionAlgorithmCBC
            Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh
            Restart-Service -Name W3SVC, WAS -Force
        }
    }

    function Enable-AMSI {
        param(
            [string[]]$ConfigParam = @("EnabledEcp=True", "EnabledEws=True", "EnabledOwa=True", "EnabledPowerShell=True")
        )
        # https://learn.microsoft.com/en-us/exchange/antispam-and-antimalware/amsi-integration-with-exchange?view=exchserver-2019#enable-exchange-server-amsi-body-scanning
        Write-MyVerbose 'Enabling AMSI body scanning for OWA, ECP, EWS and PowerShell'

        $Override = Get-SettingOverride | Where-Object { $_.Name -eq "EnableAMSIBodyScan" }
        if ( $Override) {
            Write-MyVerbose ('Configuration for AMSI body scanning already configured')
        }
        else {
            New-SettingOverride -Name "EnableAMSIBodyScan" -Component Cafe -Section AmsiRequestBodyScanning -Parameters $ConfigParam -Reason "Enabling AMSI body Scan" -Force
            Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh
            Restart-Service -Name W3SVC, WAS -Force
        }
    }

    function Set-TLSSettings {

        param(
            [switch]$EnableTLS12,
            [switch]$EnableTLS13,
            [switch]$DisableTLS10,
            [switch]$DisableTLS11
        )

        if ($PSBoundParameters.ContainsKey('EnableTLS12')) {
            if ( $EnableTLS12) {

                # configure the .NET Framework 4.x Schannel inheritance
                Set-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" -Name "SchUseStrongCrypto" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" -Name "SchUseStrongCrypto" -Value 1 -Type DWord

                # Enable TLS 1.2 for client and server connections
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.2" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client" -Name "Enabled" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Server" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Server" -Name "Enabled" -Value 1 -Type DWord
            }
            else {

                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.2" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client" -Name "Enabled" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Server" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Server" -Name "Enabled" -Value 0 -Type DWord
            }

        }
        if ($PSBoundParameters.ContainsKey('EnableTLS13')) {
            if ( [System.Version]$FullOSVersion -ge [System.Version]$WS2022_PREFULL -and [System.Version]$State['ExSetupVersion'] -ge [System.Version]$EX2019SETUPEXE_CU15) {
                if ( $EnableTLS13) {

                    # configure the .NET Framework 4.x Schannel inheritance
                    Set-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" -Name "SchUseStrongCrypto" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" -Name "SchUseStrongCrypto" -Value 1 -Type DWord

                    # Enable TLS 1.3 for client and server connections
                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.3" -ErrorAction SilentlyContinue
                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3" -Name "Client" -ErrorAction SilentlyContinue
                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3" -Name "Server" -ErrorAction SilentlyContinue
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Client" -Name "DisabledByDefault" -Value 0 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Client" -Name "Enabled" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Server" -Name "DisabledByDefault" -Value 0 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Server" -Name "Enabled" -Value 1 -Type DWord

                    # Configure the TLS 1.3 cipher suites
                    Enable-TlsCipherSuite -Name TLS_AES_256_GCM_SHA384 -Position 0
                    Enable-TlsCipherSuite -Name TLS_AES_128_GCM_SHA256 -Position 1
                }
                else {

                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.3" -ErrorAction SilentlyContinue
                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3" -Name "Client" -ErrorAction SilentlyContinue
                    New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3" -Name "Server" -ErrorAction SilentlyContinue
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Client" -Name "DisabledByDefault" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Client" -Name "Enabled" -Value 0 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Server" -Name "DisabledByDefault" -Value 1 -Type DWord
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.3\Server" -Name "Enabled" -Value 0 -Type DWord

                    Disable-TlsCipherSuite -Name TLS_AES_256_GCM_SHA384 -ErrorAction SilentlyContinue
                    Disable-TlsCipherSuite -Name TLS_AES_128_GCM_SHA256 -ErrorAction SilentlyContinue
                }
            }
            else {
                Write-MyWarning 'TLS13 configuration not supported for this OS or Exchange version'
            }

        }
        if ($PSBoundParameters.ContainsKey('DisableTLS10')) {
            if ( $DisableTLS10) {
                Write-MyVerbose 'Disabling TLS 1.0'
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.0" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Client" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Client" -Name "Enabled" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Server" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Server" -Name "Enabled" -Value 0 -Type DWord
            }
            else {
                Write-MyVerbose 'Enabling TLS 1.0'
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.0" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Client" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Client" -Name "Enabled" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Server" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.0\Server" -Name "Enabled" -Value 1 -Type DWord
            }

        }
        if ($PSBoundParameters.ContainsKey('DisableTLS11')) {
            if ( $DisableTLS11) {
                Write-MyVerbose 'Disabling TLS 1.1'
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.1" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Client" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Client" -Name "Enabled" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Server" -Name "DisabledByDefault" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Server" -Name "Enabled" -Value 0 -Type DWord
            }
            else {
                Write-MyVerbose 'Enabling TLS 1.1'
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols" -Name "TLS 1.1" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1" -Name "Client" -ErrorAction SilentlyContinue
                New-Item -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1" -Name "Server" -ErrorAction SilentlyContinue
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Client" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Client" -Name "Enabled" -Value 1 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Server" -Name "DisabledByDefault" -Value 0 -Type DWord
                Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.1\Server" -Name "Enabled" -Value 1 -Type DWord
            }
        }
    }

    function Disable-CredentialGuard {
        Write-MyVerbose 'Disabling Credential Guard'
        $LsaKey = 'HKLM:\SYSTEM\CurrentControlSet\Control\Lsa'
        if ( -not (Test-Path $LsaKey -ErrorAction SilentlyContinue)) {
            New-Item -Path (Split-Path $LsaKey -Parent) -Name (Split-Path $LsaKey -Leaf) -Force -ErrorAction SilentlyContinue | Out-Null
        }
        New-ItemProperty -Path $LsaKey -Name 'LsaCfgFlags' -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null

        $DeviceGuardKey = 'HKLM:\SYSTEM\CurrentControlSet\Control\DeviceGuard'
        if ( -not (Test-Path $DeviceGuardKey -ErrorAction SilentlyContinue)) {
            New-Item -Path (Split-Path $DeviceGuardKey -Parent) -Name (Split-Path $DeviceGuardKey -Leaf) -Force -ErrorAction SilentlyContinue | Out-Null
        }
        New-ItemProperty -Path $DeviceGuardKey -Name 'EnableVirtualizationBasedSecurity' -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
    }

    function Disable-InsecureRenegotiation {
        Write-MyVerbose 'Disabling insecure TLS renegotiation'
        $SchannelKey = 'HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL'
        New-ItemProperty -Path $SchannelKey -Name 'AllowInsecureRenegoClients' -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
        New-ItemProperty -Path $SchannelKey -Name 'AllowInsecureRenegoServers' -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
    }

    function Disable-WeakCiphers {
        # Note: Can't use regular New-Item as registry path contains '/' (always interpreted as path splitter)
        Write-MyVerbose 'Disabling weak SCHANNEL ciphers'
        $CipherKeys = @('NULL', 'DES 56/56', 'RC4 40/128', 'RC4 56/128', 'RC4 64/128', 'RC4 128/128', 'Triple DES 168')
        $RegKey = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Ciphers'
        $RegName = 'Enabled'
        foreach ( $CipherKey in $CipherKeys) {
            $RegHandle = (Get-Item 'HKLM:\').OpenSubKey( $RegKey, $true)
            $RegHandle.CreateSubKey( $CipherKey) | Out-Null
            $RegHandle.Close()
            Write-MyVerbose "Disabling cipher $CipherKey"
            New-ItemProperty -Path (Join-Path (Join-Path 'HKLM:\' $RegKey) $CipherKey) -Name $RegName -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }

    function Disable-WeakHashAlgorithms {
        Write-MyVerbose 'Disabling weak SCHANNEL hash algorithms'
        $HashKeys = @('MD5', 'SHA')
        $RegBase = 'HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Hashes'
        $RegName = 'Enabled'
        foreach ( $HashKey in $HashKeys) {
            $RegPath = Join-Path $RegBase $HashKey
            if ( -not (Test-Path $RegPath -ErrorAction SilentlyContinue)) {
                New-Item -Path $RegBase -Name $HashKey -Force -ErrorAction SilentlyContinue | Out-Null
            }
            Write-MyVerbose "Disabling hash algorithm $HashKey"
            New-ItemProperty -Path $RegPath -Name $RegName -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }

    function Disable-NonForwardSecretKeyExchange {
        Write-MyVerbose 'Disabling non-forward-secret key exchange (PKCS/static RSA)'
        $RegBase = 'HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\KeyExchangeAlgorithms'
        $RegPath = Join-Path $RegBase 'PKCS'
        if ( -not (Test-Path $RegPath -ErrorAction SilentlyContinue)) {
            New-Item -Path $RegBase -Name 'PKCS' -Force -ErrorAction SilentlyContinue | Out-Null
        }
        New-ItemProperty -Path $RegPath -Name 'Enabled' -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue | Out-Null
    }

    function Enable-WindowsDefenderExclusions {
        # Based on https://github.com/microsoft/CSS-Exchange/blob/main/Shared/Get-ExchAVExclusions.ps1
        if (-not (Get-Command -Name Add-MpPreference -ErrorAction SilentlyContinue)) {
            Write-MyVerbose 'Windows Defender not installed'
            return
        }
        if (-not (Get-Command -Name Get-MpComputerStatus -ErrorAction SilentlyContinue)) {
            throw 'Cannot determine Windows Defender status; Get-MpComputerStatus is unavailable.'
        }
        $DefenderStatus = Get-MpComputerStatus -ErrorAction Stop
        if ($null -eq $DefenderStatus) {
            throw 'Cannot determine Windows Defender status.'
        }
        if (-not $DefenderStatus.AntivirusEnabled) {
            Write-MyWarning 'Windows Defender is disabled. Exclusions will apply when it is enabled.'
        }
        elseif (-not $DefenderStatus.RealTimeProtectionEnabled) {
            Write-MyWarning 'Windows Defender real-time protection is disabled. Exclusions will apply when it is enabled.'
        }

        $Setup = Get-ItemProperty -Path $EXCHANGEINSTALLKEY -ErrorAction Stop
        $InstallFolder = $Setup.MsiInstallPath
        if ([string]::IsNullOrWhiteSpace($InstallFolder) -or -not (Test-Path -LiteralPath $InstallFolder -PathType Container)) {
            throw 'Cannot find the installed Exchange directory for Windows Defender exclusions.'
        }
        if ($Setup.MsiProductMajor -ne 15 -or $Setup.MsiProductMinor -ne 2) {
            throw 'Windows Defender exclusions require Exchange 2019 or Exchange SE.'
        }

        Write-MyVerbose 'WindowsDefender: Discovering local Exchange roles (Get-ExchangeServer)'
        $Server = Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction Stop
        if ($null -eq $Server) {
            throw 'Cannot determine the local Exchange server roles for Windows Defender exclusions.'
        }
        $Locations = New-Object 'System.Collections.Generic.List[string]'
        $Processes = New-Object 'System.Collections.Generic.List[string]'
        $Extensions = New-Object 'System.Collections.Generic.List[string]'

        function Add-ConfiguredExclusionPaths($Settings, [string[]]$Properties) {
            foreach ($Entry in @($Settings | Select-Object -Property $Properties)) {
                foreach ($Property in $Entry.PSObject.Properties) {
                    $Value = $Property.Value
                    $Path = if ($Value -is [string]) { $Value } else { $Value.PathName }
                    if (-not [string]::IsNullOrWhiteSpace($Path)) {
                        $Locations.Add([Environment]::ExpandEnvironmentVariables($Path))
                    }
                }
            }
        }

        if ($Server.IsMailboxServer) {
            Write-MyVerbose 'WindowsDefender: Discovering DAG membership (Get-DatabaseAvailabilityGroup)'
            foreach ($Dag in @(Get-DatabaseAvailabilityGroup -ErrorAction Stop | Where-Object { $_.Servers.Name -contains $env:COMPUTERNAME })) {
                $Locations.Add((Join-Path $env:SystemRoot 'Cluster'))
                Write-MyWarning ("Add the DAG witness directory {0} to antivirus exclusions on {1}." -f $Dag.WitnessDirectory.PathName, $Dag.WitnessServer.Fqdn)
            }
            foreach ($Path in @('ClientAccess\OAB', 'FIP-FS', 'GroupMetrics', 'Logging')) {
                $Locations.Add((Join-Path $InstallFolder $Path))
            }
            Write-MyVerbose 'WindowsDefender: Discovering Mailbox server paths (Get-MailboxServer)'
            Add-ConfiguredExclusionPaths (Get-MailboxServer -Identity $env:COMPUTERNAME -ErrorAction Stop) @(
                'CalendarRepairLogPath', 'LogPathForManagedFolders', 'DataPath', 'MigrationLogFilePath',
                'TransportSyncLogFilePath', 'TransportSyncMailboxHealthLogFilePath'
            )
            Write-MyVerbose 'WindowsDefender: Discovering database paths (Get-MailboxDatabase)'
            foreach ($Database in @(Get-MailboxDatabase -Server $env:COMPUTERNAME -ErrorAction Stop)) {
                $Locations.Add((Split-Path -Path ([string]$Database.EdbFilePath) -Parent))
                Add-ConfiguredExclusionPaths $Database @('TemporaryDataFolderPath', 'LogFolderPath')
            }
            Write-MyVerbose 'WindowsDefender: Discovering Mailbox transport paths (Get-MailboxTransportService)'
            Add-ConfiguredExclusionPaths (Get-MailboxTransportService -Identity $env:COMPUTERNAME -ErrorAction Stop) @(
                'ConnectivityLogPath', 'ReceiveProtocolLogPath', 'SendProtocolLogPath', 'MailboxSubmissionAgentLogPath',
                'MailboxDeliveryAgentLogPath', 'DnsLogPath', 'RoutingTableLogPath', 'SyncDeliveryLogPath',
                'MailboxDeliveryHttpDeliveryLogPath', 'MailboxDeliveryThrottlingLogPath', 'AgentGrayExceptionLogPath', 'PipelineTracingPath'
            )
            $Locations.Add((Join-Path $env:SystemRoot 'Temp\OICE_????????-????-????-????-????????????'))
            $Locations.Add((Join-Path $env:SystemRoot 'Temp\OICE_????????-????-????-????-????????????.?'))
            foreach ($Path in @(
                    'Bin\ComplianceAuditService.exe', 'Bin\Microsoft.Exchange.Directory.TopologyService.exe',
                    'Bin\Microsoft.Exchange.EdgeSyncSvc.exe', 'Bin\Microsoft.Exchange.Notifications.Broker.exe',
                    'Bin\Microsoft.Exchange.RPCClientAccess.Service.exe', 'Bin\Microsoft.Exchange.Search.Service.exe',
                    'Bin\Microsoft.Exchange.Store.Service.exe', 'Bin\Microsoft.Exchange.Store.Worker.exe',
                    'Bin\MSExchangeCompliance.exe', 'Bin\MSExchangeDagMgmt.exe', 'Bin\MSExchangeDelivery.exe',
                    'Bin\MSExchangeFrontendTransport.exe', 'Bin\MSExchangeMailboxAssistants.exe', 'Bin\MSExchangeMailboxReplication.exe',
                    'Bin\MSExchangeRepl.exe', 'Bin\MSExchangeSubmission.exe', 'Bin\MSExchangeThrottling.exe', 'Bin\OleConverter.exe',
                    'Bin\wsbexchange.exe', 'FIP-FS\Bin\fms.exe', 'FIP-FS\Bin\ScanEngineTest.exe',
                    'FIP-FS\Bin\ScanningProcess.exe', 'FIP-FS\Bin\UpdateService.exe',
                    'Bin\Search\Ceres\HostController\HostControllerService.exe', 'Bin\Search\Ceres\Runtime\1.0\Noderunner.exe',
                    'Bin\Search\Ceres\ParserServer\ParserServer.exe', 'FrontEnd\PopImap\Microsoft.Exchange.Imap4.exe',
                    'FrontEnd\PopImap\Microsoft.Exchange.Pop3.exe', 'ClientAccess\PopImap\Microsoft.Exchange.Imap4service.exe',
                    'ClientAccess\PopImap\Microsoft.Exchange.Pop3service.exe'
                )) {
                $Processes.Add((Join-Path $InstallFolder $Path))
            }
            $Processes.Add((Join-Path $env:SystemRoot 'System32\inetsrv\inetinfo.exe'))
            $Processes.Add((Join-Path $env:SystemRoot 'System32\inetsrv\w3wp.exe'))
            foreach ($Extension in @('dsc', 'txt', 'lzx')) {
                $Extensions.Add($Extension)
            }
        }
        if ($Server.IsClientAccessServer) {
            Write-MyVerbose 'WindowsDefender: Discovering frontend transport paths (Get-FrontEndTransportService)'
            Add-ConfiguredExclusionPaths (Get-FrontEndTransportService -Identity $env:COMPUTERNAME -ErrorAction Stop) @(
                'ConnectivityLogPath', 'ReceiveProtocolLogPath', 'SendProtocolLogPath', 'AgentLogPath', 'DnsLogPath',
                'ResourceLogPath', 'AttributionLogPath', 'RoutingTableLogPath', 'ProxyDestinationsLogPath', 'TopInboundIpSourcesLogPath'
            )
            $Locations.Add((Join-Path $env:SystemDrive 'inetpub\temp\IIS Temporary Compressed Files'))
            Write-MyVerbose 'WindowsDefender: Discovering POP log paths (Get-PopSettings)'
            Add-ConfiguredExclusionPaths (Get-PopSettings -Server $env:COMPUTERNAME -ErrorAction Stop) @('LogFileLocation')
            Write-MyVerbose 'WindowsDefender: Discovering IMAP log paths (Get-ImapSettings)'
            Add-ConfiguredExclusionPaths (Get-ImapSettings -Server $env:COMPUTERNAME -ErrorAction Stop) @('LogFileLocation')
        }
        if ($Server.IsEdgeServer) {
            foreach ($Path in @('TransportRoles\Data\Adam', 'TransportRoles\Data\IpFilter')) {
                $Locations.Add((Join-Path $InstallFolder $Path))
            }
            $Processes.Add((Join-Path $env:SystemRoot 'System32\Dsamain.exe'))
            $Processes.Add((Join-Path $InstallFolder 'Bin\Microsoft.Exchange.EdgeCredentialSvc.exe'))
        }
        if ($Server.IsEdgeServer -or $Server.IsHubTransportServer) {
            foreach ($Path in @(
                    'TransportRoles\Data\Queue', 'TransportRoles\Data\SenderReputation',
                    'TransportRoles\Data\Temp', 'TransportRoles\Logs', 'Working\OleConverter'
                )) {
                $Locations.Add((Join-Path $InstallFolder $Path))
            }
            Write-MyVerbose 'WindowsDefender: Discovering transport paths (Get-TransportService)'
            Add-ConfiguredExclusionPaths (Get-TransportService -Identity $env:COMPUTERNAME -ErrorAction Stop) @(
                'ConnectivityLogPath', 'MessageTrackingLogPath', 'IrmLogPath', 'ActiveUserStatisticsLogPath', 'ServerStatisticsLogPath',
                'ReceiveProtocolLogPath', 'RoutingTableLogPath', 'SendProtocolLogPath', 'QueueLogPath', 'LatencyLogPath',
                'GeneralLogPath', 'WlmLogPath', 'AgentLogPath', 'FlowControlLogPath', 'ProcessingSchedulerLogPath', 'ResourceLogPath',
                'DnsLogPath', 'JournalLogPath', 'TransportMaintenanceLogPath', 'RequestBrokerLogPath', 'StorageRESTLogPath',
                'AgentGrayExceptionLogPath', 'TransportHttpLogPath', 'PipelineTracingPath', 'PickupDirectoryPath', 'ReplayDirectoryPath',
                'RootDropDirectoryPath'
            )
            [xml]$TransportConfig = Get-Content -LiteralPath (Join-Path $InstallFolder 'Bin\EdgeTransport.exe.config') -Raw -ErrorAction Stop
            foreach ($Name in @('QueueDatabasePath', 'QueueDatabaseLoggingPath')) {
                $QueuePath = @($TransportConfig.configuration.appSettings.add | Where-Object { $_.key -eq $Name })
                if ($QueuePath.Count -ne 1 -or [string]::IsNullOrWhiteSpace($QueuePath[0].value)) {
                    throw "Cannot determine $Name from EdgeTransport.exe.config."
                }
                $Locations.Add([Environment]::ExpandEnvironmentVariables($QueuePath[0].value))
            }
        }
        if ($Server.IsEdgeServer -or $Server.IsMailboxServer) {
            foreach ($Path in @(
                    'Bin\EdgeTransport.exe', 'Bin\Microsoft.Exchange.AntispamUpdateSvc.exe',
                    'TransportRoles\agents\Hygiene\Microsoft.Exchange.ContentFilter.Wrapper.exe',
                    'Bin\Microsoft.Exchange.Diagnostics.Service.exe', 'Bin\Microsoft.Exchange.ProtectedServiceHost.exe',
                    'Bin\Microsoft.Exchange.Servicehost.exe', 'Bin\MSExchangeHMHost.exe', 'Bin\MSExchangeHMWorker.exe',
                    'Bin\MSExchangeTransport.exe', 'Bin\MSExchangeTransportLogSearch.exe'
                )) {
                $Processes.Add((Join-Path $InstallFolder $Path))
            }
            foreach ($Extension in @('config', 'chk', 'edb', 'jfm', 'jrs', 'jsl', 'log', 'que')) {
                $Extensions.Add($Extension)
            }
        }

        Write-MyOutput 'Configuring Windows Defender folder exclusions'
        foreach ($Location in @($Locations | Sort-Object -Unique)) {
            Write-MyVerbose "WindowsDefender: Excluding location $Location"
            Add-MpPreference -ExclusionPath $Location -ErrorAction Stop
        }
        Write-MyOutput 'Configuring Windows Defender extension exclusions'
        foreach ($Extension in $Extensions) {
            Write-MyVerbose "WindowsDefender: Excluding extension $Extension"
            Add-MpPreference -ExclusionExtension $Extension -ErrorAction Stop
        }
        Write-MyOutput 'Configuring Windows Defender process exclusions'
        foreach ($Process in $Processes) {
            Write-MyVerbose "WindowsDefender: Excluding process $Process"
            Add-MpPreference -ExclusionPath $Process -ErrorAction Stop
            Add-MpPreference -ExclusionProcess $Process -ErrorAction Stop
        }
    }

    # Return location of mounted drive if ISO specified
    function Resolve-SourcePath {
        param (
            [String]$SourceImage
        )
        $disk = Get-DiskImage -ImagePath $SourceImage -ErrorAction SilentlyContinue
        if ( $disk) {
            if ( $disk.Attached) {
                $vol = $disk | Get-Volume -ErrorAction SilentlyContinue
                if ( $vol) {
                    $Drive = $vol.DriveLetter
                }
                else {
                    Write-Verbose ('{0} already attached but no drive letter - will mount again' -f $SourceImage)
                    $Drive = (Mount-DiskImage -ImagePath $SourceImage -PassThru | Get-Volume).DriveLetter
                }
            }
            else {
                $Drive = (Mount-DiskImage -ImagePath $SourceImage -PassThru | Get-Volume).DriveLetter
            }
            $SourcePath = '{0}:\' -f $Drive
            Write-Verbose ('Mounted {0} on drive {1}' -f $SourceImage, $SourcePath)
            return $SourcePath
        }
        else {
            return $null
        }
    }

    function Get-VCRuntime {
        param (
            [String]$version
        )
        Write-MyVerbose ('Looking for presence of Visual C++ v{0} Runtime' -f $version)
        $RegPaths = @(
            'HKLM:\Software\WOW6432Node\Microsoft\VisualStudio\{0}\VC\Runtimes\x64',
            'HKLM:\Software\Microsoft\VisualStudio\{0}\VC\Runtimes\x64',
            'HKLM:\Software\WOW6432Node\Microsoft\VisualStudio\{0}\VC\VCRedist\x64',
            'HKLM:\Software\Microsoft\VisualStudio\{0}\VC\VCRedist\x64')
        $presence = $false
        foreach ( $RegPath in $RegPaths) {

            $Key = (Get-ItemProperty -Path ($RegPath -f $version) -Name Installed -ErrorAction SilentlyContinue).Installed
            if ( $Key -eq 1) {
                $build = (Get-ItemProperty -Path ($RegPath -f $version) -Name Version -ErrorAction SilentlyContinue).Version
                $presence = $true
            }
        }
        if ( $presence) {
            Write-MyVerbose ('Found Visual C++ Runtime v{0}, build {1}' -f $version, $build)
        }
        else {

            Write-MyVerbose ('Could not find Visual C++ v{0} Runtime installed' -f $version)
        }
        return $presence
    }

    function Start-DisableMSExchangeAutodiscoverAppPoolJob {

        $ScriptBlock = {
            try {
                Import-Module WebAdministration -ErrorAction Stop
            }
            catch {
                Write-Error "Failed to import WebAdministration module: $_"
                return $false
            }
            try {
                Get-PSDrive -Name 'IIS' -ErrorAction Stop
            }
            catch {
                Write-Error "WebAdministration module imported, but IIS PS drive not available: $_"
                return $false
            }

            do {
                try {
                    $AppPoolState = Get-WebAppPoolState -Name 'MSExchangeAutodiscoverAppPool' -ErrorAction Stop
                }
                catch {
                    $AppPoolState = $null
                }
                if ($AppPoolState) {

                    Write-Output 'Stopping and blocking startup of MSExchangeAutodiscoverAppPool'
                    if ( (Get-WebAppPoolState -Name 'MSExchangeAutodiscoverAppPool').Value -ine 'Stopped') {
                        try {
                            Stop-WebAppPool -Name 'MSExchangeAutodiscoverAppPool' -ErrorAction Stop
                        }
                        catch {
                            Write-Error ('Failed to stop app pool: {0}' -f $Error[0].ExceptionMessage)
                        }
                    }
                    try {
                        Set-ItemProperty "IIS:\AppPools\MSExchangeAutodiscoverAppPool" -Name "autoStart" -Value $false -ErrorAction Stop
                        Set-ItemProperty "IIS:\AppPools\MSExchangeAutodiscoverAppPool" -Name "startMode" -Value "OnDemand" -ErrorAction Stop
                    }
                    catch {
                        Write-Error ('Failed to update app pool properties: {0}' -f $Error[0].ExceptionMessage)
                    }
                    return $true
                }
                else {
                    Write-Output '[VERBOSE] MSExchangeAutodiscoverAppPool not found, waiting a bit ..'
                    Start-Sleep -Seconds 10
                }
            } while ($true)
        }

        if (-not $Global:BackgroundJobs) {
            $Global:BackgroundJobs = @()
        }
        $Job = Start-Job -ScriptBlock $ScriptBlock -Name ('DisableMSExchangeAutodiscoverAppPoolJob-{0}' -f $env:COMPUTERNAME)
        $Global:BackgroundJobs += $Job

        Write-MyOutput ('Started background job to disable MSExchangeAutodiscoverAppPool (Job ID: {0})' -f $Job.Id)
    }

    function Enable-MSExchangeAutodiscoverAppPool {
        try {
            Import-Module WebAdministration -ErrorAction Stop
            Get-PSDrive -Name 'IIS' -ErrorAction Stop | Out-Null
            $PoolState = Get-WebAppPoolState -Name 'MSExchangeAutodiscoverAppPool' -ErrorAction Stop
            if (-not $PoolState) {
                throw 'App pool not found'
            }
            Write-MyOutput 'Starting and enabling startup of MSExchangeAutodiscoverAppPool'
            if ($PoolState.Value -ne 'Started') {
                Start-WebAppPool -Name 'MSExchangeAutodiscoverAppPool' -ErrorAction Stop
            }
            Set-ItemProperty "IIS:\AppPools\MSExchangeAutodiscoverAppPool" -Name "autoStart" -Value $true -ErrorAction Stop
            Set-ItemProperty "IIS:\AppPools\MSExchangeAutodiscoverAppPool" -Name "startMode" -Value "OnDemand" -ErrorAction Stop
        }
        catch {
            Write-MyWarning "Could not enable MSExchangeAutodiscoverAppPool: $_"
        }
    }

    function Stop-BackgroundJobs {
        if ($Global:BackgroundJobs -and $Global:BackgroundJobs.Count -gt 0) {
            Write-MyVerbose "Cleaning up $($Global:BackgroundJobs.Count) background job(s)..."
            foreach ($Job in $Global:BackgroundJobs) {
                if ($Job.State -eq 'Running') {
                    Stop-Job -Job $Job -ErrorAction SilentlyContinue
                }
                $JobOutput = Receive-Job -Job $Job
                Write-MyVerbose ('Cleanup background job: {0} (ID {1})' -f $Job.Name, $Job.Id)
                foreach ($line in $JobOutput) {
                    Write-MyDebug ('[Job {0}] {1}' -f $Job.Name, $line)
                }
                foreach ($jobError in $Job.ChildJobs[0].Error) {
                    Write-MyWarning ('[Job {0}] Error: {1}' -f $Job.Name, $jobError.Exception.Message)
                }
                Remove-Job -Job $Job -Force -ErrorAction SilentlyContinue
            }
            $Global:BackgroundJobs = @()
            Write-MyVerbose "Background job cleanup completed."
        }
    }

    ########################################
    # MAIN
    ########################################

    $ScriptFullName = $MyInvocation.MyCommand.Path
    $ScriptName = $ScriptFullName.Split("\")[-1]
    $ProductKeySpecified = $PSBoundParameters.ContainsKey('ProductKey')
    if ($ProductKeySpecified -and
        $ProductKey -notmatch '\A[A-Za-z0-9]{4}(-[A-Za-z0-9]{4}){4}\z') {
        throw 'ProductKey must contain five groups of four alphanumeric characters.'
    }
    $ParameterString = ($PSBoundParameters.GetEnumerator() | ForEach-Object {
            if ($_.Key -eq 'ProductKey') { '[ProductKey, <redacted>]' } else { $_ }
        }) -join ' '
    $ParameterSetName = $PsCmdlet.ParameterSetName
    $PhaseSpecified = $PSBoundParameters.ContainsKey('Phase')
    $VerboseSpecified = $PSBoundParameters.ContainsKey('Verbose')
    $SpecifiedTlsOptions = @{}
    foreach ($Option in @('EnableTLS12', 'EnableTLS13', 'DisableTLS10', 'DisableTLS11')) {
        if ($PSBoundParameters.ContainsKey($Option)) {
            $SpecifiedTlsOptions[$Option] = [bool]$PSBoundParameters[$Option]
        }
    }
    $State = @{}

    . {
        if ($PSVersionTable.PSVersion.Major -ge 7) {
            Write-Error ('Exchange Server with PowerShell 7.x is not supported - you are using PowerShell {0}' -f $PSVersionTable.PSVersion)
            exit $ERR_UNSUPPORTEDPSVERSION
        }

        $State = @{}
        $StateFile = "$InstallPath\$($env:computerName)_$($ScriptName)_state.json"
        $State = Restore-State
        if ($State.ContainsKey('Verbose') -and -not $VerboseSpecified) {
            $VerbosePreference = [System.Management.Automation.ActionPreference]$State['Verbose']
        }
        if ($State.Count) {
             $State['Verbose'] = $VerbosePreference.ToString()
        }
        $PolicyChanged = $false
        $RestartPrepared = $false
        $AutoLogonTouched = [bool]$State['AutoLogonPending']
        try {
            if ($State['AutoLogonPending']) {
                Disable-AutoLogon
                $AutoLogonTouched = $false
                $State['AutoLogonPending'] = $false
                Save-State $State
            }
            $SecurityUserSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
            if ($State['PolicyChangePending']) {
                if ($State['PolicyUserSid'] -ne $SecurityUserSid) {
                    throw 'File security settings need restoration. Resume using the account that ran the previous phase.'
                }
                Enable-OpenFileSecurityWarning
                $State['PolicyChangePending'] = $false
                Save-State $State
            }

            $OSVersion = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).Version
            $MajorOSVersion = [string]('{0}.{1}' -f $OSVersion.Split('.')[0], $OSVersion.Split('.')[1])
            $MinorOSVersion = [string]($OSVersion.Split('.')[2])
            $FullOSVersion = ('{0}.{1}' -f $MajorOSVersion, $MinorOSVersion)

            $BackgroundJobs = @()

            Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
                Stop-BackgroundJobs
            } | Out-Null
            trap {
                if ($_.Exception.Message -like '*Could not find any available Global Catalog*') {
                    Write-MyWarning ("Phase {0} stopped because Exchange cannot locate a usable Global Catalog. A successful remote PowerShell connection does not confirm directory availability. Check Exchange AD Topology, AD DNS/site configuration, GC reachability (TCP 3268) and Application log Event 2080. Keep the state file and resume phase {0} after resolving directory availability. The original Exchange error follows." -f $State['InstallPhase'])
                }
                Write-MyWarning 'Script termination detected, cleaning up background jobs...'
                Stop-BackgroundJobs
                break
            }

            Write-Output "Script $ScriptFullName v$ScriptVersion called using $ParameterString"
            Write-Verbose "Using parameterSet $ParameterSetName"
            Write-Output ('Running on OS build {0}' -f $FullOSVersion)

            if (! $State.Count) {
                # No state, initialize settings from parameters
                if ( $ParameterSetName -eq "AutoPilot") {
                    Write-Error "Running in AutoPilot mode but no state file present"
                    exit $ERR_AUTOPILOTNOSTATEFILE
                }

                $State['StateVersion'] = $STATE_VERSION
                $State["InstallMailbox"] = $True
                $State["InstallEdge"] = $InstallEdge
                $State["InstallMDBDBPath"] = $MDBDBPath
                $State["InstallMDBLogPath"] = $MDBLogPath
                $State["InstallMDBName"] = $MDBName
                $State["InstallPhase"] = 0
                $State["OrganizationName"] = $Organization
                $State["AdminAccount"] = $Credentials.UserName
                $State["AdminPassword"] = $Credentials.Password
                if ( Get-DiskImage -ImagePath $SourcePath -ErrorAction SilentlyContinue) {
                    $State['SourceImage'] = $SourcePath
                    $State["SourcePath"] = Resolve-SourcePath -SourceImage $SourcePath
                }
                else {
                    if ( $State['SourceImage']) {
                        $State["SourcePath"] = Resolve-SourcePath -SourceImage $State['SourceImage']
                    }
                    else {
                        $State['SourceImage'] = $null
                        $State["SourcePath"] = $SourcePath
                    }
                }
                $State["SetupVersion"] = ( Get-DetectedFileVersion "$($State["SourcePath"])\setup.exe")
                $State["TargetPath"] = $TargetPath
                $State["AutoPilot"] = $AutoPilot
                $State["IncludeFixes"] = $IncludeFixes
                $State['ProductKey'] = if ($ProductKeySpecified) {
                    ConvertTo-SecureString $ProductKey -AsPlainText -Force
                }
                else {
                    $null
                }
                $State["Cleanup"] = $Cleanup
                $State["NoSetup"] = $NoSetup
                $State["NoNet481"] = $NoNet481
                $State["Recover"] = $Recover
                $State["Upgrade"] = $false
                $State["Install481"] = $False
                $State["VCRedist2012"] = $False
                $State["VCRedist2013"] = $False
                $State["DisableSSL3"] = $DisableSSL3
                $State["DisableRC4"] = $DisableRC4
                $State["EnableECC"] = $EnableECC
                $State["EnableCBC"] = -not $NoCBC
                $State["NoEASBlock"] = $NoEASBlock
                foreach ($Option in @('EnableTLS12', 'EnableTLS13', 'DisableTLS10', 'DisableTLS11')) {
                    $State[$Option] = if ($SpecifiedTlsOptions.ContainsKey($Option)) { $SpecifiedTlsOptions[$Option] } else { $null }
                }
                $State["EnableAMSI"] = $EnableAMSI
                $State["DisableInsecureRenegotiation"] = $DisableInsecureRenegotiation
                $State["DisableWeakCiphers"] = $DisableWeakCiphers
                $State["DisableWeakHashAlgorithms"] = $DisableWeakHashAlgorithms
                $State["DisableNonForwardSecretKeyExchange"] = $DisableNonForwardSecretKeyExchange
                $State["DisableCredentialGuard"] = $DisableCredentialGuard
                $State["DoNotEnableEP"] = $DoNotEnableEP
                $State["DoNotEnableEP_FEEWS"] = $DoNotEnableEP_FEEWS
                $State["SkipRolesCheck"] = $SkipRolesCheck
                $State["SCP"] = $SCP
                $State["DiagnosticData"] = $DiagnosticData
                $State["Lock"] = $Lock
                $State["EdgeDNSSuffix"] = $EdgeDNSSuffix
                $State["InstallPath"] = $InstallPath
                $State["TranscriptFile"] = "$($State["InstallPath"])\$($env:computerName)_$($ScriptName)_$(Get-Date -Format "yyyyMMddHHmmss").log"

                # Store Server Manager state
                $State['DoNotOpenServerManagerAtLogon'] = (Get-ItemProperty -Path 'HKCU:\Software\Microsoft\ServerManager' -Name DoNotOpenServerManagerAtLogon -ErrorAction SilentlyContinue).DoNotOpenServerManagerAtLogon

                $State["Verbose"] = $VerbosePreference.ToString()

            }
            else {
                # Run from saved parameters
                if ( $State['SourceImage']) {
                    # Mount ISO image, and set SourcePath to actual mounted location to anticipate drive letter changes
                    $State["SourcePath"] = Resolve-SourcePath -SourceImage $State['SourceImage']
                }
            }

            if ( $State["Lock"] ) {
                Invoke-LockScreen
            }

            if ( $State.containsKey("LastSuccessfulPhase")) {
                Write-MyVerbose "Continuing from last successful phase $($State["InstallPhase"])"
                $State["InstallPhase"] = $State["LastSuccessfulPhase"]
            }
            if ( $PhaseSpecified) {
                Write-MyVerbose "Phase manually set to $Phase"
                $State["InstallPhase"] = $Phase
            }
            else {
                $State["InstallPhase"]++
            }

            # When skipping setup, limit no. of steps
            if ( $State["NoSetup"]) {
                $MAX_PHASE = 3
            }
            else {
                $MAX_PHASE = 6
            }

            if ( $AutoPilot -and $State["InstallPhase"] -gt 1) {
                # Wait a little before proceeding
                Write-MyOutput "Will continue unattended installation of Exchange in $COUNTDOWN_TIMER seconds .."
                Start-Sleep -Seconds $COUNTDOWN_TIMER
            }

            Test-Preflight
            if ($State['ProductKey'] -and
                (-not $State['Upgrade'] -or [version]$State['ExSetupVersion'] -lt [version]$EXSESETUPEXE_CU1)) {
                throw 'ProductKey is only supported when upgrading to Exchange SE CU1 or later.'
            }

            Write-MyVerbose "Logging to $($State["TranscriptFile"])"
            Write-MyOutput ('***************************')
            Write-MyOutput ('Starting Install-Exchange15')
            Write-MyOutput ('***************************')
            Write-MyOutput ('Time zone      : {0}' -f $([System.TimeZoneInfo]::Local.DisplayName))
            Write-MyOutput ('OS version     : {0}' -f $([System.Environment]::OSVersion.VersionString))
            Write-MyOutput ('Script version : {0}' -f $ScriptVersion)
            Write-MyOutput ('Logged on as   : {0}' -f $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name))

            $Snapshots = @($State['FileSecurityPolicySnapshots'] | Where-Object { $null -ne $_ })
            $Snapshot = @($Snapshots | Where-Object { $_.UserSid -eq $SecurityUserSid }) | Select-Object -First 1
            if (-not $Snapshot) {
                $Settings = @(Get-OpenFileSecurityWarningState)
                if ($Snapshots.Count) {
                    $Settings = @($Settings | Where-Object { $_.Path -like 'HKCU:*' }) +
                    @($Snapshots[0].Settings | Where-Object { $_.Path -like 'HKLM:*' })
                }
                $Snapshot = [PSCustomObject]@{ UserSid = $SecurityUserSid; Settings = $Settings }
                $State['FileSecurityPolicySnapshots'] = @($Snapshots) + @($Snapshot)
            }
            $State['FileSecurityPolicy'] = @($Snapshot.Settings)
            $State['PolicyUserSid'] = $SecurityUserSid
            $State['PolicyChangePending'] = $true
            if (-not $State.ContainsKey('LastSuccessfulPhase')) {
                $State['LastSuccessfulPhase'] = [Math]::Max(0, $State['InstallPhase'] - 1)
            }
            Save-State $State
            # Get rid of the security dialog when spawning exe's etc.
            $PolicyChanged = $true
            Disable-OpenFileSecurityWarning

            Write-MyOutput "Checking for pending reboot .."
            if ( Test-RebootPending ) {
                $State["InstallPhase"]--
                if ( $State["AutoPilot"]) {
                    Write-MyWarning "Reboot pending, will reboot system and rerun phase"
                }
                else {
                    Write-MyError "Reboot pending, please reboot system and restart script (parameters will be saved)"
                }
            }
            else {

                Write-MyVerbose "Current phase is $($State["InstallPhase"]) of $MAX_PHASE"

                Write-MyVerbose 'Disabling Server Manager at logon'
                New-ItemProperty -Path 'HKCU:\Software\Microsoft\ServerManager' -Name DoNotOpenServerManagerAtLogon -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue

                switch ($State["InstallPhase"]) {
                    1 {

                        if ( [System.Version]$FullOSVersion -ge [System.Version]$WS2019_PREFULL) {

                            Write-MyOutput ('Exchange setup version {0} detected' -f $State['SetupVersion'])
                            Write-MyOutput ('Operating System version {0} detected' -f $FullOSVersion)

                            if ( $State["NoNet481"]) {
                                Write-MyOutput "NoNet481 specified, will not install .NET Framework 4.8.1"
                                $State["Install481"] = $False
                            }
                            else {
                                if ([System.Version]$FullOSVersion -lt [System.Version]$WS2022_PREFULL ) {
                                    Write-MyOutput "Will install .NET Framework 4.8 as default for this OS"
                                    $State["Install481"] = $False
                                }
                                else {
                                    Write-MyOutput "Will install .NET Framework 4.8.1 as default for this OS"
                                    $State["Install481"] = $True
                                }
                            }

                            if ([version]$State['ExSetupVersion'] -lt [version]$EXSESETUPEXE_CU1) {
                                $State["VCRedist2012"] = $True
                                $State["VCRedist2013"] = $True
                            }

                        }
                        else {
                            Write-MyError ('Operating System version {0} not supported' -f $FullOSVersion)
                            exit $ERR_UNEXPECTEDOS
                        }
                        Write-MyOutput "Installing Operating System prerequisites"
                        Install-WindowsFeatures $MajorOSVersion
                    }

                    2 {
                        Write-MyOutput "Installing BITS module"
                        Import-Module BITSTransfer

                        foreach ($FeatureName in @($State['PendingWindowsFeatures'])) {
                            if ($FeatureName -and -not (Get-WindowsFeature -Name $FeatureName -ErrorAction Stop).Installed) {
                                Write-MyError "Feature $FeatureName is not installed after reboot"
                                exit $ERR_PROBLEMADDINGFEATURE
                            }
                        }
                        $State['PendingWindowsFeatures'] = @()

                        # Check .NET FrameWork 4.8.1 needs to be installed
                        if ( $State["Install481"]) {

                            Remove-NETFrameworkInstallBlock '4.8.1' '-' '481'
                            if ( (Get-NETVersion) -lt $NETVERSION_481) {
                                Install-MyPackage "" "Microsoft .NET Framework 4.8.1" "NDP481-x86-x64-AllOS-ENU.exe" "https://download.microsoft.com/download/4/b/2/cd00d4ed-ebdd-49ee-8a33-eabc3d1030e3/NDP481-x86-x64-AllOS-ENU.exe" ("/q", "/norestart")
                                $State['PendingDotNetMinimum'] = $NETVERSION_481
                            }
                            else {
                                Write-MyOutput ".NET Framework 4.8.1 or later detected"
                            }
                        }
                        else {
                            if ((Get-NETVersion) -lt $NETVERSION_48) {
                                Install-MyPackage "" "Microsoft .NET Framework 4.8" "NDP48-x86-x64-AllOS-ENU.exe" "https://go.microsoft.com/fwlink/?linkid=2088631" ("/q", "/norestart")
                                $State['PendingDotNetMinimum'] = $NETVERSION_48
                            }
                            else {
                                Write-MyOutput ".NET Framework 4.8 or later detected"
                            }
                            Set-NETFrameworkInstallBlock '4.8.1' '-' '481'
                        }

                        # Check if need to install VC++ Runtimes
                        if ([version]$State['ExSetupVersion'] -ge [version]$EXSESETUPEXE_CU1) {
                            if (-not (Get-VCRuntime -version '14.0')) {
                                $FileName = 'vc_redist.x64.exe'
                                $PackagePath = Join-Path $State['InstallPath'] $FileName
                                if (-not (Test-Path $PackagePath -PathType Leaf)) {
                                    try {
                                        Start-BitsTransfer -Source 'https://aka.ms/vc14/vc_redist.x64.exe' -Destination $PackagePath -ErrorAction Stop
                                    }
                                    catch {
                                        Write-MyError "Cannot obtain Visual C++ v14 Redistributable: $_"
                                        exit $ERR_PROBLEMPACKAGEDL
                                    }
                                }
                                $Result = Invoke-Process $State['InstallPath'] $FileName @('/install', '/quiet', '/norestart')
                                if ($Result -notin @(0, 3010, 1638) -or -not (Get-VCRuntime -version '14.0')) {
                                    Write-MyError "Visual C++ v14 Redistributable installation failed (exit code $Result)."
                                    exit $ERR_PROBLEMPACKAGESETUP
                                }
                            }
                        }
                        elseif ( ($State['InstallEdge'])) {
                            if ( -not (Get-VCRuntime -version '11.0') -and $State["VCRedist2012"] ) {
                                Install-MyPackage "" "Visual C++ 2012 Redistributable" "vcredist_x64_2012.exe" "https://download.microsoft.com/download/1/6/B/16B06F60-3B20-4FF2-B699-5E9B7962F9AE/VSU_4/vcredist_x64.exe" ("/install", "/quiet", "/norestart")
                            }
                        }

                        if ( [version]$State['ExSetupVersion'] -lt [version]$EXSESETUPEXE_CU1 -and -not (Get-VCRuntime -version '12.0') -and $State["VCRedist2013"] ) {
                            Install-MyPackage "" "Visual C++ 2013 Redistributable" "vcredist_x64_2013.exe" "https://download.visualstudio.microsoft.com/download/pr/10912041/cee5d6bca2ddbcd039da727bf4acb48a/vcredist_x64.exe" ("/install", "/quiet", "/norestart")
                        }

                        # URL Rewrite module
                        if ( !($State['InstallEdge'])) {
                            Install-MyPackage "{9BCA2118-F753-4A1E-BCF3-5A820729965C}" "URL Rewrite Module 2.1" "rewrite_amd64_en-US.msi" "https://download.microsoft.com/download/1/2/8/128E2E22-C1B9-44A4-BE2A-5859ED1D4592/rewrite_amd64_en-US.msi" ("/quiet", "/norestart")
                        }

                    }

                    3 {
                        if ($State['PendingDotNetMinimum']) {
                            if ((Get-NETVersion) -lt $State['PendingDotNetMinimum']) {
                                Write-MyError '.NET Framework prerequisite is not installed after reboot'
                                exit $ERR_PROBLEMPACKAGESETUP
                            }
                            $null = $State.Remove('PendingDotNetMinimum')
                        }
                        if ( !($State['InstallEdge'])) {
                            Write-MyOutput "Installing Exchange prerequisites (continued)"
                            if ([version]$State['ExSetupVersion'] -ge [version]$EXSESETUPEXE_CU1) {
                                Write-MyOutput 'UCMA is not required for Exchange SE CU1.'
                            }
                            elseif ( [System.Version]$FullOSVersion -ge [System.Version]$WS2019_PREFULL -and (Test-ServerCore) ) {
                                Install-MyPackage "{41D635FE-4F9D-47F7-8230-9B29D6D42D31}" "Unified Communications Managed API 4.0 Runtime (Core)" "Setup.exe" (Join-Path -Path $State['SourcePath'] -ChildPath 'UcmaRedist\Setup.exe') ("/passive", "/norestart") -NoDownload
                            }
                            else {
                                Install-MyPackage "{41D635FE-4F9D-47F7-8230-9B29D6D42D31}" "Unified Communications Managed API 4.0 Runtime" "UcmaRuntimeSetup.exe" "https://download.microsoft.com/download/2/C/4/2C47A5C1-A1F3-4843-B9FE-84C0032C61EC/UcmaRuntimeSetup.exe" ("/passive", "/norestart")
                            }
                        }
                        else {
                            Write-MyOutput 'Setting Primary DNS Suffix'
                            Set-EdgeDNSSuffix -DNSSuffix $State['EdgeDNSSuffix']
                        }
                        if ($State["OrganizationName"]) {
                            Write-MyOutput "Preparing Active Directory"
                            Initialize-Exchange
                        }
                    }

                    4 {
                        Write-MyOutput "Installing Exchange"

                        switch ( $State["SCP"]) {
                            '' {
                                # Do nothing
                            }
                            '-' {
                                Clear-AutodiscoverServiceConnectionPoint $ENV:COMPUTERNAME -Wait
                            }
                            default {
                                Set-AutodiscoverServiceConnectionPoint $ENV:COMPUTERNAME $State['SCP'] -Wait
                            }
                        }

                        if (!$State['InstallEdge']) {
                            Import-Module WebAdministration
                            if (Get-PSDrive -Name 'IIS' -ErrorAction SilentlyContinue) {
                                Write-MyOutput "Starting background job to watch for and disable MSExchangeAutodiscoverAppPool"
                                Start-DisableMSExchangeAutodiscoverAppPoolJob
                            }
                            else {
                                Write-MyWarning "IIS PSDrive not available, skipping background job to disable MSExchangeAutodiscoverAppPool"
                            }
                        }

                        Install-Exchange15_

                        # Cleanup any background jobs
                        Stop-BackgroundJobs

                        if ( Get-Service MSExchangeTransport -ErrorAction SilentlyContinue) {
                            Write-MyOutput "Configuring MSExchangeTransport startup to Manual"
                            Set-Service MSExchangeTransport -StartupType Manual
                        }
                        if ( Get-Service MSExchangeFrontEndTransport -ErrorAction SilentlyContinue) {
                            Write-MyOutput "Configuring MSExchangeFrontEndTransport startup to Manual"
                            Set-Service MSExchangeFrontEndTransport -StartupType Manual
                        }
                    }

                    5 {
                        Write-MyOutput "Post-configuring"

                        $InstalledVersion = Get-InstalledExchangeVersion
                        $SourceVersion = [version]$State['ExSetupVersion']
                        if ($InstalledVersion.Major -ne $SourceVersion.Major -or
                            $InstalledVersion.Minor -ne $SourceVersion.Minor -or
                            $InstalledVersion.Build -ne $SourceVersion.Build) {
                            throw "Installed Exchange version $InstalledVersion does not match the selected setup version $SourceVersion."
                        }

                        Import-ExchangeModule
                        Enable-WindowsDefenderExclusions
                        Enable-HighPerformancePowerPlan
                        Disable-NICPowerManagement
                        Set-Pagefile
                        Set-TCPSettings
                        if ( $State["DisableSSL3"]) {
                            Disable-SSL3
                        }
                        if ( $State["DisableRC4"]) {
                            Disable-RC4
                        }

                        $TlsOptions = @{}
                        foreach ($Option in @('EnableTLS12', 'EnableTLS13', 'DisableTLS10', 'DisableTLS11')) {
                            if ($null -ne $State[$Option]) {
                                $TlsOptions[$Option] = [bool]$State[$Option]
                            }
                        }
                        Set-TLSSettings @TlsOptions

                        if ( $State["DisableInsecureRenegotiation"]) {
                            Disable-InsecureRenegotiation
                        }
                        if ( $State["DisableWeakCiphers"]) {
                            Disable-WeakCiphers
                        }
                        if ( $State["DisableWeakHashAlgorithms"]) {
                            Disable-WeakHashAlgorithms
                        }
                        if ( $State["DisableNonForwardSecretKeyExchange"]) {
                            Disable-NonForwardSecretKeyExchange
                        }
                        if ( $State["DisableCredentialGuard"]) {
                            Disable-CredentialGuard
                        }

                        if ($InstalledVersion -ge [version]$EXSESETUPEXE_CU1) {
                            Remove-LegacyECC
                            if ($State['Cleanup']) {
                                Remove-ObsoletePrerequisites
                            }
                            if ($State['Upgrade']) {
                                Write-OlderVCRuntimes
                            }
                            if ($State['EnableTLS13'] -and [version]$FullOSVersion -ge [version]$WS2022_PREFULL) {
                                Enable-CU1SmtpTLS13
                            }
                        }

                        if ( !$State["InstallEdge"]) {

                            if ( $State["EnableECC"] -and $InstalledVersion -lt [version]$EXSESETUPEXE_CU1) {
                                Enable-ECC
                            }
                            if ($InstalledVersion -ge [version]$EXSESETUPEXE_CU1 -and -not $State['NoEASBlock']) {
                                Enable-EASVersionBlock
                            }

                            if ( $State["EnableCBC"]) {
                                Enable-CBC
                            }

                            if ( $State["EnableAMSI"]) {
                                Enable-AMSI
                            }
                        }

                        if ( $State["InstallMailbox"] ) {
                            # Insert your own Mailbox Server code here
                        }
                        if ( $State["InstallEdge"]) {
                            # Insert your own Edge Server code here
                        }
                        # Insert your own generic customizations here

                        if ( $State["IncludeFixes"]) {
                            Write-MyOutput "Installing additional recommended hotfixes and security updates for Exchange"

                            Install-LatestExchangeSecurityUpdate $InstalledVersion
                        }
                    }

                    6 {
                        Confirm-ObsoletePrerequisiteRemoval
                        if ($State['PendingSecurityUpdateVersion']) {
                            $InstalledVersion = Get-InstalledExchangeVersion
                            $ExpectedVersion = [version]$State['PendingSecurityUpdateVersion']
                            if ($InstalledVersion.Build -ne $ExpectedVersion.Build -or $InstalledVersion -lt $ExpectedVersion) {
                                throw "Security update verification failed: installed version $InstalledVersion, expected at least $ExpectedVersion."
                            }
                            Write-MyOutput "Security update verified: Exchange version $InstalledVersion."
                            $null = $State.Remove('PendingSecurityUpdateVersion')
                        }
                        if ( Get-Service MSExchangeTransport -ErrorAction SilentlyContinue) {
                            Write-MyOutput "Configuring MSExchangeTransport startup to Automatic"
                            Set-Service MSExchangeTransport -StartupType Automatic
                        }
                        if ( Get-Service MSExchangeFrontEndTransport -ErrorAction SilentlyContinue) {
                            Write-MyOutput "Configuring MSExchangeFrontEndTransport startup to Automatic"
                            Set-Service MSExchangeFrontEndTransport -StartupType Automatic
                        }

                        if (!$State['InstallEdge']) {
                            Import-Module WebAdministration
                            if (Get-PSDrive -Name 'IIS' -ErrorAction SilentlyContinue) {
                                Write-MyOutput "Enabling MSExchangeAutodiscoverAppPool"
                                Enable-MSExchangeAutodiscoverAppPool
                            }
                            else {
                                Write-MyWarning "IIS PSDrive not available, skip (re-)enabling MSExchangeAutodiscoverAppPool"
                            }
                        }

                        Write-MyVerbose 'Restoring Server Manager startup configuration'
                        if ( $State['DoNotOpenServerManagerAtLogon']) {
                            New-ItemProperty -Path 'HKCU:\Software\Microsoft\ServerManager' -Name DoNotOpenServerManagerAtLogon -Value $State['DoNotOpenServerManagerAtLogon'] -Force -ErrorAction SilentlyContinue | Out-Null
                        }

                        if ( !($State['InstallEdge'])) {
                            Write-MyVerbose 'Performing Health Monitor checks..'
                            # Warmup IIS
                            $web = New-Object Net.WebClient
                            # To ignore self-signed cert warnings
                            try {
                                [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
                                'OWA', 'ECP', 'EWS', 'Autodiscover', 'Microsoft-Server-ActiveSync', 'OAB', 'mapi', 'rpc' | ForEach-Object {
                                    $url = 'https://localhost/{0}/healthcheck.htm' -f $_
                                    try {
                                        $output = $web.DownloadString($url)
                                        Write-MyOutput ('Healthcheck {0}: {1}' -f $url, ($output -split '<')[0])
                                    }
                                    catch {
                                        Write-MyWarning ('Healthcheck {0}: {1}' -f $url, 'ERR')
                                    }
                                }
                            }
                            finally {
                                [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $null
                            }
                        }
                        else {
                            Write-MyVerbose 'InstallEdge Mode, skipping IIS health monitor checks'
                        }

                        Enable-UAC
                        Enable-IEESC
                        Write-MyOutput "Setup finished - We're good to go."
                    }

                    default {
                        Write-MyError "Unknown phase ($($State["InstallPhase"]))"
                        exit $ERR_UNEXPTECTEDPHASE
                    }
                }
            }
            $State["LastSuccessfulPhase"] = $State["InstallPhase"]
            Enable-OpenFileSecurityWarning
            $PolicyChanged = $false
            $State['PolicyChangePending'] = $false
            Save-State $State
            if ( $State['SourceImage']) {
                Dismount-DiskImage -ImagePath $State['SourceImage']
            }

            if ( $State["AutoPilot"]) {
                if ( $State["InstallPhase"] -lt $MAX_PHASE) {
                    Write-MyVerbose "Preparing system for next phase"
                    Disable-UAC
                    Disable-IEESC
                    $State['AutoLogonPending'] = $true
                    Save-State $State
                    $AutoLogonTouched = $true
                    Enable-AutoLogon
                    Enable-RunOnce
                }
                else {
                    Cleanup
                }
                Write-MyOutput "Rebooting in $COUNTDOWN_TIMER seconds .."
                Start-Sleep -Seconds $COUNTDOWN_TIMER
                Restart-Computer -Force -ErrorAction Stop
                $RestartPrepared = $true
            }

            exit $ERR_OK
        }
        finally {
            try {
                if ($PolicyChanged) {
                    Enable-OpenFileSecurityWarning
                    $State['PolicyChangePending'] = $false
                    Save-State $State
                }
            }
            finally {
                if ($AutoLogonTouched -and -not $RestartPrepared) {
                    Disable-AutoLogon
                    $State['AutoLogonPending'] = $false
                    Save-State $State
                }
            }
        }
    }

} #Process
