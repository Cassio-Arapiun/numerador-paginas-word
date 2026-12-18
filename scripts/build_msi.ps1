param(
    [string]$Version = "1.0.0"
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$exePath = Join-Path $root "NumeradorWord.exe"
$icoPath = Join-Path $root "assets\app.ico"
$licensePath = Join-Path $root "LICENSE"
$readmePath = Join-Path $root "README.md"

if (-not (Test-Path $exePath)) {
    Write-Host "Compilando NumeradorWord.exe antes de empacotar..."
    & (Join-Path $root "build.ps1")
}

foreach ($req in @($exePath, $icoPath, $licensePath, $readmePath)) {
    if (-not (Test-Path $req)) {
        throw "Arquivo obrigatório não encontrado para gerar o MSI: $req"
    }
}

$distDir = Join-Path $root "dist"
if (-not (Test-Path $distDir)) { New-Item -ItemType Directory -Path $distDir | Out-Null }

$msiPath = Join-Path $distDir ("NumeradorWord-v" + $Version + ".msi")
if (Test-Path $msiPath) { Remove-Item $msiPath -Force }

$tempWork = Join-Path ([System.IO.Path]::GetTempPath()) ("numword_msi_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempWork | Out-Null

try {
    # 1. Build embedded CAB with makecab.exe using File table keys as internal CAB names
    $cabPath = Join-Path $tempWork "product.cab"
    $ddfPath = Join-Path $tempWork "product.ddf"

    $ddfContent = @"
.OPTION EXPLICIT
.Set CabinetNameTemplate=product.cab
.Set DiskDirectory1=$tempWork
.Set InfFileName=NUL
.Set RptFileName=NUL
.Set CompressionType=MSZIP
.Set Cabinet=ON
.Set Compress=ON
.Set MaxDiskSize=0
"$exePath" NumeradorWordExe
"$licensePath" LicenseFile
"$readmePath" ReadmeFile
"@
    [System.IO.File]::WriteAllText($ddfPath, $ddfContent, [System.Text.Encoding]::ASCII)

    Write-Host "Gerando arquivo CAB compactado..."
    $cabOut = & makecab.exe /F "$ddfPath" 2>&1
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $cabPath)) {
        throw "Falha ao gerar CAB via makecab.exe: $cabOut"
    }

    # 2. Build MSI database via native Windows Installer API (msi.dll)
    $builderCode = @'
using System;
using System.IO;
using System.Runtime.InteropServices;

public static class NativeMsiBuilder
{
    private const uint ERROR_SUCCESS = 0;
    private static readonly IntPtr MSIDBOPEN_CREATE = new IntPtr(3);
    private const int MSIMODIFY_INSERT = 1;

    private const uint VT_I4 = 3;
    private const uint VT_LPSTR = 30;

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiOpenDatabaseW(string szDatabasePath, IntPtr szPersist, out IntPtr phDatabase);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiDatabaseOpenViewW(IntPtr hDatabase, string szQuery, out IntPtr phView);

    [DllImport("msi.dll")]
    private static extern uint MsiViewExecute(IntPtr hView, IntPtr hRecord);

    [DllImport("msi.dll")]
    private static extern uint MsiViewModify(IntPtr hView, int eModifyMode, IntPtr hRecord);

    [DllImport("msi.dll")]
    private static extern IntPtr MsiCreateRecord(uint cParams);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiRecordSetStringW(IntPtr hRecord, uint iField, string szValue);

    [DllImport("msi.dll")]
    private static extern uint MsiRecordSetInteger(IntPtr hRecord, uint iField, int iValue);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiRecordSetStreamW(IntPtr hRecord, uint iField, string szFilePath);

    [DllImport("msi.dll")]
    private static extern uint MsiDatabaseCommit(IntPtr hDatabase);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiGetSummaryInformationW(IntPtr hDatabase, string szDatabasePath, uint uiUpdateCount, out IntPtr phSummaryInfo);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern uint MsiSummaryInfoSetPropertyW(IntPtr hSummaryInfo, uint uiProperty, uint uiDataType, int iValue, IntPtr pftValue, string szValue);

    [DllImport("msi.dll")]
    private static extern uint MsiSummaryInfoPersist(IntPtr hSummaryInfo);

    [DllImport("msi.dll")]
    private static extern uint MsiCloseHandle(IntPtr hAny);

    private static void Check(uint rc, string step)
    {
        if (rc != ERROR_SUCCESS)
            throw new Exception("MSI API erro " + rc + " em: " + step);
    }

    private static void ExecSql(IntPtr hDb, string sql)
    {
        IntPtr hView;
        Check(MsiDatabaseOpenViewW(hDb, sql, out hView), "OpenView: " + sql);
        try
        {
            Check(MsiViewExecute(hView, IntPtr.Zero), "Execute: " + sql);
        }
        finally
        {
            MsiCloseHandle(hView);
        }
    }

    private static void InsertStream(IntPtr hDb, string table, string nameCol, string dataCol, string streamName, string filePath)
    {
        IntPtr hView;
        string sql = "SELECT `" + nameCol + "`, `" + dataCol + "` FROM `" + table + "`";
        Check(MsiDatabaseOpenViewW(hDb, sql, out hView), "OpenView stream: " + table);
        IntPtr hRec = MsiCreateRecord(2);
        try
        {
            Check(MsiViewExecute(hView, IntPtr.Zero), "Exec stream: " + table);
            Check(MsiRecordSetStringW(hRec, 1, streamName), "SetString stream name");
            Check(MsiRecordSetStreamW(hRec, 2, filePath), "SetStream file: " + filePath);
            Check(MsiViewModify(hView, MSIMODIFY_INSERT, hRec), "Modify insert stream: " + streamName);
        }
        finally
        {
            MsiCloseHandle(hRec);
            MsiCloseHandle(hView);
        }
    }

    public static void Build(
        string msiPath,
        string version,
        string exePath,
        string licensePath,
        string readmePath,
        string icoPath,
        string cabPath)
    {
        string productCode = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
        string packageCode = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
        string upgradeCode = "{8C4A9B1E-3F21-4D7A-9B05-6E2F1A7D4C38}";
        string compMainId  = "{A3F2B910-6D41-4A8E-9C12-7E51B204A901}";
        string compShortId = "{B7E4C120-8F52-4B9D-A123-8F62C315B012}";

        long exeSize = new FileInfo(exePath).Length;
        long licSize = new FileInfo(licensePath).Length;
        long rdmSize = new FileInfo(readmePath).Length;

        IntPtr hDb;
        Check(MsiOpenDatabaseW(msiPath, MSIDBOPEN_CREATE, out hDb), "MsiOpenDatabaseW");
        try
        {
            // Create core MSI tables
            ExecSql(hDb, "CREATE TABLE `Property` (`Property` CHAR(72) NOT NULL, `Value` LONGCHAR NOT NULL LOCALIZABLE PRIMARY KEY `Property`)");
            ExecSql(hDb, "CREATE TABLE `Directory` (`Directory` CHAR(72) NOT NULL, `Directory_Parent` CHAR(72), `DefaultDir` CHAR(255) NOT NULL LOCALIZABLE PRIMARY KEY `Directory`)");
            ExecSql(hDb, "CREATE TABLE `Feature` (`Feature` CHAR(38) NOT NULL, `Feature_Parent` CHAR(38), `Title` CHAR(64) LOCALIZABLE, `Description` CHAR(255) LOCALIZABLE, `Display` SHORT, `Level` SHORT NOT NULL, `Directory_` CHAR(72), `Attributes` SHORT NOT NULL PRIMARY KEY `Feature`)");
            ExecSql(hDb, "CREATE TABLE `Component` (`Component` CHAR(72) NOT NULL, `ComponentId` CHAR(38), `Directory_` CHAR(72) NOT NULL, `Attributes` SHORT NOT NULL, `Condition` CHAR(255), `KeyPath` CHAR(72) PRIMARY KEY `Component`)");
            ExecSql(hDb, "CREATE TABLE `FeatureComponents` (`Feature_` CHAR(38) NOT NULL, `Component_` CHAR(72) NOT NULL PRIMARY KEY `Feature_`, `Component_`)");
            ExecSql(hDb, "CREATE TABLE `File` (`File` CHAR(72) NOT NULL, `Component_` CHAR(72) NOT NULL, `FileName` CHAR(255) NOT NULL LOCALIZABLE, `FileSize` LONG NOT NULL, `Version` CHAR(72), `Language` CHAR(20), `Attributes` SHORT, `Sequence` SHORT NOT NULL PRIMARY KEY `File`)");
            ExecSql(hDb, "CREATE TABLE `Media` (`DiskId` SHORT NOT NULL, `LastSequence` SHORT NOT NULL, `DiskPrompt` CHAR(64) LOCALIZABLE, `Cabinet` CHAR(255), `VolumeLabel` CHAR(32), `Source` CHAR(72) PRIMARY KEY `DiskId`)");
            ExecSql(hDb, "CREATE TABLE `Registry` (`Registry` CHAR(72) NOT NULL, `Root` SHORT NOT NULL, `Key` CHAR(255) NOT NULL LOCALIZABLE, `Name` CHAR(255) LOCALIZABLE, `Value` LONGCHAR LOCALIZABLE, `Component_` CHAR(72) NOT NULL PRIMARY KEY `Registry`)");
            ExecSql(hDb, "CREATE TABLE `RemoveFile` (`FileKey` CHAR(72) NOT NULL, `Component_` CHAR(72) NOT NULL, `FileName` CHAR(255) LOCALIZABLE, `DirProperty` CHAR(72) NOT NULL, `InstallMode` SHORT NOT NULL PRIMARY KEY `FileKey`)");
            ExecSql(hDb, "CREATE TABLE `Icon` (`Name` CHAR(72) NOT NULL, `Data` OBJECT NOT NULL PRIMARY KEY `Name`)");
            ExecSql(hDb, "CREATE TABLE `Shortcut` (`Shortcut` CHAR(72) NOT NULL, `Directory_` CHAR(72) NOT NULL, `Name` CHAR(128) NOT NULL LOCALIZABLE, `Component_` CHAR(72) NOT NULL, `Target` CHAR(72) NOT NULL, `Arguments` CHAR(255), `Description` CHAR(255) LOCALIZABLE, `Hotkey` SHORT, `Icon_` CHAR(72), `IconIndex` SHORT, `ShowCmd` SHORT, `WkDir` CHAR(72) PRIMARY KEY `Shortcut`)");
            ExecSql(hDb, "CREATE TABLE `Upgrade` (`UpgradeCode` CHAR(38) NOT NULL, `VersionMin` CHAR(20), `VersionMax` CHAR(20), `Language` CHAR(255), `Attributes` LONG NOT NULL, `Remove` CHAR(255), `ActionProperty` CHAR(72) NOT NULL PRIMARY KEY `UpgradeCode`, `VersionMin`, `VersionMax`, `Language`, `Attributes`)");
            ExecSql(hDb, "CREATE TABLE `InstallExecuteSequence` (`Action` CHAR(72) NOT NULL, `Condition` CHAR(255), `Sequence` SHORT PRIMARY KEY `Action`)");
            ExecSql(hDb, "CREATE TABLE `InstallUISequence` (`Action` CHAR(72) NOT NULL, `Condition` CHAR(255), `Sequence` SHORT PRIMARY KEY `Action`)");
            ExecSql(hDb, "CREATE TABLE `AdminExecuteSequence` (`Action` CHAR(72) NOT NULL, `Condition` CHAR(255), `Sequence` SHORT PRIMARY KEY `Action`)");
            ExecSql(hDb, "CREATE TABLE `AdvtExecuteSequence` (`Action` CHAR(72) NOT NULL, `Condition` CHAR(255), `Sequence` SHORT PRIMARY KEY `Action`)");

            // Properties
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ProductCode', '" + productCode + "')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('UpgradeCode', '" + upgradeCode + "')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ProductName', 'Numerador de Páginas Word')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ProductVersion', '" + version + "')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('Manufacturer', 'Cássio Arapiun')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ProductLanguage', '1046')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ARPPRODUCTICON', 'AppIcon.ico')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ARPURLINFOABOUT', 'https://github.com/Cassio-Arapiun/numerador-paginas-word')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ARPHELPLINK', 'https://github.com/Cassio-Arapiun')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('ARPCOMMENTS', 'Leitor e numerador seletivo de páginas Word por Cássio Arapiun')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('MSIINSTALLPERUSER', '1')");
            ExecSql(hDb, "INSERT INTO `Property` (`Property`, `Value`) VALUES ('SecureCustomProperties', 'PREVIOUSVERSIONSINSTALLED')");

            // Upgrade rule (replaces older versions cleanly)
            ExecSql(hDb, "INSERT INTO `Upgrade` (`UpgradeCode`, `VersionMin`, `VersionMax`, `Language`, `Attributes`, `Remove`, `ActionProperty`) VALUES ('" + upgradeCode + "', '0.0.0', '" + version + "', '', 1, '', 'PREVIOUSVERSIONSINSTALLED')");

            // Directories (per-user LocalAppDataFolder\NumeradorWord + Start Menu + Desktop)
            ExecSql(hDb, "INSERT INTO `Directory` (`Directory`, `Directory_Parent`, `DefaultDir`) VALUES ('TARGETDIR', '', 'SourceDir')");
            ExecSql(hDb, "INSERT INTO `Directory` (`Directory`, `Directory_Parent`, `DefaultDir`) VALUES ('LocalAppDataFolder', 'TARGETDIR', '.')");
            ExecSql(hDb, "INSERT INTO `Directory` (`Directory`, `Directory_Parent`, `DefaultDir`) VALUES ('INSTALLDIR', 'LocalAppDataFolder', 'NUMERW~1|NumeradorWord')");
            ExecSql(hDb, "INSERT INTO `Directory` (`Directory`, `Directory_Parent`, `DefaultDir`) VALUES ('ProgramMenuFolder', 'TARGETDIR', '.')");
            ExecSql(hDb, "INSERT INTO `Directory` (`Directory`, `Directory_Parent`, `DefaultDir`) VALUES ('DesktopFolder', 'TARGETDIR', '.')");

            // Feature
            ExecSql(hDb, "INSERT INTO `Feature` (`Feature`, `Feature_Parent`, `Title`, `Description`, `Display`, `Level`, `Directory_`, `Attributes`) VALUES ('MainFeature', '', 'Numerador de Páginas Word', 'Aplicativo completo e atalhos', 1, 1, 'INSTALLDIR', 0)");

            // Components (Attributes=4 => RegistryKeyPath for clean per-user install)
            ExecSql(hDb, "INSERT INTO `Component` (`Component`, `ComponentId`, `Directory_`, `Attributes`, `Condition`, `KeyPath`) VALUES ('MainExeComponent', '" + compMainId + "', 'INSTALLDIR', 4, '', 'RegInstallPath')");
            ExecSql(hDb, "INSERT INTO `Component` (`Component`, `ComponentId`, `Directory_`, `Attributes`, `Condition`, `KeyPath`) VALUES ('ShortcutsComponent', '" + compShortId + "', 'INSTALLDIR', 4, '', 'RegShortcuts')");

            ExecSql(hDb, "INSERT INTO `FeatureComponents` (`Feature_`, `Component_`) VALUES ('MainFeature', 'MainExeComponent')");
            ExecSql(hDb, "INSERT INTO `FeatureComponents` (`Feature_`, `Component_`) VALUES ('MainFeature', 'ShortcutsComponent')");

            // HKCU Registry entries (Root = 1 => HKEY_CURRENT_USER)
            ExecSql(hDb, "INSERT INTO `Registry` (`Registry`, `Root`, `Key`, `Name`, `Value`, `Component_`) VALUES ('RegInstallPath', 1, 'Software\\CassioArapiun\\NumeradorWord', 'InstallDir', '[INSTALLDIR]', 'MainExeComponent')");
            ExecSql(hDb, "INSERT INTO `Registry` (`Registry`, `Root`, `Key`, `Name`, `Value`, `Component_`) VALUES ('RegVersion', 1, 'Software\\CassioArapiun\\NumeradorWord', 'Version', '" + version + "', 'MainExeComponent')");
            ExecSql(hDb, "INSERT INTO `Registry` (`Registry`, `Root`, `Key`, `Name`, `Value`, `Component_`) VALUES ('RegShortcuts', 1, 'Software\\CassioArapiun\\NumeradorWord', 'ShortcutsInstalled', '#1', 'ShortcutsComponent')");

            // Remove folder on uninstall (InstallMode = 2 => uninstall)
            ExecSql(hDb, "INSERT INTO `RemoveFile` (`FileKey`, `Component_`, `FileName`, `DirProperty`, `InstallMode`) VALUES ('RemoveInstallDir', 'MainExeComponent', '', 'INSTALLDIR', 2)");

            // Files (Attributes = 16384 => Compressed inside embedded CAB)
            ExecSql(hDb, "INSERT INTO `File` (`File`, `Component_`, `FileName`, `FileSize`, `Version`, `Language`, `Attributes`, `Sequence`) VALUES ('NumeradorWordExe', 'MainExeComponent', 'NUMERA~1.EXE|NumeradorWord.exe', " + exeSize + ", '" + version + ".0', '1046', 16384, 1)");
            ExecSql(hDb, "INSERT INTO `File` (`File`, `Component_`, `FileName`, `FileSize`, `Version`, `Language`, `Attributes`, `Sequence`) VALUES ('LicenseFile', 'MainExeComponent', 'LICENSE', " + licSize + ", '', '', 16384, 2)");
            ExecSql(hDb, "INSERT INTO `File` (`File`, `Component_`, `FileName`, `FileSize`, `Version`, `Language`, `Attributes`, `Sequence`) VALUES ('ReadmeFile', 'MainExeComponent', 'README.md', " + rdmSize + ", '', '', 16384, 3)");

            // Media (embedded CAB stream "#product.cab")
            ExecSql(hDb, "INSERT INTO `Media` (`DiskId`, `LastSequence`, `DiskPrompt`, `Cabinet`, `VolumeLabel`, `Source`) VALUES (1, 3, '', '#product.cab', '', '')");

            // Embed Icon & CAB streams
            InsertStream(hDb, "Icon", "Name", "Data", "AppIcon.ico", icoPath);
            InsertStream(hDb, "_Streams", "Name", "Data", "product.cab", cabPath);

            // Start Menu & Desktop Shortcuts
            ExecSql(hDb, "INSERT INTO `Shortcut` (`Shortcut`, `Directory_`, `Name`, `Component_`, `Target`, `Arguments`, `Description`, `Hotkey`, `Icon_`, `IconIndex`, `ShowCmd`, `WkDir`) VALUES ('StartMenuShortcut', 'ProgramMenuFolder', 'NUMERA~1|Numerador de Páginas Word', 'ShortcutsComponent', '[#NumeradorWordExe]', '', 'Leitor e numerador seletivo de páginas Word', 0, 'AppIcon.ico', 0, 1, 'INSTALLDIR')");
            ExecSql(hDb, "INSERT INTO `Shortcut` (`Shortcut`, `Directory_`, `Name`, `Component_`, `Target`, `Arguments`, `Description`, `Hotkey`, `Icon_`, `IconIndex`, `ShowCmd`, `WkDir`) VALUES ('DesktopShortcut', 'DesktopFolder', 'NUMERA~1|Numerador de Páginas Word', 'ShortcutsComponent', '[#NumeradorWordExe]', '', 'Leitor e numerador seletivo de páginas Word', 0, 'AppIcon.ico', 0, 1, 'INSTALLDIR')");

            // InstallExecuteSequence
            string[,] execSeq = {
                { "FindRelatedProducts",    "", "100" },
                { "ValidateProductID",      "", "700" },
                { "CostInitialize",         "", "800" },
                { "FileCost",               "", "900" },
                { "CostFinalize",           "", "1000" },
                { "InstallValidate",        "", "1400" },
                { "InstallInitialize",      "", "1500" },
                { "ProcessComponents",      "", "1600" },
                { "UnpublishFeatures",      "", "1800" },
                { "RemoveRegistryValues",   "", "2600" },
                { "RemoveShortcuts",        "", "3200" },
                { "RemoveFiles",            "", "3500" },
                { "InstallFiles",           "", "4000" },
                { "CreateShortcuts",        "", "4500" },
                { "WriteRegistryValues",    "", "5000" },
                { "RegisterUser",           "", "6000" },
                { "RegisterProduct",        "", "6100" },
                { "PublishFeatures",        "", "6300" },
                { "PublishProduct",         "", "6400" },
                { "InstallFinalize",        "", "6600" },
                { "RemoveExistingProducts", "", "6700" }
            };
            for (int i = 0; i < execSeq.GetLength(0); i++)
            {
                ExecSql(hDb, "INSERT INTO `InstallExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('" + execSeq[i, 0] + "', '" + execSeq[i, 1] + "', " + execSeq[i, 2] + ")");
            }

            // InstallUISequence
            ExecSql(hDb, "INSERT INTO `InstallUISequence` (`Action`, `Condition`, `Sequence`) VALUES ('FindRelatedProducts', '', 100)");
            ExecSql(hDb, "INSERT INTO `InstallUISequence` (`Action`, `Condition`, `Sequence`) VALUES ('CostInitialize', '', 800)");
            ExecSql(hDb, "INSERT INTO `InstallUISequence` (`Action`, `Condition`, `Sequence`) VALUES ('FileCost', '', 900)");
            ExecSql(hDb, "INSERT INTO `InstallUISequence` (`Action`, `Condition`, `Sequence`) VALUES ('CostFinalize', '', 1000)");
            ExecSql(hDb, "INSERT INTO `InstallUISequence` (`Action`, `Condition`, `Sequence`) VALUES ('ExecuteAction', '', 1300)");

            // AdminExecuteSequence
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('CostInitialize', '', 800)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('FileCost', '', 900)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('CostFinalize', '', 1000)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('InstallValidate', '', 1400)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('InstallInitialize', '', 1500)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('InstallAdminPackage', '', 3900)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('InstallFiles', '', 4000)");
            ExecSql(hDb, "INSERT INTO `AdminExecuteSequence` (`Action`, `Condition`, `Sequence`) VALUES ('InstallFinalize', '', 6600)");

            // Summary Information Stream
            IntPtr hSum;
            Check(MsiGetSummaryInformationW(hDb, null, 20, out hSum), "MsiGetSummaryInformationW");
            try
            {
                Check(MsiSummaryInfoSetPropertyW(hSum, 2,  VT_LPSTR, 0, IntPtr.Zero, "Numerador de Páginas Word"), "PID_TITLE");
                Check(MsiSummaryInfoSetPropertyW(hSum, 3,  VT_LPSTR, 0, IntPtr.Zero, "Instalador do Numerador de Páginas Word v" + version), "PID_SUBJECT");
                Check(MsiSummaryInfoSetPropertyW(hSum, 4,  VT_LPSTR, 0, IntPtr.Zero, "Cássio Arapiun"), "PID_AUTHOR");
                Check(MsiSummaryInfoSetPropertyW(hSum, 5,  VT_LPSTR, 0, IntPtr.Zero, "Installer,MSI,Word"), "PID_KEYWORDS");
                Check(MsiSummaryInfoSetPropertyW(hSum, 6,  VT_LPSTR, 0, IntPtr.Zero, "Instalador Windows do Numerador de Páginas Word"), "PID_COMMENTS");
                Check(MsiSummaryInfoSetPropertyW(hSum, 7,  VT_LPSTR, 0, IntPtr.Zero, "Intel;1046"), "PID_TEMPLATE");
                Check(MsiSummaryInfoSetPropertyW(hSum, 9,  VT_LPSTR, 0, IntPtr.Zero, packageCode), "PID_REVNUMBER");
                Check(MsiSummaryInfoSetPropertyW(hSum, 14, VT_I4,    200, IntPtr.Zero, null), "PID_PAGECOUNT");
                Check(MsiSummaryInfoSetPropertyW(hSum, 15, VT_I4,    2,   IntPtr.Zero, null), "PID_WORDCOUNT");
                Check(MsiSummaryInfoSetPropertyW(hSum, 18, VT_LPSTR, 0, IntPtr.Zero, "NumeradorWord MSI Builder"), "PID_APPNAME");
                Check(MsiSummaryInfoSetPropertyW(hSum, 19, VT_I4,    2,   IntPtr.Zero, null), "PID_SECURITY");
                Check(MsiSummaryInfoPersist(hSum), "MsiSummaryInfoPersist");
            }
            finally
            {
                MsiCloseHandle(hSum);
            }

            Check(MsiDatabaseCommit(hDb), "MsiDatabaseCommit");
        }
        finally
        {
            MsiCloseHandle(hDb);
        }
    }
}
'@

    Add-Type -TypeDefinition $builderCode -Language CSharp
    Write-Host "Construindo pacote Windows Installer (.msi)..."
    [NativeMsiBuilder]::Build($msiPath, $Version, $exePath, $licensePath, $readmePath, $icoPath, $cabPath)

    $msiInfo = Get-Item $msiPath
    Write-Host ("MSI gerado com sucesso: {0} ({1:N0} bytes)" -f $msiInfo.FullName, $msiInfo.Length)
}
finally {
    Remove-Item -Path $tempWork -Recurse -Force -ErrorAction SilentlyContinue
}
