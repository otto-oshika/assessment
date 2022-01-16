# Default Values

# Computer Name
$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName)

# Date String
$DateStr = Get-Date -Format "yyyyMMdd-HHmmss"

# OUT Directory
$OutDir = Join-Path (Split-Path $MyInvocation.MyCommand.path) "output"
New-Item -Path $OutDir -ItemType Directory -Force

# Out CSV File
$Outfile = Join-Path $OutDir "$($ComputerName)_$($DateStr).csv"

# Out Excel File
$ExcelOutfile = Join-Path $OutDir "$($ComputerName)_$($DateStr).xlsx"

# Out Html File
$HtmlOutfile = Join-Path $OutDir "$($ComputerName)_$($DateStr).html"

# FW Inboud Out CSV File
$FWOutfile = Join-Path $OutDir "$($ComputerName)_fw_$($DateStr).csv"

# FW Inboud Out Excel File
$FWExcelOutfile = Join-Path $OutDir "$($ComputerName)_fw_$($DateStr).xlsx"

# FW Inboud Out Html File
$FWHtmlOutfile = Join-Path $OutDir "$($ComputerName)_fw_$($DateStr).html"

# Log Directory
$LogDir = Join-Path (Split-Path $MyInvocation.MyCommand.path) "log"
New-Item -Path $LogDir -ItemType Directory -Force

# Log File
$Logfile =  Join-Path $LogDir "$($ComputerName).log"

# Error Log File
$Errorlogfile = Join-Path $LogDir  "$($ComputerName)_error.log"

# DNSServer Search Order
$DNSServerSearchOrder = @{
    "APNIC" = @("1.1.1.1","1.0.0.1")
    "Quad9" = @("9.9.9.9","149.112.112.112")
    "Verisign" = @("64.6.64.6","64.6.65.6")
    "ProductionEnvironment" = @("10.10.10.10","20.20.20.20","30.30.30.30")
    "TestEnvironment" = @("50.50.50.50","60.60.60.60")
}

# Servies
$Services = @(
    "AppIDSvc"
    "CaptureService"
    "CDPSvc"
    "CDPUserSvc"
    "PimIndexMaintenanceSvc"
    "DoSvc"
    "PrintWorkflowUserSvc"
    "UserDataSvc"
    "UnistoreSvc"
    "WpnUserService"
    "cbdhsvc"
)

# Registry
$RegistryPath = [ordered]@{
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\AppIDSvc" = @("Start")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CaptureService" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CDPSvc" = @("Start")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CDPUserSvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\PimIndexMaintenanceSvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\DoSvc" = @("Start")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\PrintWorkflowUserSvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\UserDataSvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\UnistoreSvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\WpnUserService" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\cbdhsvc" = @("Start", "UserServiceFlags")
}

# Firewall DisplayName
$FirewallJP = @(
    "SNMP トラップ サービス (UDP 受信)"
    "リモート サービス管理 (RPC)"
    "Cortana"
    "ファイルとプリンターの共有 (LLMNR UDP 受信)"
    " Windows Media Player x86 (UDP 受信)"
    " アカウント"
    "職場または学校アカウント"
)
$FirewallEN = @(
    "SNMP Trap Service (UDP In)"
    "Remote Service Management (RPC)"
    "Cortana"
    "File and Printer Sharing (LLMNR-UDP-In)"
    "Windows Media Player x86 (UDP-In)"
    "Your account"
    "Work or school account"
)

