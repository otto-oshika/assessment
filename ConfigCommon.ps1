# Default Values

# Computer Name
$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName)

# Out File
$Outfile = Join-Path (Split-Path $MyInvocation.MyCommand.path) "$($ComputerName).csv"

# FW Inboud Out File
$FWOutfile = Join-Path (Split-Path $MyInvocation.MyCommand.path) "$($ComputerName)_fw.csv"

# Log File
$Logfile =  Join-Path (Split-Path $MyInvocation.MyCommand.path) "$($ComputerName).log"

# Error File
$Errorlogfile = Join-Path (Split-Path $MyInvocation.MyCommand.path)  "$($ComputerName)_error.log"

# Servies
$Services = @(
    "Netlogon"
    "W32Time"
    "WpnService"
    "XboxGipSvc"
)

# Registry
$RegistryPath = [ordered]@{
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CaptureService" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\cbdhsvc" = @("Start", "UserServiceFlags")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\3ware" = @("Start")
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\W32Time\Parameters" = @("Type")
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

