# Default Values

# Computer Name
$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName)

# Out File
$Outfile = Join-Path (Split-Path $MyInvocation.MyCommand.path) "$($ComputerName).csv"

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

# Firewall
$firewall = @(
    "Netlogon"
    "W32Time"
    "WpnService"
    "XboxGipSvc"
)

