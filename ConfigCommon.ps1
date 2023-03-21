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
　　　　"Cortana"
　　　　"Delivery Optimization (TCP-In)"
　　　　"Delivery Optimization (UDP-In)"
　　　　"DIAL protocol server (HTTP-In)"
　　　　"Cast to Device streaming server (HTTP-Streaming-In)"
　　　　"Cast to Device streaming server (RTCP-Streaming-In)"
　　　　"Cast to Device streaming server (RTSP-Streaming-In)"
　　　　"Cast to Device SSDP Discovery (UDP-In)"
　　　　"Cast to Device UPnP Events (TCP-In)"
　　　　"Cast to Device functionality (qWave-UDP-In)"
　　　　"Cast to Device functionality (qWave-TCP-In)"
　　　　"File and Printer Sharing (Echo Request - ICMPv4-In)"
　　　　"Remote Desktop - User Mode (TCP-In)"
　　　　"Remote Desktop - User Mode (UDP-In)"
)

# Remarks
$Remarks = @{
    "Network Interface Information" = @{
        "DNSServerSearchOrder" = @{
            "192.168.116.254" = "Nagoya"
            "192.168.116.254; 192.168.116.1" = "Tokyo"
            "1.1.1.1; 1.0.0.1" =   "APNIC"
            "9.9.9.9; 149.112.112.112" = "Quad9"
            "64.6.64.6; 64.6.65.6" = "Verisign"
            "10.10.10.10; 20.20.20.20; 30.30.30.30" = "ProductionEnvironment"
            "50.50.50.50; 60.60.60.60" = "TestEnvironment"
            "" = ""
        }
    }
    "Network Place Type Local Security Policy Information" = @{
        "Category" = @{
            "0" = "Public(sharing disabled)"
            "1" = "Private(home, sharing enabled)"
            "2" = "Domain(AD, sharing enabled)"
            "" = ""
        }
    }
    "Registry NTP Information" = @{
       "Type" = @{
           "NoSync" = "No sync of time."
           "NT5DS" = "get actual time from domain controller."
           "NTP" = "sync time form a internal or external time server."
           "AllSync" = "Sync with domain servers or NTP servers."
           "" = ""
       }
    }
    "Registry Windows Update Information" = @{
       "NoAutoUpdate" = @{
           "0" = "Enable Automatic Updates."
           "1" = "Disable Automatic Updates."
           "" = ""
       }
     }
    "Registry System Performance Information" = @{
        "VisualFXSetting" = @{
            "0" = "Let Windows choose what’s best for my computer."
            "1" = "Adjust for best appearance."
            "2" = "Disable Automatic Updates."
            "3" = "Custom."
            "" = ""
        }
    }
    "Registry Information" = @{
        "Start" = @{
            "0" = "〇"
            "*" = "×"
        }
    }
}
