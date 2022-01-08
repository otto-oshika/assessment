<#PSScriptInfo

.VERSION 1.0

.GUID cdb62b3a-4255-40d6-803c-b429e8376d94

.AUTHOR XXXX@XXXXXXXXXXXXXXX

.COMPANYNAME 

.COPYRIGHT 

.TAGS 

.LICENSEURI 

.PROJECTURI 

.ICONURI 

.EXTERNALMODULEDEPENDENCIES 

.REQUIREDSCRIPTS 

.EXTERNALSCRIPTDEPENDENCIES 

.RELEASENOTES
V1.00, 2021/01/10 - First release

#>

<#
.SYNOPSIS
Collect-ServerInfo.ps1 - PowerShell script to collect information about Windows server

.DESCRIPTION 
This PowerShell script runs a series of WMI and other queries to collect information
about Windows server.

.OUTPUTS
Server's results are output to TXT file.

.PARAMETER -Verbose
See more detailed progress as the script is running.

.PARAMETER -Excel
Server's results are output to Excel file.

.PARAMETER -Html
Server's results are output to HTML file.

.EXAMPLE
.\Collect-ServerInfo.ps1
Collect information about a single server.

#>

[CmdletBinding()]
    
Param (
    [switch]$Excel=$false,
    [switch]$Html=$false
)

#---------------------------------------------------------------------
# Utility
#---------------------------------------------------------------------
Function New-PSObject() {
    Param ($Category, $SubCategory, $Subsubcategory, $Value)
    $memObject = New-Object PSObject
    $memObject | Add-Member NoteProperty -Name "Category" -Value $Category
    $memObject | Add-Member NoteProperty -Name "SubCategory" -Value $SubCategory
    $memObject | Add-Member NoteProperty -Name "SubsubCategory" -Value $Subsubcategory
    $memObject | Add-Member NoteProperty -Name "Value" -Value $([string]$Value)
    $memObject | Add-Member NoteProperty -Name "Remarks" -Value ""
    return $memObject
}

Function ObjectToArray() {
    Param ($head, $obinfo)
    Write-Verbose   "Processing ObjectToArray `"$($head)`" ($($obinfo | Out-String ))"

    $obinfoArray = @()

    if ($obinfo -is [Array] ) {
        $count = 1
        foreach ($ob in $obinfo) {
            $ob | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
            ForEach-Object {
                $obinfoArray += New-PSObject $head $_ $count $ob.$_
            }
            $count++
        }
    } else {
        $obinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
        ForEach-Object {
            $obinfoArray += New-PSObject $head $_ "-" $obinfo.$_
        }
    }
    return $obinfoArray
}

Function StringArrayToList($StringArray)
{
	if ($StringArray)
	{
		$Result = ""
		Foreach ($Value In $StringArray)
		{
			if ($Result -ne "") { $Result += "," }
			$Result += $Value
		}
		return $Result
	}
	else
	{
		return ""
	}
}

#---------------------------------------------------------------------
# Log
#---------------------------------------------------------------------
Function Write-Log() {
    Param ($stat, $msg)
    #$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
    #$logfile =  Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "$($ComputerName).log"

    $logdate = Get-Date -Format G
    $logpath = $PSCommandPath | Split-Path -Leaf
    "$($logdate) [$($logpath)]: $($stat) $($msg)" | Out-File -FilePath $Logfile -Append
}

Function Check-Error() {
    #$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
    #$errorlogfile = Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent)  "$($ComputerName)_error.log"

    If($Error.Count -gt 0) {
        for($i = $Error.Count - 1; $i -ge 0; $i--) {
            $errordate = Get-Date -Format G
            $errormsg = $Error[$i]
            $errordetail = $Error[$i] | Out-String
            Write-Log "Error:" $errormsg
            "$($errordate) $($errordetail)" | Out-File -Append -FilePath $Errorlogfile
        }
        $Error.Clear()
        return 1
    } else {
        return 0
    }
}

#---------------------------------------------------------------------
# Collect computer system information
#---------------------------------------------------------------------
Function Get-Computersystem() {
    $csinfo = Get-WmiObject Win32_ComputerSystem |
        Select-Object `
            @{Name='01. Name';Expression={$_.Name}},
            @{Name='02. Manufacturer';Expression={$_.Manufacturer}},
            @{Name='03. Model';Expression={$_.Model}},
            @{Name='04. Physical Processors';Expression={$_.NumberOfProcessors}},
            @{Name='05. Logical Processors';Expression={$_.NumberOfLogicalProcessors}},
            @{Name='06. Total Physical Memory (Gb)';Expression={
                $tpm = $_.TotalPhysicalMemory/1GB;
                    "{0:F0}" -f $tpm
                }
            },
            @{Name='07. DnsHostName';Expression={$_.DnsHostName}},
            @{Name='08. Domain';Expression={$_.Domain}}
    return $csinfo
}

Function Collect-Computersystem() {
    Param ($head)
    $proc = "Collecting computer system information"
    Write-Verbose $proc
    $csinfo = Get-Computersystem
    If ($null -eq $csinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $csinfo
}

#---------------------------------------------------------------------
# Collect operating system information
#---------------------------------------------------------------------
Function Get-Operatingsystem() {
    $osinfo = Get-WmiObject Win32_OperatingSystem | 
        Select-Object `
            @{Name='01. Operating System';Expression={$_.Caption}},
            @{Name='02. Architecture';Expression={$_.OSArchitecture}},
            @{Name='03. Version';Expression={$_.Version}},
            @{Name='04. Organization';Expression={$_.Organization}},
            @{Name='05. Install Date';Expression={
                $installdate = [datetime]::ParseExact($_.InstallDate.SubString(0,8),"yyyyMMdd",$null);
                $installdate.ToShortDateString()
                }
            },
            @{Name='06. WindowsDirectory';Expression={$_.WindowsDirectory}}
    return $osinfo
}

Function Collect-Operatingsystem() {
    Param ($head)
    $proc = "Collecting operating system information"
    Write-Verbose $proc
    $osinfo = Get-Operatingsystem
    If ($null -eq $osinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $osinfo
}

#---------------------------------------------------------------------
# Collect physical memory information
#---------------------------------------------------------------------
Function Get-Physicalmemory() {
    $memorybanks = @()
    $physicalmemoryinfo = @(Get-WmiObject Win32_PhysicalMemory |
        Select-Object DeviceLocator,Manufacturer,Speed,Capacity)
    foreach ($bank in $physicalmemoryinfo) {
        $memObject = New-Object PSObject
        $memObject | Add-Member NoteProperty -Name "01. Device Locator" -Value $bank.DeviceLocator
        $memObject | Add-Member NoteProperty -Name "02. Manufacturer" -Value $bank.Manufacturer
        $memObject | Add-Member NoteProperty -Name "03. Speed" -Value $bank.Speed
        $memObject | Add-Member NoteProperty -Name "04. Capacity (GB)" -Value ("{0:F0}" -f $bank.Capacity/1GB)
        $memorybanks += $memObject
    }
    return $memorybanks
}

Function Collect-physicalmemory() {
    Param ($head)
    $proc = "Collecting physical memory information"
    Write-Verbose $proc
    $memorybanks = Get-Physicalmemory
    If($null -eq $memorybanks) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $memorybanks
}

#---------------------------------------------------------------------
# Collect pagefile information
#---------------------------------------------------------------------
Function Get-Pagefile() {
    $pagefileinfo = Get-WmiObject Win32_PageFileUsage |
        Select-Object `
            @{Name='01. Pagefile Name';Expression={$_.Name}},
            @{Name='02. Allocated Size (Mb)';Expression={$_.AllocatedBaseSize}}
    return $pagefileinfo
}

Function Collect-Pagefile() {
    Param ($head)
    $proc = "Collecting pagefile information"
    Write-Verbose $proc
    $pagefileinfo = Get-Pagefile
    If($null -eq $pagefileinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $pagefileinfo
}

#---------------------------------------------------------------------
# Collect BIOS information
#---------------------------------------------------------------------
Function Get-Bios() {
    $biosinfo = Get-WmiObject Win32_Bios |
        Select-Object `
            @{Name='01. Status';Expression={$_.Status}},
            @{Name='02. Version';Expression={$_.Version}},
            @{Name='03. Manufacturer';Expression={$_.Manufacturer}},
            @{Name='04. Release Date';Expression={
                $releasedate = [datetime]::ParseExact($_.ReleaseDate.SubString(0,8),"yyyyMMdd",$null);
                $releasedate.ToShortDateString()
            }},
            @{Name='05. Serial Number';Expression={$_.SerialNumber}}
    return $biosinfo
}

Function Collect-Bios() {
    Param ($head)
    $proc = "Collecting BIOS information"
    Write-Verbose $proc
    $biosinfo = Get-Bios
    If($null -eq $biosinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $biosinfo
}

#---------------------------------------------------------------------
# Collect logical disk information
#---------------------------------------------------------------------
Function Get-Logicaldisk() {
    $diskinfo = Get-WmiObject Win32_LogicalDisk | 
        Select-Object `
            @{Name='01. DeviceID';Expression={$_.Name}},
            @{Name='02. FileSystem';Expression={$_.FileSystem}},
            @{Name='03. VolumeName';Expression={$_.VolumeName}},
            @{Expression={$_.Size /1Gb -as [int]};Label="04. Total Size (GB)"},
            @{Expression={$_.Freespace / 1Gb -as [int]};Label="05. Free Space (GB)"}
    return $diskinfo
}

Function Collect-Logicaldisk() {
    Param ($head)
    $proc = "Collecting logical disk information"
    Write-Verbose $proc
    $diskinfo = Get-Logicaldisk
    If($null -eq $diskinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $diskinfo
}

#---------------------------------------------------------------------
# Collect volume information
#---------------------------------------------------------------------
Function Get-Volume() {
    $volinfo = Get-WmiObject Win32_Volume | 
        Select-Object `
            @{Name='01. Label';Expression={$_.Label}},
            @{Name='02. Name';Expression={$_.Name}},
            @{Name='03. DeviceID';Expression={$_.DeviceID}},
            @{Name='04. SystemVolume';Expression={$_.SystemVolume}},
            @{Expression={$_.Capacity /1Gb -as [int]};Label="05. Total Size (GB)"},
            @{Expression={$_.Freespace / 1Gb -as [int]};Label="06. Free Space (GB)"}
    return $volinfo
}

Function Collect-Volume() {
    Param ($head)
    $proc = "Collecting volume information"
    Write-Verbose $proc
    $volinfo = Get-Volume
    If($null -eq $volinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $volinfo
}

#---------------------------------------------------------------------
# Collect network interface information
#--------------------------------------------------------------------- 
Function Get-NetworkAdapter() {
    #$nicinfo = @(Get-WmiObject Win32_NetworkAdapter | Where {$_.PhysicalAdapter} |
    $nicinfo = @(Get-WmiObject Win32_NetworkAdapter |
        Select-Object `
            @{Name='Name';Expression={$_.Name}},
            @{Name='AdapterType';Expression={$_.AdapterType}},
            @{Name='MACAddress';Expression={$_.MACAddress}},
            @{Name='ConnectionName';Expression={$_.NetConnectionID}},
            @{Name='Enabled';Expression={$_.NetEnabled}},
            @{Name='Speed';Expression={$_.Speed/1000000}})
    return $nicinfo

}

Function Get-NetworkAdapterConfiguration() {
    $nwinfo = Get-WmiObject Win32_NetworkAdapterConfiguration | Where {$_.IPEnabled} |
        Select-Object `
            @{Name='Description';Expression={$_.Description}},
            @{Name='DHCPServer';Expression={$_.DHCPServer}},
            @{Name='IpAddress';Expression={$_.IpAddress -join '; '}},  
            @{Name='IpSubnet';Expression={$_.IpSubnet -join '; '}},  
            @{Name='DefaultIPgateway';Expression={$_.DefaultIPgateway -join '; '}},  
            @{Name='DNSServerSearchOrder';Expression={$_.DNSServerSearchOrder -join '; '}}
    return $nwinfo
}

Function Get-NetworkAdapterBinding() {
    $nbinfo = Get-NetAdapterBinding -ComponentID ms_tcpip6 |
        Select-Object `
            @{Name='ifDesc';Expression={$_.ifDesc}},
            @{Name='Caption';Expression={$_.Caption}},
            @{Name='Description';Expression={$_.Description}},
            @{Name='ElementName';Expression={$_.ElementName}},
            @{Name='InterfaceDescription';Expression={$_.InterfaceDescription}},
            @{Name='Name';Expression={$_.Name}},
            @{Name='BindName';Expression={$_.BindName}},
            @{Name='ComponentID';Expression={$_.ComponentID}},
            @{Name='DisplayName';Expression={$_.DisplayName}},
            @{Name='Enabled';Expression={$_.Enabled}}
    return $nbinfo
}


Function Join-Networkinterface() {
    param($nicinfo, $nwinfo, $nbinfo)
    $nics = @()
    foreach ($nic in $nwinfo)
    {
        $nicObject = New-Object PSObject

        $connectionname = ($nicinfo | Where {$_.Name -eq $nic.Description}).connectionname
        $nicObject | Add-Member NoteProperty -Name "01. Connection Name" -Value $connectionname

        $name = ($nicinfo | Where {$_.Name -eq $nic.Description}).Name
        $nicObject | Add-Member NoteProperty -Name "02. Adapter Name" -Value $name

        $adapterType = ($nicinfo | Where {$_.Name -eq $nic.Description}).AdapterType
        $nicObject | Add-Member NoteProperty -Name "03. Type" -Value $adapterType

        $macAddress = ($nicinfo | Where {$_.Name -eq $nic.Description}).MACAddress
        $nicObject | Add-Member NoteProperty -Name "04. MAC" -Value $macAddress

        $enabled = ($nicinfo | Where {$_.Name -eq $nic.Description}).Enabled
        $nicObject | Add-Member NoteProperty -Name "05. Enabled" -Value $enabled

        $speed = ($nicinfo | Where {$_.Name -eq $nic.Description}).Speed
        $nicObject | Add-Member NoteProperty -Name "06. Speed (Mbps)" -Value $speed

        $nicObject | Add-Member NoteProperty -Name "07. IPAddress" -Value $nic.IpAddress

        $nicObject | Add-Member NoteProperty -Name "08. IPSubnet" -Value $nic.IpSubnet

        $nicObject | Add-Member NoteProperty -Name "09. DefaultGateway" -Value $nic.DefaultIPgateway

        $nicObject | Add-Member NoteProperty -Name "10. DNSServer" -Value $nic.DNSServerSearchOrder

        $ipv6description = ($nbinfo | Where {$_.InterfaceDescription -eq $nic.Description}).Description
        $nicObject | Add-Member NoteProperty -Name "11. IPv6 Description" -Value $ipv6description

        $ipv6BindName = ($nbinfo | Where {$_.InterfaceDescription -eq $nic.Description}).BindName
        $nicObject | Add-Member NoteProperty -Name "12. IPv6 BindName" -Value $ipv6BindName

        $ipv6enabled = ($nbinfo | Where {$_.InterfaceDescription -eq $nic.Description}).Enabled
        $nicObject | Add-Member NoteProperty -Name "13. IPv6 Enabled" -Value $ipv6enabled

        $nics += $nicObject
    }
    return $nics
}

Function Get-Networkinterface() {
        $nicinfo = Get-NetworkAdapter
        If($null -eq $nicinfo) {
            return
        }
        $nwinfo = Get-NetworkAdapterConfiguration
        If($null -eq $nwinfo) {
            return
        }
        $nbinfo = Get-NetworkAdapterBinding
        If($null -eq $nbinfo) {
            return
        }

        $nics = Join-Networkinterface $nicinfo $nwinfo $nbinfo

        return $nics
}

Function Collect-Networkinterface() {
    Param ($head)
    $proc = "Collecting network interface information"
    Write-Verbose $proc
    $nics = Get-Networkinterface
    If($null -eq $nics) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $nics
}

#---------------------------------------------------------------------
# Collect software information
#---------------------------------------------------------------------
Function Get-Software() {
    $software = Get-WmiObject Win32_Product |
        Where-Object {$_.Name -ne $null} |
        Sort-Object Vendor,Name |
        Select-Object `
            @{Name='01. Vendor';Expression={$_.Vendor}},
            @{Name='02. Name';Expression={$_.Name}},
            @{Name='03. Version';Expression={$_.Version}}
    return $software
}

Function Collect-Software() {
    Param ($head)
    $proc = "Collecting software information"
    Write-Verbose $proc
    $software = Get-Software
    If ($null -eq $software) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $software
}

#---------------------------------------------------------------------
# Collect services information
#---------------------------------------------------------------------	
Function Get-Services() {
    $svs = @()
    foreach ($service in $Services) {
        $service = $service.Trim()
        #$svinfo = Get-WmiObject Win32_Service |
        #    Select-Object Name,StartName,State,StartMode | Where-Object {$_.Name -eq $service}
        $svinfo = Get-Service -Name $service |
            Select-Object Name,DisplayName,Status,StartType
        $svObject = New-Object PSObject

        If ($null -eq $svinfo.Name) {
            $svObject | Add-Member NoteProperty -Name "01. Name" -Value $service
            $svObject | Add-Member NoteProperty -Name "02. DisplayName" -Value "Unknown"
            $svObject | Add-Member NoteProperty -Name "03. Status" -Value "Unknown"
            $svObject | Add-Member NoteProperty -Name "04. StartType" -Value "Unknown"
        } else {
            $svObject | Add-Member NoteProperty -Name "01. Name" -Value $svinfo.Name
            $svObject | Add-Member NoteProperty -Name "02. DisplayName" -Value $svinfo.DisplayName
            $svObject | Add-Member NoteProperty -Name "03. Status" -Value $svinfo.Status
            $svObject | Add-Member NoteProperty -Name "04. StartType" -Value $svinfo.StartType
        }
        $svs += $svObject
    }
    return $svs
}

Function Collect-Services() {
    Param ($head)
    If ($Services.Count -eq 0) {
        return
    }
    $proc = "Collecting services information"
    Write-Verbose $proc
    $svs = Get-Services
    If($null -eq $svs) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $svs
}

#---------------------------------------------------------------------
# Collect firewall information
#---------------------------------------------------------------------	
Function Get-Firewall() {
    param($Firewall)
    $fws = @()

    foreach ($displayName in $Firewall) {
        $displayName = $displayName.Trim()
        $fwsinfo = @(Get-NetFirewallRule -Direction Inbound |
            Where-Object {$_.DisplayName -eq $displayName} |
            Sort-Object DisplayGroup)

        If ($fwsinfo.count -eq 0) {
            If ($operatingMUIlanguages.MUILanguages -eq "ja-JP") {
                Write-Error -Message "Get-NetFirewallRule : プロパティ 'DisplayName' が '$($displayName)' の MSFT_NetFirewallRule オブジェクトが見つかりません。プロパティの値を確認してから再試行してください。"
            } else {
                Write-Error -Message "Get-NetFirewallRule : No MSFT_NetFirewallRule objects found with property 'DisplayName' equal to '$($displayName)'.  Verify the value of the property and retry."
            }
            $fwObject = New-Object PSObject
            $fwObject | Add-Member NoteProperty -Name '01. DisplayName' -Value $displayName
            $fwObject | Add-Member NoteProperty -Name '02. Name' -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name '03. Profile' -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name '04. Enabled' -Value "Unknown"
            $fws += $fwObject
        } else {
            foreach($fwinfo in $fwsinfo) {
                $fwObject = New-Object PSObject
                $fwObject | Add-Member NoteProperty -Name '01. DisplayName' -Value $fwinfo.DisplayName
                $fwObject | Add-Member NoteProperty -Name '02. Name' -Value $fwinfo.Name
                $fwObject | Add-Member NoteProperty -Name '03. Profile' -Value $fwinfo.Profile
                $fwObject | Add-Member NoteProperty -Name '04. Enabled' -Value $fwinfo.Enabled
                $fws += $fwObject
            }
        }
    }
    return $fws
}

Function Collect-Firewall() {
    Param ($head)
    $operatingMUIlanguages = Get-WmiObject Win32_OperatingSystem | Select-Object MUILanguages
    If ($operatingMUIlanguages.MUILanguages -eq "ja-JP") {
        $Firewall = $FirewallJP
    } else {
        $Firewall = $FirewallEN
    }
    If ($Firewall.Count -eq 0) {
        return
    }

    $proc = "Collecting firewall information"
    Write-Verbose $proc
    $fws = Get-Firewall $Firewall
    If($null -eq $fws) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"

    }
    return ObjectToArray $head $fws
}

#---------------------------------------------------------------------
# Collect firewall Inbound ALL information
#---------------------------------------------------------------------
Function Get-FireWallRule() {
    $fwr = Get-NetFireWallRule -Direction Inbound |
        Select-Object InstanceID,Name,DisplayName,Description,Group,DisplayGroup,Enabled,
            Profile,Platform,Direction,Action,EdgeTraversalPolicy,
            LooseSourceMapping,LocalOnlyMapping,Owner
    return $fwr
}

Function Get-FirewallSecurityFilter() {
    $fwsf = Get-NetFirewallSecurityFilter |
        Select-Object InstanceID,LocalUser,RemoteUser,RemoteMachine,
            Authentication,Encryption,OverrideBlockRules
    return $fwsf
}

Function Get-FirewallApplicationFilter() {
    $fwapf = Get-NetFirewallApplicationFilter |
        Select-Object InstanceID,Program,Package
    return $fwapf
}

Function Get-FirewallAddressFilter() {
    $fwadf = Get-NetFirewallAddressFilter |
        Select-Object InstanceID,LocalAddress,RemoteAddress
    return $fwadf
}

Function Get-FirewallPortFilter() {
    #$fwpf = Get-NetFirewallPortFilter |
    #    Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType,DynamicTarget
    $fwpf = Get-NetFirewallPortFilter |
        Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType
    return $fwpf
}

Function Get-FirewallInterfaceFilter() {
    $fwif = Get-NetFirewallInterfaceFilter |
        Select-Object InstanceID,InterfaceAlias
    return  $fwif

}

Function Get-FirewallInterfaceTypeFilter() {
    $fwitf = Get-NetFirewallInterfaceTypeFilter |
        Select-Object InstanceID,InterfaceType
    return  $fwitf
}

Function Get-FirewallServiceFilter() {
    $fwsvf = Get-NetFirewallServiceFilter |
        Select-Object InstanceID,Service
    return $fwsvf
}

Function Join-FirewallInboundALL() {
    param($fwr, $fwsf, $fwapf, $fwadf, $fwpf, $fwif, $fwitf, $fwsvf)
    $fwiall = @()
    foreach ($fw in $fwr) {
        Write-Verbose   "Processing rule `"$($fw.DisplayName)`" ($($fw.Name))"
        $i = 1

        $fwObject = New-Object PSObject
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Name") -Value ([string]$($fw.Name))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayName") -Value ([string]$($fw.DisplayName))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Description") -Value ([string]$($fw.Description))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Group") -Value ([string]$($fw.Group))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayGroup") -Value ([string]$($fw.DisplayGroup))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Enabled") -Value ([string]$($fw.Enabled))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Profile") -Value ([string]$($fw.Profile))

        $platform = StringArrayToList $fw.Platform
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Platform") -Value ([string]$($platform))
        
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Direction") -Value ([string]$($fw.Direction))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Action") -Value ([string]$($fw.Action))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". EdgeTraversalPolicy") -Value ([string]$($fw.EdgeTraversalPolicy))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LooseSourceMapping") -Value ([string]$($fw.LooseSourceMapping))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalOnlyMapping") -Value ([string]$($fw.LocalOnlyMapping))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Owner") -Value ([string]$($fw.Owner))

        $localAddress = ($fwadf | Where {$_.InstanceID -eq $fw.InstanceID}).LocalAddress
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalAddress") -Value ([string]$($localAddress))

        $remoteAddress = ($fwadf | Where {$_.InstanceID -eq $fw.InstanceID}).RemoteAddress
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemoteAddress") -Value ([string]$($remoteAddress))

        $protocol = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).Protocol
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Protocol") -Value ([string]$($protocol))

        $localPort = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).LocalPort
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalPort") -Value ([string]$($localPort))

        $remotePort = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).RemotePort
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemotePort") -Value ([string]$($remotePort))

        $icmpType = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).IcmpType
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IcmpType") -Value ([string]$($icmpType))

        #$dynamicTarget = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).DynamicTarget
        #$fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DynamicTarget") -Value ([string]$($dynamicTarget))

        $program = ($fwapf | Where {$_.InstanceID -eq $fw.InstanceID}).Program
        $program = $program -Replace "$($ENV:SystemRoot.Replace("\","\\"))\\", "%SystemRoot%\" -Replace "$(${ENV:ProgramFiles(x86)}.Replace("\","\\").Replace("(","\(").Replace(")","\)"))\\", "%ProgramFiles(x86)%\" -Replace "$($ENV:ProgramFiles.Replace("\","\\"))\\", "%ProgramFiles%\"
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Program") -Value ([string]$($program)) 

        $package = ($fwapf | Where {$_.InstanceID -eq $fw.InstanceID}).Package
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Package") -Value ([string]$($package))

        $service = ($fwsvf | Where {$_.InstanceID -eq $fw.InstanceID}).Service
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Service") -Value ([string]$($service))

        $interfaceAlias = ($fwif | Where {$_.InstanceID -eq $fw.InstanceID}).InterfaceAlias
        $interfaceAlias = StringArrayToList $interfaceAlias
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InterfaceAlias") -Value ([string]$($interfaceAlias))

        $interfaceType = ($fwitf | Where {$_.InstanceID -eq $fw.InstanceID}).InterfaceType
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InterfaceType") -Value ([string]$($interfaceType))

        $localUser = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).LocalUser
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalUser") -Value ([string]$($localUser))

        $remoteUser = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).RemoteUser
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemoteUser") -Value ([string]$($remoteUser))

        $remoteMachine = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).RemoteMachine
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemoteMachine") -Value ([string]$($remoteMachine))

        $authentication = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).Authentication
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Authentication") -Value ([string]$($authentication))

        $encryption = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).Encryption
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Encryption") -Value ([string]$($encryption))

        $overrideBlockRules = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).OverrideBlockRules
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". OverrideBlockRules") -Value ([string]$($overrideBlockRules))

        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InstanceID") -Value ([string]$($fw.InstanceID))

        $fwiall += $fwObject
    }
    return $fwiall

}

Function Get-FirewallInboundALL() {

    $fwr = Get-FireWallRule
    If($null -eq $fwr) {
        return
    }

    $fwsf = Get-FirewallSecurityFilter
    If($null -eq $fwsf) {
        return
    }

    $fwapf = Get-FirewallApplicationFilter
    If($null -eq $fwapf) {
        return
    }

    $fwadf = Get-FirewallAddressFilter
    If($null -eq $fwadf) {
        return
    }

    $fwpf = Get-FirewallPortFilter
    If($null -eq $fwpf) {
        return
    }   

    $fwif = Get-FirewallInterfaceFilter
    If($null -eq $fwif) {
        return
    }   

    $fwitf = Get-FirewallInterfaceTypeFilter
    If($null -eq $fwitf) {
        return
    } 

    $fwsvf = Get-FirewallServiceFilter
    if($null -eq $fwsvf) {
        return
    }

    $fwiall = Join-FirewallInboundALL $fwr $fwsf $fwapf $fwadf $fwpf $fwif $fwitf $fwsvf
    If($null -eq $fwiall) {
        return
    }

    return $fwiall
}

Function Collect-FirewallInboundALL() {
    $proc = "Collecting firewall Inbound ALL information"
    Write-Verbose $proc

    $fwiall = Get-FirewallInboundALL
    If($null -eq $fwiall) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"

    }
    return $fwiall
}

#---------------------------------------------------------------------
# Collect windows feature information
#---------------------------------------------------------------------	
Function Get-RolesFeatures() {
    If( -not (Get-Command -Name 'Get-WindowsFeature*')) {
        return $null
    }
    $rfinfo = Get-WindowsFeature | Where-Object {$_.Installed} |
        Select-Object `
            @{Name='01. DisplayName';Expression={$_.DisplayName}},
            @{Name='02. Name';Expression={$_.Name}}
    return $rfinfo
}

Function Collect-RolesFeatures() {
    Param ($head)
    $proc = "Collecting windows roles/features information"
    Write-Verbose $proc
    $rfinfo = Get-RolesFeatures
    if ($null -eq $rfinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rfinfo
}

#---------------------------------------------------------------------
# Collect registry information
#---------------------------------------------------------------------	
Function Get-Registry() {
    $rsinfo = @()
    #$registryPath = [ordered]@{
    #    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\CaptureService" = @("Start", "UserServiceFlags")
    #    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\cbdhsvc" = @("Start", "UserServiceFlags")
    #    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\3ware" = @("Start")
    #    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\W32Time\Parameters" = @("Type")
    #}

    foreach ($registryKey in $RegistryPath.keys ) {
        $rs = New-Object PSObject
        $rs | Add-Member NoteProperty -Name "01. RegistryKey" -Value $registryKey
        $i = 2
        foreach ($registryProperty in $RegistryPath[$registryKey]) {
            $registryValue = $null
            $registryValue = Get-ItemPropertyValue -Path "Registry::$($registryKey)" -Name $registryProperty
            If ($null -eq $registryValue) {
                $registryValue = "Unknown"
            }
            $registryProperty = "{0:D2}" -f $i++ + ". $($registryProperty)"
            $rs | Add-Member NoteProperty -Name $registryProperty -Value $registryValue
        }
        $rsinfo += $rs
    }
    return $rsinfo
}

Function Collect-Registry() {
    Param ($head)
    If ($RegistryPath.Count -eq 0) {
        return
    }
    $proc = "Collecting registry information"
    Write-Verbose $proc
    $rsinfo = Get-Registry
    If($null -eq $rsinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rsinfo
}

#---------------------------------------------------------------------
# Collect execution policies information
#---------------------------------------------------------------------	
Function Get-ExecutionPolicies() {
    $epinfo = Get-ExecutionPolicy -List |
        Select-Object `
            @{Name='01. Scope';Expression={$_.Scope}},
            @{Name='02. ExecutionPolicy';Expression={$_.ExecutionPolicy}}
    return $epinfo
}

Function Collect-ExecutionPolicies() {
    Param ($head)
    $proc = "Collecting execution policies information"
    Write-Verbose $proc
    $epinfo = Get-ExecutionPolicies
    If($null -eq $epinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $epinfo
}

#---------------------------------------------------------------------
# Collect hosts file information
#---------------------------------------------------------------------	
Function Get-HostsFile() {
    $pattern = '^(?<IP>\d{1,3}(\.\d{1,3}){3})\s+(?<Host>.+)$'
    $hentries = @()
    $hfinfo = Get-Content $env:SystemRoot\System32\Drivers\etc\hosts
    $hfinfo | ForEach-Object {
        If ($_ -match $pattern) {
            $hostObject = New-Object PSObject
            $hostObject | Add-Member NoteProperty -Name "01. IPAddress" -Value $($Matches.IP)
            $hostObject | Add-Member NoteProperty -Name "02. HostName" -Value $($Matches.Host)
            $hentries += $hostObject
        }
    }
    return $hentries
}

Function Collect-HostsFile() {
    Param ($head)
    $proc = "Collecting hosts file information"
    Write-Verbose $proc
    $hentries = Get-HostsFile
    If($null -eq $hentries) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $hentries
}

#---------------------------------------------------------------------
# Export data to an TXT file
#---------------------------------------------------------------------
Function Export-TxtOutFile () {
    param($outObject, $outFileName)
    $proc = "Export data to an TXT file: $($outFileName)"
    Write-Verbose $proc

    If($null -eq $outObject) {
        return
    }
    
    $outObject | Export-Csv -Path $outFileName -Encoding Default -NoTypeInformation -Delimiter ","

    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

#---------------------------------------------------------------------
# Export data to an XLSX file
#---------------------------------------------------------------------
Function Export-ExcelOutFile () {
    param($outObject, $outFileName)
    $proc = "Export data to an Excel file: $($outFileName)"
    Write-Verbose $proc

    If($null -eq $outObject) {
        return
    }

    #Import module
    Import-Module (Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "psexcel") -Force
    
    $outObject | Export-XLSX -Path $outFileName -Force -Table -TableStyle Light14 -AutoFit

    $objExcel = New-Excel -Path $outFileName
    $workBook = $objExcel | Get-Workbook
    foreach($workSheet in @($workBook.Worksheets)) {
        $totalNoOfRecords = $Worksheet.Dimension.Rows
        $totalNoOfColums =  $Worksheet.Dimension.Colums
        $rowNo, $colSubsubcategory = 1, 3
        $beforeGroupNumber, $groupNumber = -1, 0
        $backgroundColor = "LemonChiffon"
        If ($totalNoOfRecords -gt 1) {
            for($i = 1; $i -le $totalNoOfRecords - 1; $i++) {
                $subsubCategory = $workSheet.Cells.Item($rowNo + $i, $colSubsubcategory).text
                If ([int]::TryParse($subsubCategory, [ref]$groupNumber)) {
                    If ($groupNumber -ne $beforeGroupNumber) {
                        If ($backgroundColor -eq "PaleGreen") {
                            $backgroundColor = "LemonChiffon"
                        } else {
                            $backgroundColor = "PaleGreen"
                        }
                        $beforeGroupNumber = $groupNumber
                    }
                    $workSheet | Format-Cell -StartColumn 1 -EndColumn $totalNoOfColums -StartRow ($rowNo + $i) -EndRow ($rowNo + $i) -BackgroundColor $backgroundColor
                }
            }
        }
        $workSheet | Set-FreezePane -Row 2

    }

    #$objExcel |
    #    Get-WorkSheet |
    #    Format-Cell -StartColumn 1 -EndColumn 1 -Autofit -AutofitMaxWidth 7 -Color DarkRed -AutoFit
    $objExcel | Save-Excel -Close

    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

#---------------------------------------------------------------------
# Export data to an Firewall XLSX file
#---------------------------------------------------------------------
Function Export-FirewallExcelOutFile () {
    param($outObject, $outFileName)
    $proc = "Export data to an Excel file: $($outFileName)"
    Write-Verbose $proc

    If($null -eq $outObject) {
        return
    }

    #Import module
    Import-Module (Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "psexcel") -Force
    
    $outObject | Export-XLSX -Path $outFileName -Force -Table -TableStyle Medium20 -AutoFit
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}
#---------------------------------------------------------------------
# Export data to an Firewall HTML file
#---------------------------------------------------------------------
Function Export-FirewallHTMLOutFile() {
    param($fwiall)
    $proc = "Export data to an HTML file: $($FWHtmlOutfile)"
    Write-Verbose $proc

    If ($null -eq $fwiall) {
        return
    }

    #Import module
    Import-Module (Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "reporthtml") -Force

    $rpt = @()
    $rpt += Get-HTMLOpenPage -TitleText "$($ComputerName) Firewall" -hidelogos
    $rpt += Get-HTMLContentOpen

    $rpt += Get-HTMLContentDataTable -ArrayOfObjects $fwiall

    $rpt += Get-HTMLContentClose
    $rpt += Get-HTMLClosePage
    $rpt | Set-Content -Path $FWHtmlOutfile -Encoding utf8 -Force
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

#---------------------------------------------------------------------
# Export data to an HTML file
#---------------------------------------------------------------------
Function Export-HTMLOutFile() {
    param($CollectServerInfo)
    $proc = "Export data to an HTML file: $($HtmlOutfile)"
    Write-Verbose $proc

    If ($null -eq $CollectServerInfo) {
        return
    }

    #Import module
    Import-Module (Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "reporthtml") -Force

    $CollectServerInfo += New-PSObject "End" "End" "End" "End"

    $rpt = @()
    $rpt += Get-HTMLOpenPage -TitleText "$($ComputerName) Report" -hidelogos
    $Yellow = '$this.Subsubcategory -ne "-" -and $this.Subsubcategory%2 -eq 0'
    $Green = '$this.Subsubcategory -ne "-" -and $this.Subsubcategory%2  -ne 0'

    $categoryName = ""
    $categoryArray = @()

    foreach ($item in $CollectServerInfo) {
        #write-host $item
        #write-host "item: $($item.gettype())"
        If ($item.Category -eq $categoryName) {
            $categoryArray += $item
        } else {
            If ($categoryName -ne "") {
                $rpt += Get-HTMLContentOpen -HeaderText $categoryName
                $listColour = Set-TableRowColor $categoryArray -Yellow $Yellow -Green $Green
                $rpt += Get-HtmlContentTable -ArrayOfObjects $listColour 
                $rpt += Get-HTMLContentClose
                $categoryArray = @()
                $categoryArray += $item
            } else {
                $categoryArray += $item
            }
            $categoryName = $item.Category
        }
    }

    $rpt += Get-HTMLClosePage
    $rpt | Set-Content -Path $HtmlOutfile -Encoding utf8 -Force
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

#---------------------------------------------------------------------
# Collect Server information
#---------------------------------------------------------------------
#---------------------------------------------------------------------
# Main
#--------------------------------------------------------------------
$Error.Clear()

#Import Config common
$Import = Join-Path (Split-Path $MyInvocation.MyCommand.path) "ConfigCommon.ps1"
if( -not(Test-Path $Import)){
    Write-Host ("Unable to import ConfigCommon from $(Split-Path $MyInvocation.MyCommand.path). " +
        'Check error message, or ensure module is present.')
    exit 2
}
. $Import

#Import Html module
#Import-Module (Join-Path (Split-Path $MyInvocation.MyCommand.path) "ReportHtml")


#Initialize
Write-Verbose "=====> Initializing <====="
    
$proc = "Collecting server information"
Write-Verbose $proc
#$Outfile = Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "$($ComputerName).csv"
$i = 1

$CollectServerInfo =  Collect-Computersystem ("{0:D2}" -f $i++ + ". Computer System Information")
$CollectServerInfo += Collect-Operatingsystem ("{0:D2}" -f $i++ +". Operating System Information")
$CollectServerInfo += Collect-physicalmemory ("{0:D2}" -f $i++ + ". Physical Memory Information")
$CollectServerInfo += Collect-Pagefile ("{0:D2}" -f $i++ + ". PageFile Information")
$CollectServerInfo += Collect-Bios ("{0:D2}" -f $i++ + ". BIOS Information")
$CollectServerInfo += Collect-Logicaldisk ("{0:D2}" -f $i++ + ". Logical Disk Information")
$CollectServerInfo += Collect-Volume ("{0:D2}" -f $i++ + ". Volume Information")
$CollectServerInfo += Collect-Networkinterface ("{0:D2}" -f $i++ + ". Network Interface Information")
$CollectServerInfo += Collect-Software ("{0:D2}" -f $i++ + ". Software Information")
$CollectServerInfo += Collect-Services ("{0:D2}" -f $i++ + ". Services Information")
$CollectServerInfo += Collect-Firewall ("{0:D2}" -f $i++ + ". Firewall Information")

$fwiall = Collect-FirewallInboundALL

If ($Excel) {
    Export-FirewallExcelOutFile $fwiall $FWExcelOutfile
} elseif ($Html) {
    Export-FirewallHTMLOutFile $fwiall
} else {
    Export-TxtOutFile $fwiall $FWOutfile
}


$CollectServerInfo += Collect-RolesFeatures ("{0:D2}" -f $i++ + ". Windows Roles and Features Information")
$CollectServerInfo += Collect-Registry ("{0:D2}" -f $i++ + ". Registry Information")
$CollectServerInfo += Collect-ExecutionPolicies ("{0:D2}" -f $i++ + ". Execution Policies Information")
$CollectServerInfo += Collect-HostsFile ("{0:D2}" -f $i++ + ". Hosts File Information")

If ($Excel) {
    Export-ExcelOutFile $CollectServerInfo $ExcelOutfile
} elseif ($Html) {
    Export-HTMLOutFile $CollectServerInfo
} else {
    Export-TxtOutFile $CollectServerInfo $Outfile
}


If(Check-Error -ne 0) {
    Write-Log "Error:" "$($proc)"
} else {
    Write-Log "Info:" "$($proc) - Done"
}

#$CollectServerInfo | ogv
#$fwiall | ogv

#Wrap it up
Write-Verbose "=====> Finished <====="
