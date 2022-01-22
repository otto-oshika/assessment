<#PSScriptInfo

.VERSION 1.0

.GUID cdb62b3a-4255-40d6-803c-b429e8376d94

.AUTHOR XXXX@XXXXXXXXXXXXXXX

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
Server's results are output to CSV file.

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

Function StringArrayToList() {
    param($StringArray)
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

Function Get-RegistryNoNumber() {
    param($RegistryPath)
    $rsinfo = @()

    foreach ($registryKey in $RegistryPath.keys ) {
        $rs = New-Object PSObject
        $rs | Add-Member NoteProperty -Name ("RegistryKey") -Value $registryKey
        foreach ($registryProperty in $RegistryPath[$registryKey]) {
            $registryValue = $null
            $registryValue = Get-ItemPropertyValue -Path "Registry::$($registryKey)" -Name $registryProperty
            If ($null -eq $registryValue) {
                $registryValue = "Unknown"
            }
            $registryProperty = "$($registryProperty)"
            $rs | Add-Member NoteProperty -Name $registryProperty -Value $registryValue
        }
        $rsinfo += $rs
    }
    return $rsinfo
}

Function Get-RegistryNumber() {
    param($RegistryPath)
    $rsinfo = @()

    foreach ($registryKey in $RegistryPath.keys ) {
        $i = 1
        $rs = New-Object PSObject
        $rs | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RegistryKey") -Value $registryKey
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
#---------------------------------------------------------------------
# Log
#---------------------------------------------------------------------
Function Write-Log() {
    Param ($stat, $msg)
    $logdate = Get-Date -Format G
    $logpath = $PSCommandPath | Split-Path -Leaf
    "$($logdate) [$($logpath)]: $($stat) $($msg)" | Out-File -FilePath $Logfile -Append
}

Function Check-Error() {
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
# Collect PowerShell information
#---------------------------------------------------------------------
Function Get-PowerShell() {
    $i = 1
    $psObject = New-Object PSObject
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Username") -Value ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Datetime") -Value $DateStr
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Computername") -Value $env:COMPUTERNAME
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". PSVersion") -Value $PSVersionTable.PSVersion
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". PSEdition") -Value $PSVersionTable.PSEdition
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". PSCompatibleVersions") -Value $PSVersionTable.PSCompatibleVersions
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". BuildVersion") -Value $PSVersionTable.BuildVersion
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". CLRVersion") -Value $PSVersionTable.CLRVersion
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". WSManStackVersion") -Value $PSVersionTable.WSManStackVersion
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". PSRemotingProtocolVersion") -Value $PSVersionTable.PSRemotingProtocolVersion
    $psObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". SerializationVersion") -Value $PSVersionTable.SerializationVersion

    return $psObject
}

Function Collect-PowerShell() {
    Param ($head)
    $proc = "Collecting PowerShell information"
    Write-Verbose $proc
    $psinfo = Get-PowerShell
    If ($null -eq $psinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $psinfo
}

#---------------------------------------------------------------------
# Collect Computer System information
#---------------------------------------------------------------------
Function Get-ComputerSystem() {
    $i = 1
    $csinfo = Get-WmiObject Win32_ComputerSystem |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. Manufacturer';Expression={$_.Manufacturer}},
            @{Name="{0:D2}" -f $i++ + '. Model';Expression={$_.Model}},
            @{Name="{0:D2}" -f $i++ + '. Physical Processors';Expression={$_.NumberOfProcessors}},
            @{Name="{0:D2}" -f $i++ + '. Logical Processors';Expression={$_.NumberOfLogicalProcessors}},
            @{Name="{0:D2}" -f $i++ + '. Total Physical Memory (Gb)';Expression={
                $tpm = $_.TotalPhysicalMemory/1GB;
                    "{0:F0}" -f $tpm
                }
            },
            @{Name="{0:D2}" -f $i++ + '. DnsHostName';Expression={$_.DnsHostName}},
            @{Name="{0:D2}" -f $i++ + '. Domain';Expression={$_.Domain}}
    return $csinfo
}

Function Collect-ComputerSystem() {
    Param ($head)
    $proc = "Collecting Computer System information"
    Write-Verbose $proc
    $csinfo = Get-ComputerSystem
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
# Collect Operating System information
#---------------------------------------------------------------------
Function Get-OperatingSystem() {
    $i = 1
    $osinfo = Get-WmiObject Win32_OperatingSystem | 
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Operating System';Expression={$_.Caption}},
            @{Name="{0:D2}" -f $i++ + '. Architecture';Expression={$_.OSArchitecture}},
            @{Name="{0:D2}" -f $i++ + '. Version';Expression={$_.Version}},
            @{Name="{0:D2}" -f $i++ + '. Organization';Expression={$_.Organization}},
            @{Name="{0:D2}" -f $i++ + '. Install Date';Expression={
                $installdate = [datetime]::ParseExact($_.InstallDate.SubString(0,8),"yyyyMMdd",$null);
                $installdate.ToShortDateString()
                }
            },
            @{Name="{0:D2}" -f $i++ + '. WindowsDirectory';Expression={$_.WindowsDirectory}}
    return $osinfo
}

Function Collect-OperatingSystem() {
    Param ($head)
    $proc = "Collecting Operating System information"
    Write-Verbose $proc
    $osinfo = Get-OperatingSystem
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
# Collect Physical Memory information
#---------------------------------------------------------------------
Function Get-PhysicalMemory() {
    $memorybanks = @()
    $physicalmemoryinfo = @(Get-WmiObject Win32_PhysicalMemory |
        Select-Object DeviceLocator,Manufacturer,Speed,Capacity)
    foreach ($bank in $physicalmemoryinfo) {
        $i = 1
        $memObject = New-Object PSObject
        $memObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Device Locator") -Value $bank.DeviceLocator
        $memObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Manufacturer") -Value $bank.Manufacturer
        $memObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Speed") -Value $bank.Speed
        $memObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Capacity (GB)") -Value ("{0:F0}" -f $bank.Capacity/1GB)
        $memorybanks += $memObject
    }
    return $memorybanks
}

Function Collect-PhysicalMemory() {
    Param ($head)
    $proc = "Collecting Physical Memory information"
    Write-Verbose $proc
    $memorybanks = Get-PhysicalMemory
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
# Collect Pagefile information
#---------------------------------------------------------------------
Function Get-Pagefile() {
    $i = 1
    $pagefileinfo = Get-WmiObject Win32_PageFileUsage |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Pagefile Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. Allocated Size (Mb)';Expression={$_.AllocatedBaseSize}}
    return $pagefileinfo
}

Function Collect-Pagefile() {
    Param ($head)
    $proc = "Collecting Pagefile information"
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
    $i = 1
    $biosinfo = Get-WmiObject Win32_Bios |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Status';Expression={$_.Status}},
            @{Name="{0:D2}" -f $i++ + '. Version';Expression={$_.Version}},
            @{Name="{0:D2}" -f $i++ + '. Manufacturer';Expression={$_.Manufacturer}},
            @{Name="{0:D2}" -f $i++ + '. Release Date';Expression={
                $releasedate = [datetime]::ParseExact($_.ReleaseDate.SubString(0,8),"yyyyMMdd",$null);
                $releasedate.ToShortDateString()
            }},
            @{Name="{0:D2}" -f $i++ + '. Serial Number';Expression={$_.SerialNumber}}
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
# Collect Logical Disk information
#---------------------------------------------------------------------
Function Get-LogicalDisk() {
    $i = 1
    $diskinfo = Get-WmiObject Win32_LogicalDisk | 
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. DeviceID';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. FileSystem';Expression={$_.FileSystem}},
            @{Name="{0:D2}" -f $i++ + '. VolumeName';Expression={$_.VolumeName}},
            @{Expression={$_.Size /1Gb -as [int]};Label="{0:D2}" -f $i++ + ". Total Size (GB)"},
            @{Expression={$_.Freespace / 1Gb -as [int]};Label="{0:D2}" -f $i++ + ". Free Space (GB)"}
    return $diskinfo
}

Function Collect-LogicalDisk() {
    Param ($head)
    $proc = "Collecting Logical Disk information"
    Write-Verbose $proc
    $diskinfo = Get-LogicalDisk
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
# Collect Volume Size information
#---------------------------------------------------------------------
Function Get-VolumeSize() {
    $i = 1
    $volinfo = Get-WmiObject Win32_Volume | 
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Label';Expression={$_.Label}},
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. DeviceID';Expression={$_.DeviceID}},
            @{Name="{0:D2}" -f $i++ + '. SystemVolume';Expression={$_.SystemVolume}},
            @{Expression={$_.Capacity /1Gb -as [int]};Label="05. Total Size (GB)"},
            @{Expression={$_.Freespace / 1Gb -as [int]};Label="06. Free Space (GB)"}
    return $volinfo
}

Function Collect-VolumeSize() {
    Param ($head)
    $proc = "Collecting Volume Size information"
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
# Collect Network Interface information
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
            @{Name='Speed';Expression={$_.Speed/1000000}},
            @{Name='InterfaceIndex';Expression={$_.InterfaceIndex}})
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
            @{Name='DNSHostName';Expression={$_.DNSHostName}},
            @{Name='DNSDomainSuffixSearchOrder';Expression={$_.DNSDomainSuffixSearchOrder -join '; '}},
            @{Name='DNSServerSearchOrder';Expression={$_.DNSServerSearchOrder -join '; '}},
            @{Name='FullDNSRegistrationEnabled';Expression={$_.FullDNSRegistrationEnabled}},
            @{Name='DomainDNSRegistrationEnabled';Expression={$_.DomainDNSRegistrationEnabled}},
            @{Name='TcpipNetbiosOptions';Expression={$_.TcpipNetbiosOptions}},
            @{Name='InterfaceIndex';Expression={$_.InterfaceIndex}}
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

Function Get-NetworkIPInterface() {
    $niinfo = Get-NetIPInterface | Where-Object {$_.AddressFamily -eq "IPv4"} |
        Select-Object `
            @{Name='ifIndex';Expression={$_.ifIndex}},
            @{Name='InterfaceIndex';Expression={$_.InterfaceIndex}},
            @{Name='ifAlias ';Expression={$_.ifAlias}},
            @{Name='InterfaceAlias';Expression={$_.InterfaceAlias}},
            @{Name='ConnectionState';Expression={$_.ConnectionState}},
            @{Name='Dhcp';Expression={$_.Dhcp}},
            @{Name='AutomaticMetric';Expression={$_.AutomaticMetric }},
            @{Name='InterfaceMetric';Expression={$_.InterfaceMetric}},
            @{Name='AddressFamily';Expression={$_.AddressFamily}}
    return $niinfo
}


Function Join-NetworkInterface() {
    param($nicinfo, $nwinfo, $nbinfo, $niinfo)
    $nics = @()
    foreach ($nic in $nwinfo)
    {
        $i = 1
        $nicObject = New-Object PSObject

        $connectionname = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).connectionname
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Connection Name") -Value $connectionname

        $name = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).Name
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Adapter Name") -Value $name

        $adapterType = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).AdapterType
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Type") -Value $adapterType

        $macAddress = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).MACAddress
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". MAC") -Value $macAddress

        $enabled = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).Enabled
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Enabled") -Value $enabled

        $speed = ($nicinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).Speed
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Speed (Mbps)") -Value $speed

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPAddress") -Value $nic.IpAddress

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPSubnet") -Value $nic.IpSubnet

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DefaultGateway") -Value $nic.DefaultIPgateway

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DNSHostName") -Value $nic.DNSHostName

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DNSDomainSuffixSearchOrder") -Value $nic.DNSDomainSuffixSearchOrder

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DNSServerSearchOrder") -Value $nic.DNSServerSearchOrder

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". FullDNSRegistrationEnabled") -Value $nic.FullDNSRegistrationEnabled

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DomainDNSRegistrationEnabled") -Value $nic.DomainDNSRegistrationEnabled

        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". TcpipNetbiosOptions") -Value $nic.TcpipNetbiosOptions

        $ipv6BindName = ($nbinfo | Where {$_.InterfaceDescription -eq $nic.Description}).BindName
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv6 BindName") -Value $ipv6BindName

        $ipv6enabled = ($nbinfo | Where {$_.InterfaceDescription -eq $nic.Description}).Enabled
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv6 Enabled") -Value $ipv6enabled

        $connectionState = ($niinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).ConnectionState
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv4 ConnectionState") -Value $connectionState

        $interfaceMetric = ($niinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).InterfaceMetric
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv4 InterfaceMetric") -Value $interfaceMetric

        $automaticMetric = ($niinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).AutomaticMetric
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv4 AutomaticMetric") -Value $automaticMetric

        $dhcp = ($niinfo | Where {$_.InterfaceIndex -eq $nic.InterfaceIndex}).Dhcp
        $nicObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IPv4 Dhcp") -Value $dhcp

        $nics += $nicObject
    }
    return $nics
}

Function Get-NetworkInterface() {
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
        $niinfo = Get-NetworkIPInterface
        If($null -eq $niinfo) {
            return
        }

        $nics = Join-NetworkInterface $nicinfo $nwinfo $nbinfo $niinfo

        return $nics
}

Function Add-DNSMemo() {
    param($nicsArray)
    foreach($nics in $nicsArray) {
        If($nics.Category -like "*Network Interface Information" -and $nics.SubCategory -like "*DNSServer*" -and 
            (-not [string]::IsNullOrEmpty($nics.Value))) {
            
            $DNSServers = $nics.Value -split "; "

            $dnsEnvironment = @()
            foreach($DNSServer in $DNSServers) {
                $dnsSearch = "Unknown"
                foreach($key in $DNSServerSearchOrder.keys) {
                    If($DNSServerSearchOrder[$key].Contains($DNSServer)) {
                        $dnsSearch = $key
                        break
                    }
                }
                $dnsEnvironment += $dnsSearch
            }
            $nics.Remarks += $dnsEnvironment -join '; '
        }

    }
    return $nicsArray
}

Function Collect-NetworkInterface() {
    Param ($head)
    $proc = "Collecting Network Interface information"
    Write-Verbose $proc
    $nics = Get-NetworkInterface
    If($null -eq $nics) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $nicsArray = Add-DNSMemo (ObjectToArray $head $nics)

    return $nicsArray
}

#---------------------------------------------------------------------
# Collect Teaming information
#---------------------------------------------------------------------
Function Get-NetworkLbfoTeam() {
    $i = 1
    $nltinfo = @(Get-NetLbfoTeam |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. Members';Expression={$_.Members -join '; '}},
            @{Name="{0:D2}" -f $i++ + '. TeamingMode';Expression={$_.TeamingMode}},
            @{Name="{0:D2}" -f $i++ + '. LoadBalancingAlgorithm';Expression={$_.LoadBalancingAlgorithm}},
            @{Name="{0:D2}" -f $i++ + '. Status';Expression={$_.Status}})
    return $nltinfo
}

Function Get-NetworkLbfoTeamMember() {
    $i = 1
    $nltminfo = Get-NetLbfoTeamMember |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. InterfaceDescription';Expression={$_.InterfaceDescription}},
            @{Name="{0:D2}" -f $i++ + '. Team';Expression={$_.Team}},
            @{Name="{0:D2}" -f $i++ + '. OperationalStatus';Expression={$_.OperationalStatus}},
            @{Name="{0:D2}" -f $i++ + '. InterfaceDescription';Expression={$_.InterfaceDescription}},
            @{Name="{0:D2}" -f $i++ + '. TransmitLinkSpeed';Expression={$_.TransmitLinkSpeed}},
            @{Name="{0:D2}" -f $i++ + '. ReceiveLinkSpeed';Expression={$_.ReceiveLinkSpeed}}
    return $nltminfo
}

Function Join-NetLbfoTeam() {
    param($nltinfo, $nltminfo)
    $ntinfo = @()
    foreach ($nlt in $nltinfo)
    {
        $i = 1
        $nltObject = New-Object PSObject
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Name") -Value $nlt.Name
        #$nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Members") -Value $nlt.Members
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". TeamingMode") -Value $nlt.TeamingMode
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LoadBalancingAlgorithm") -Value $nlt.LoadBalancingAlgorithm
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Status") -Value $nlt.Status


        $members = ($nltminfo | Where {$_.Team -eq $nlt.Name}).Name -join '; '
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Members") -Value $members

        $operationalStatus = ($nltminfo | Where {$_.Team -eq $nlt.Name}).OperationalStatus -join '; '
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". OperationalStatus") -Value $operationalStatus

        $transmitLinkSpeed = ($nltminfo | Where {$_.Team -eq $nlt.Name}).TransmitLinkSpeed -join '; '
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". TransmitLinkSpeed") -Value $transmitLinkSpeed

        $receiveLinkSpeed = ($nltminfo | Where {$_.Team -eq $nlt.Name}).ReceiveLinkSpeed -join '; '
        $nltObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ReceiveLinkSpeed") -Value $receiveLinkSpeed

        $ntinfo += $nltObject
    }
    return $ntinfo
}

Function Get-NetworkTeaming() {
    $nltinfo = Get-NetLbfoTeam
    If ($null -eq $nltinfo) {
        return
    }
    $nltminfo = Get-NetLbfoTeamMember
    If ($null -eq $nltminfo) {
        return
    }
    $ntinfo = Join-NetLbfoTeam $nltinfo $nltminfo

    return $ntinfo
}


Function Collect-NetworkTeaming() {
    Param ($head)
    $proc = "Collecting Teaming information"
    Write-Verbose $proc
    $ntinfo = Get-NetworkTeaming
    If ($null -eq $ntinfo) {
        return
    }

    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $ntinfo
}

#---------------------------------------------------------------------
# Collect Current Network Place Type information
#---------------------------------------------------------------------
Function Get-NetworkConnectionProfile() {
    $i = 1
    $ncpinfo = Get-NetConnectionProfile |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. InterfaceAlias';Expression={$_.InterfaceAlias}},
            @{Name="{0:D2}" -f $i++ + '. NetworkCategory';Expression={$_.NetworkCategory}}
    return $ncpinfo
}

Function Collect-NetworkConnectionProfile() {
    Param ($head)
    $proc = "Collecting Current Network Place Type information"
    Write-Verbose $proc
    $ncpinfo = Get-NetworkConnectionProfile
    If ($null -eq $ncpinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $ncpinfo
}

#---------------------------------------------------------------------
# Collect Network Place Type Local Security Policy information
#---------------------------------------------------------------------
Function Get-NetworkPlaceTypeLocalSecurityPolicy() {
    $nptlspinfo = @()
    Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\NetworkList\Profiles' |
        ForEach-Object{
            $i = 1
            $nptlspObject = New-Object PSObject
            $nptlspObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ProfileName") -Value $_.GetValue("ProfileName")
            $nptlspObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Category") -Value $_.GetValue("Category")
            $nptlspinfo += $nptlspObject
        }
    return $nptlspinfo
}

Function Add-LocalSecurityPolicyCagegoryMemo() {
    param($nptlsArray)
    foreach($nptlsp in $nptlsArray) {
        If($nptlsp.Category -like "*Network Place Type Local Security Policy Information" -and $nptlsp.SubCategory -like "*Category*" -and
            (-not [string]::IsNullOrEmpty($nptlsp.Value))) {
            switch ($nptlsp.Value) {
                0 {$nptlsp.Remarks = "Public(sharing disabled)"}
                1 {$nptlsp.Remarks = "Private(home, sharing enabled)"}
                2 {$nptlsp.Remarks = "Domain(AD, sharing enabled)"}
                default {$nptlsp.Remarks = "Unknown"}
            }
        } 
    }
    return $nptlsArray
}

Function Collect-NetworkPlaceTypeLocalSecurityPolicy() {
    Param ($head)
    $proc = "Collecting Network Place Type Local Security Policy information"
    Write-Verbose $proc
    $nptlspinfo = Get-NetworkPlaceTypeLocalSecurityPolicy
    If ($null -eq $nptlspinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    $nptlspArray = Add-LocalSecurityPolicyCagegoryMemo (ObjectToArray $head $nptlspinfo)

    return $nptlspArray
}

#---------------------------------------------------------------------
# Collect Network Speed & Duplex information
#---------------------------------------------------------------------
Function Get-NetworkSpeedAndDuplex() {
    $i = 1
    $nsdinfo = Get-NetAdapterAdvancedProperty | Where-Object {$_.DisplayName -match 'Link Speed & Duplex'} |
        Sort-Object {$_.DisplayName} | 
            Select-Object `
                @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
                @{Name="{0:D2}" -f $i++ + '. DisplayName';Expression={$_.DisplayName}},
                @{Name="{0:D2}" -f $i++ + '. DisplayValue';Expression={$_.DisplayValue}}
    return $nsdinfo
}

Function Collect-NetworkSpeedAndDuplex() {
    Param ($head)
    $proc = "Collecting Network Speed & Duplex information"
    Write-Verbose $proc
    $nsdinfo = Get-NetworkSpeedAndDuplex
    If ($null -eq $nsdinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $nsdinfo
}

#---------------------------------------------------------------------
# Collect Software information
#---------------------------------------------------------------------
Function Get-Software() {
    $i = 1
    $software = Get-WmiObject Win32_Product |
        Where-Object {$_.Name -ne $null} |
        Sort-Object Vendor,Name |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Vendor';Expression={$_.Vendor}},
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. Version';Expression={$_.Version}}
    return $software
}

Function Collect-Software() {
    Param ($head)
    $proc = "Collecting Software information"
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
# Collect Services information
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
        $i = 1
        If ($null -eq $svinfo.Name) {
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Name") -Value $service
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayName") -Value "Unknown"
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Status") -Value "Unknown"
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". StartType") -Value "Unknown"
        } else {
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Name") -Value $svinfo.Name
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayName") -Value $svinfo.DisplayName
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Status") -Value $svinfo.Status
            $svObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". StartType") -Value $svinfo.StartType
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
    $proc = "Collecting Services information"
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
# Collect Firewall information
#---------------------------------------------------------------------
Function Get-FirewallApplicationFilter() {
    $fwapf = Get-NetFirewallApplicationFilter |
        Select-Object InstanceID,Program,Package
    return $fwapf
}

Function Get-FirewallPortFilter() {
    #$fwpf = Get-NetFirewallPortFilter |
    #    Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType,DynamicTarget
    $fwpf = Get-NetFirewallPortFilter |
        Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType
    return $fwpf
}

Function Get-FireWallRule() {
    param($displayName)
    $fwr = @(Get-NetFirewallRule -Direction Inbound |
            Where-Object {$_.DisplayName -eq $displayName} |
            Sort-Object DisplayGroup)
    return $fwr
}

Function Join-Firewall() {
    param($fwinfo, $fwapf, $fwpf)
    $i = 1
    $fwObject = New-Object PSObject
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. DisplayName') -Value $fwinfo.DisplayName
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Name') -Value $fwinfo.Name
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Enabled') -Value $fwinfo.Enabled

    $program = ($fwapf | Where {$_.InstanceID -eq $fwinfo.InstanceID}).Program
    $program = $program -Replace "$($ENV:SystemRoot.Replace("\","\\"))\\", "%SystemRoot%\" -Replace "$(${ENV:ProgramFiles(x86)}.Replace("\","\\").Replace("(","\(").Replace(")","\)"))\\", "%ProgramFiles(x86)%\" -Replace "$($ENV:ProgramFiles.Replace("\","\\"))\\", "%ProgramFiles%\"
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Program") -Value ([string]$($program)) 

    $protocol = ($fwpf | Where {$_.InstanceID -eq $fwinfo.InstanceID}).Protocol
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Protocol") -Value ([string]$($protocol))

    $localPort = ($fwpf | Where {$_.InstanceID -eq $fwinfo.InstanceID}).LocalPort
    $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalPort") -Value ([string]$($localPort))

    return $fwObject
}

Function Get-Firewall() {
    param($Firewall)
    $fws = @()

    $fwapf = Get-FirewallApplicationFilter
    If($null -eq $fwapf) {
        return
    }

    $fwpf = Get-FirewallPortFilter
    If($null -eq $fwpf) {
        return
    }

    foreach ($displayName in $Firewall) {
        $displayName = $displayName.Trim()
        $fwr = Get-FireWallRule $displayName
 
        If ($fwr.count -eq 0) {
            If ($operatingMUIlanguages.MUILanguages -eq "ja-JP") {
                Write-Error -Message "Get-NetFirewallRule : プロパティ 'DisplayName' が '$($displayName)' の MSFT_NetFirewallRule オブジェクトが見つかりません。プロパティの値を確認してから再試行してください。"
            } else {
                Write-Error -Message "Get-NetFirewallRule : No MSFT_NetFirewallRule objects found with property 'DisplayName' equal to '$($displayName)'.  Verify the value of the property and retry."
            }
            $i = 1
            $fwObject = New-Object PSObject
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. DisplayName') -Value $displayName
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Name') -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Enabled') -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Program') -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Protocol') -Value "Unknown"
            $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. LocalPort') -Value "Unknown"

            $fws += $fwObject
        } else {
            foreach($fwinfo in $fwr) {
                $fws += Join-Firewall $fwinfo $fwapf $fwpf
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
Function Get-FireWallRuleInboundALL() {
    $fwr = Get-NetFireWallRule -Direction Inbound |
        Select-Object InstanceID,Name,DisplayName,Description,Group,DisplayGroup,Enabled,
            Profile,Platform,Direction,Action,EdgeTraversalPolicy,
            LooseSourceMapping,LocalOnlyMapping,Owner
    return $fwr
}

Function Get-FirewallSecurityFilterInboundALL() {
    $fwsf = Get-NetFirewallSecurityFilter |
        Select-Object InstanceID,LocalUser,RemoteUser,RemoteMachine,
            Authentication,Encryption,OverrideBlockRules
    return $fwsf
}

Function Get-FirewallApplicationFilterInboundALL() {
    $fwapf = Get-NetFirewallApplicationFilter |
        Select-Object InstanceID,Program,Package
    return $fwapf
}

Function Get-FirewallAddressFilterInboundALL() {
    $fwadf = Get-NetFirewallAddressFilter |
        Select-Object InstanceID,LocalAddress,RemoteAddress
    return $fwadf
}

Function Get-FirewallPortFilterInboundALL() {
    #$fwpf = Get-NetFirewallPortFilter |
    #    Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType,DynamicTarget
    $fwpf = Get-NetFirewallPortFilter |
        Select-Object InstanceID,Protocol,LocalPort,RemotePort,IcmpType
    return $fwpf
}

Function Get-FirewallInterfaceFilterInboundALL() {
    $fwif = Get-NetFirewallInterfaceFilter |
        Select-Object InstanceID,InterfaceAlias
    return  $fwif

}

Function Get-FirewallInterfaceTypeFilterInboundALL() {
    $fwitf = Get-NetFirewallInterfaceTypeFilter |
        Select-Object InstanceID,InterfaceType
    return  $fwitf
}

Function Get-FirewallServiceFilterInboundALL() {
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
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Direction") -Value ([string]$($fw.Direction))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Name") -Value ([string]$($fw.Name))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayName") -Value ([string]$($fw.DisplayName))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Description") -Value ([string]$($fw.Description))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Group") -Value ([string]$($fw.Group))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DisplayGroup") -Value ([string]$($fw.DisplayGroup))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Profile") -Value ([string]$($fw.Profile))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Enabled") -Value ([string]$($fw.Enabled))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Action") -Value ([string]$($fw.Action))

        $overrideBlockRules = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).OverrideBlockRules
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". OverrideBlockRules") -Value ([string]$($overrideBlockRules))

        $program = ($fwapf | Where {$_.InstanceID -eq $fw.InstanceID}).Program
        $program = $program -Replace "$($ENV:SystemRoot.Replace("\","\\"))\\", "%SystemRoot%\" -Replace "$(${ENV:ProgramFiles(x86)}.Replace("\","\\").Replace("(","\(").Replace(")","\)"))\\", "%ProgramFiles(x86)%\" -Replace "$($ENV:ProgramFiles.Replace("\","\\"))\\", "%ProgramFiles%\"
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Program") -Value ([string]$($program)) 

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

        $remoteUser = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).RemoteUser
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemoteUser") -Value ([string]$($remoteUser))

        $remoteMachine = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).RemoteMachine
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". RemoteMachine") -Value ([string]$($remoteMachine))

        $localUser = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).LocalUser
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalUser") -Value ([string]$($localUser))

        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Owner") -Value ([string]$($fw.Owner))

        $package = ($fwapf | Where {$_.InstanceID -eq $fw.InstanceID}).Package
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Package") -Value ([string]$($package))

        $platform = StringArrayToList $fw.Platform
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Platform") -Value ([string]$($platform))
        
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". EdgeTraversalPolicy") -Value ([string]$($fw.EdgeTraversalPolicy))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LooseSourceMapping") -Value ([string]$($fw.LooseSourceMapping))
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LocalOnlyMapping") -Value ([string]$($fw.LocalOnlyMapping))

        $icmpType = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).IcmpType
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". IcmpType") -Value ([string]$($icmpType))

        #$dynamicTarget = ($fwpf | Where {$_.InstanceID -eq $fw.InstanceID}).DynamicTarget
        #$fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DynamicTarget") -Value ([string]$($dynamicTarget))

        $service = ($fwsvf | Where {$_.InstanceID -eq $fw.InstanceID}).Service
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Service") -Value ([string]$($service))

        $interfaceAlias = ($fwif | Where {$_.InstanceID -eq $fw.InstanceID}).InterfaceAlias
        $interfaceAlias = StringArrayToList $interfaceAlias
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InterfaceAlias") -Value ([string]$($interfaceAlias))

        $interfaceType = ($fwitf | Where {$_.InstanceID -eq $fw.InstanceID}).InterfaceType
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InterfaceType") -Value ([string]$($interfaceType))

        $authentication = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).Authentication
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Authentication") -Value ([string]$($authentication))

        $encryption = ($fwsf | Where {$_.InstanceID -eq $fw.InstanceID}).Encryption
        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Encryption") -Value ([string]$($encryption))

        $fwObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". InstanceID") -Value ([string]$($fw.InstanceID))

        $fwiall += $fwObject
    }
    return $fwiall

}

Function Get-FirewallInboundALL() {

    $fwr = Get-FireWallRuleInboundALL
    If($null -eq $fwr) {
        return
    }

    $fwsf = Get-FirewallSecurityFilterInboundALL
    If($null -eq $fwsf) {
        return
    }

    $fwapf = Get-FirewallApplicationFilterInboundALL
    If($null -eq $fwapf) {
        return
    }

    $fwadf = Get-FirewallAddressFilterInboundALL
    If($null -eq $fwadf) {
        return
    }

    $fwpf = Get-FirewallPortFilterInboundALL
    If($null -eq $fwpf) {
        return
    }   

    $fwif = Get-FirewallInterfaceFilterInboundALL
    If($null -eq $fwif) {
        return
    }   

    $fwitf = Get-FirewallInterfaceTypeFilterInboundALL
    If($null -eq $fwitf) {
        return
    } 

    $fwsvf = Get-FirewallServiceFilterInboundALL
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
    $proc = "Collecting Firewall Inbound ALL information"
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
# Collect Eventlog Setting information
#---------------------------------------------------------------------
Function Get-EventlogList() {
    $i = 1
    $elinfo = Get-Eventlog -List | Where-Object {$_.Log -eq "Application" -or $_.Log -eq "Security" -or $_.Log -eq "System"} |
        Select-Object Log, MaximumKilobytes, MinimumRetentionDays, OverflowAction
    return $elinfo
}

Function Get-EventlogFile() {
    $i = 1
    $efinfo = Get-WmiObject Win32_NTEventLogFile |
        Where-Object {$_.FileName -eq "Application" -or $_.FileName -eq "Security" -or $_.FileName -eq "System"} |
        Select-Object FileName, Caption
    return $efinfo
}

Function Join-EventlogSetting() {
    param($elinfo, $efinfo)
    $esinfo = @()
    foreach ($el in $elinfo) {
        $i = 1
        $esObject = New-Object PSObject
        $esObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Log') -Value $el.Log
        $esObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. MaximumKilobytes') -Value $el.MaximumKilobytes
        $esObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. MinimumRetentionDays') -Value $el.MinimumRetentionDays
        $esObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. OverflowAction') -Value $el.OverflowAction

        $caption = ($efinfo | Where {$_.FileName -eq $el.Log}).Caption
        $esObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + '. Caption') -Value $caption
        $esinfo += $esObject
    }
    return $esinfo
}

Function Get-EventlogSetting() {
    $elinfo = Get-EventlogList
    If ($null -eq $elinfo) {
        return
    }
    $efinfo = Get-EventlogFile
    If ($null -eq $efinfo) {
        return
    }

    return (Join-EventlogSetting $elinfo $efinfo)
}

Function Collect-EventlogSetting() {
    Param ($head)
    $proc = "Collecting Eventlog Setting information"
    Write-Verbose $proc
    $esinfo = Get-EventlogSetting
    If ($null -eq $esinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $esinfo
}

#---------------------------------------------------------------------
# Collect Power Plan information
#---------------------------------------------------------------------	
Function Get-PowerPlan() {
    $i = 1
    $ppinfo = Get-CimInstance -Namespace root\cimv2\power -ClassName win32_powerplan |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Description';Expression={$_.Description}},
            @{Name="{0:D2}" -f $i++ + '. ElementName';Expression={$_.ElementName}},
            @{Name="{0:D2}" -f $i++ + '. IsActive';Expression={$_.IsActive}}
    return $ppinfo
}

Function Collect-PowerPlan() {
    Param ($head)
    $proc = "Collecting Power Plan information"
    Write-Verbose $proc
    $ppinfo = Get-PowerPlan
    If($null -eq $ppinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $ppinfo
}

#---------------------------------------------------------------------
# Collect Password Policy Setting information
#---------------------------------------------------------------------	
Function Get-PasswordPolicySetting() {
    $i = 1
    $ppsinfo = Get-WmiObject Win32_UserAccount -Filter 'LocalAccount=True' |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Caption';Expression={$_.Caption}},
            @{Name="{0:D2}" -f $i++ + '. PasswordExpires';Expression={$_.PasswordExpires}},
            @{Name="{0:D2}" -f $i++ + '. LocalAccount';Expression={$_.LocalAccount}}
    return $ppsinfo
}

Function Collect-PasswordPolicySetting() {
    Param ($head)
    $proc = "Collecting Password Policy Setting information"
    Write-Verbose $proc
    $ppsinfo = Get-PasswordPolicySetting
    If($null -eq $ppsinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $ppsinfo
}

#---------------------------------------------------------------------
# Collect Local Security Policy Password information
#---------------------------------------------------------------------	
Function Get-LocalSecurityPolicyPassword() {
    $i = 1
    $commandData = Invoke-Expression "net accounts"
    $lsppinfo = New-Object PSObject
    foreach ($data in $commandData) {
        If ([string]::IsNullOrEmpty($data) -or (-not $data.Contains(":"))) {
            continue
        }
        $key, $value = $data.Split(":").Trim()
        $lsppinfo | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". $($key)") -Value $value
    }
    return $lsppinfo
}

Function Collect-LocalSecurityPolicyPassword() {
    Param ($head)
    $proc = "Collecting Local Security Policy Password information"
    Write-Verbose $proc
    $lsppinfo = Get-LocalSecurityPolicyPassword
    If($null -eq $lsppinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $lsppinfo
}

#---------------------------------------------------------------------
# Collect Windows OS License / KMS information
#---------------------------------------------------------------------
Function Get-SoftwareLicensingProduct() {
    $i = 1
    $slpinfo = Get-CimInstance -ClassName SoftwareLicensingProduct | 
        Where-Object {$_.PartialProductKey} |
            Select-Object LicenseFamily, LicenseStatus
    return $slpinfo
}

Function Get-SoftwareLicensingService() {
    $slsinfo = Get-WmiObject -Class SoftwareLicensingService |
        Select-Object KeyManagementServiceMachine,DiscoveredKeyManagementServiceMachineIpAddress
    return $slsinfo
}

Function Join-WindowsOSLicenseKMS() {
    param($slpinfo, $slsinfo)
    $i = 1
    $wolkinfo = New-Object PSObject
    $wolkinfo | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LicenseFamily") -Value $slpinfo.LicenseFamily
    $wolkinfo | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". LicenseStatus") -Value $slpinfo.LicenseStatus
    $wolkinfo | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". KeyManagementServiceMachine") -Value $slsinfo.KeyManagementServiceMachine
    $wolkinfo | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". DiscoveredKeyManagementServiceMachineIpAddress") -Value $slsinfo.DiscoveredKeyManagementServiceMachineIpAddress
    return $wolkinfo
}

Function Get-WindowsOSLicenseKMS() {
    $slpinfo = Get-SoftwareLicensingProduct
    If ($null -eq $slpinfo) {
        return
    }
    $slsinfo = Get-SoftwareLicensingService
    If ($null -eq $slsinfo) {
        return
    }
    $wolkinfo = Join-WindowsOSLicenseKMS $slpinfo $slsinfo

    return $wolkinfo
}

Function Collect-WindowsOSLicenseKMS() {
    Param ($head)
    $proc = "Collecting Windows OS License / KMS information"
    Write-Verbose $proc
    $wolkinfo = Get-WindowsOSLicenseKMS
    If ($null -eq $wolkinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $wolkinfo
}

#---------------------------------------------------------------------
# Collect ScreenSaver Setting information
#---------------------------------------------------------------------
Function Get-ScreenSaverSetting() {
    $i = 1
    $sssinfo = Get-WmiObject Win32_Desktop |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Name';Expression={$_.Name}},
            @{Name="{0:D2}" -f $i++ + '. ScreenSaverActive';Expression={$_.ScreenSaverActive}},
            @{Name="{0:D2}" -f $i++ + '. ScreenSaverTimeout';Expression={$_.ScreenSaverTimeout}}
    return $sssinfo
}

Function Collect-ScreenSaverSetting() {
    Param ($head)
    $proc = "Collecting ScreenSaver Setting information"
    Write-Verbose $proc
    $sssinfo = Get-ScreenSaverSetting
    If ($null -eq $sssinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $sssinfo
}

#---------------------------------------------------------------------
# Collect Keyboard Input Setting information
#---------------------------------------------------------------------
Function Get-KeyboardInputSetting() {
    $i = 1
    $kisinfo = Get-WinLanguageBarOption |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. IsLegacySwitchingMode';Expression={$_.IsLegacySwitchingMode}}
    return $kisinfo
}

Function Collect-KeyboardInputSetting() {
    Param ($head)
    $proc = "Collecting Keyboard Input Setting information"
    Write-Verbose $proc
    $kisinfo = Get-KeyboardInputSetting
    If ($null -eq $kisinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $kisinfo
}

#---------------------------------------------------------------------
# Collect Windows Roles and Features information
#---------------------------------------------------------------------	
Function Get-RolesFeatures() {
    If( -not (Get-Command -Name 'Get-WindowsFeature*')) {
        return $null
    }
    $i = 1
    $rfinfo = Get-WindowsFeature | Where-Object {$_.Installed} |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. DisplayName';Expression={"　　"*([int]$_.Depth-1) + "[X] " + $_.DisplayName}}
            #@{Name="{0:D2}" -f $i++ + '. Name';Expression={"　　"*([int]$_.Depth) + $_.Name}}
    return $rfinfo
}

Function Collect-RolesFeatures() {
    Param ($head)
    $proc = "Collecting Windows Roles and Features information"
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
# Collect Registry ServerManager at Logon information
#---------------------------------------------------------------------
Function Get-RegistryServerManagerLogon() {
    $registryServerManagerPath = [ordered]@{
        #"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\ServerManager" = @("PSParentPath", "PSChildName", "DoNotOpenServerManagerAtLogon")
        "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\ServerManager" = @("DoNotOpenServerManagerAtLogon")
    }
    return Get-RegistryNumber $registryServerManagerPath
}

Function Collect-RegistryServerManagerLogon() {
    Param ($head)
    $proc = "Collecting Registry ServerManager at Logon information"
    Write-Verbose $proc
    $rsmlinfo = Get-RegistryServerManagerLogon
    If ($null -eq $rsmlinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rsmlinfo
}

#---------------------------------------------------------------------
# Collect Registry RDP information
#---------------------------------------------------------------------
Function Get-RegistryRDP() {
    $registryRegistryRDPPath = [ordered]@{
        #"HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server" = @("PSChildName", "fSingleSessionPerUser", "fDenyTSConnections")
        "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server" = @("fSingleSessionPerUser", "fDenyTSConnections")
        "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server\WinStations\RDP-Tcp" = @("UserAuthentication")
    }
    return Get-RegistryNumber $registryRegistryRDPPath
}

Function Collect-RegistryRDP() {
    Param ($head)
    $proc = "Collecting Registry RDP information"
    Write-Verbose $proc
    $rrinfo = Get-RegistryRDP
    If ($null -eq $rrinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rrinfo
}

#---------------------------------------------------------------------
# Collect Registry NTP information
#---------------------------------------------------------------------
Function Get-RegistryNTP() {
    $registryNTPPath = [ordered]@{
        #"HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\W32Time\Parameters" = @("PSParentPath", "PSChildName", "Type", "NtpServer")
        "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\W32Time\Parameters" = @("Type", "NtpServer")
    }
    return Get-RegistryNumber $registryNTPPath
}

Function Add-NTTypeMemo() {
    param($rntpArray)
    foreach($rntp in $rntpArray) {
        If($rntp.Category -like "*Registry NTP Information" -and $rntp.SubCategory -like "*Type" -and 
            (-not [string]::IsNullOrEmpty($rntp.Value))) {
            switch ($rntp.Value) {
                "NoSync" {$rntp.Remarks = "No sync of time."}
                "NT5DS" {$rntp.Remarks = "get actual time from domain controller."}
                "NTP" {$rntp.Remarks = "sync time form a internal or external time server."}
                "AllSync" {$rntp.Remarks = "Sync with domain servers or NTP servers."}
                default {$rntp.Remarks = "Unknown"}
            }
        }
    }
    return $rntpArray
}

Function Collect-RegistryNTP() {
    Param ($head)
    $proc = "Collecting Registry NTP information"
    Write-Verbose $proc
    $rntpinfo = Get-RegistryNTP
    If ($null -eq $rntpinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $rntpArray = Add-NTTypeMemo (ObjectToArray $head $rntpinfo)
    return $rntpArray
}

#---------------------------------------------------------------------
# Collect Registry Owner Organization information
#---------------------------------------------------------------------
Function Get-RegistryOwnerOrganization() {
    $registryOwnerOrganizationPath = [ordered]@{
        "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion" = @("RegisteredOwner", "RegisteredOrganization")
    }
    return Get-RegistryNumber $registryOwnerOrganizationPath
}

Function Collect-RegistryOwnerOrganization() {
    Param ($head)
    $proc = "Collecting Registry Owner Organization information"
    Write-Verbose $proc
    $rooinfo = Get-RegistryOwnerOrganization
    If ($null -eq $rooinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rooinfo
}

#---------------------------------------------------------------------
# Collect Registry Windows Update information
#---------------------------------------------------------------------
Function Get-RegistryWindowsUpdate() {
    $registryWindowsUpdatePath = [ordered]@{
        #"HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU" = @("PSParentPath", "PSChildName", "NoAutoUpdate")
        "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU" = @("NoAutoUpdate")
    }
    return Get-RegistryNumber $registryWindowsUpdatePath
}

Function Add-NoAutoUpdateMemo() {
    param($rwuArray)
    foreach($rwu in $rwuArray) {
        If($rwu.Category -like "*Registry Windows Update Information" -and $rwu.SubCategory -like "*NoAutoUpdate" -and 
            (-not [string]::IsNullOrEmpty($rwu.Value))) {
            switch ($rwu.Value) {
                0 {$rwu.Remarks = "Enable Automatic Updates."}
                1 {$rwu.Remarks = "Disable Automatic Updates."}
                default {$rwu.Remarks = "Unknown"}
            }
        }
    }
    return $rwuArray
}

Function Collect-RegistryWindowsUpdate() {
    Param ($head)
    $proc = "Collecting Registry Windows Update information"
    Write-Verbose $proc
    $rwuinfo = Get-RegistryWindowsUpdate
    If ($null -eq $rwuinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $rwuArray = Add-NoAutoUpdateMemo (ObjectToArray $head $rwuinfo)
    return $rwuArray
}

#---------------------------------------------------------------------
# Collect Registry System Performance information
#---------------------------------------------------------------------
Function Get-RegistrySystemPerformance() {
    If (-not (Test-Path "Registry::HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects\VisualFXSetting")) {
        return
    }
    $registrySystemPerformancePath = [ordered]@{
        #"HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects" = @("PSParentPath", "PSChildName", "VisualFXSetting")
        "HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects" = @("VisualFXSetting")
    }
    return Get-RegistryNumber $registrySystemPerformancePath
}

Function Add-VisualFXSettingMemo() {
    param($rspArray)
    foreach ($rsp in $rspArray) {
        If($rsp.Category -like "*Registry System Performance Information" -and $rsp.SubCategory -like "*VisualFXSetting" -and 
            (-not [string]::IsNullOrEmpty($rsp.Value))) {
            switch ($rsp.Value) {
                0 {$rsp.Remarks = "Let Windows choose what’s best for my computer."}
                1 {$rsp.Remarks = "Adjust for best appearance."}
                2 {$rsp.Remarks = "Disable Automatic Updates."}
                3 {$rsp.Remarks = "Custom."}
                default {$rsp.Remarks = "Unknown"}
            }
        }
    }
    return $rspArray
}

Function Collect-RegistrySystemPerformance() {
    Param ($head)
    $proc = "Collecting Registry System Performance information"
    Write-Verbose $proc
    $rspinfo = Get-RegistrySystemPerformance
    If ($null -eq $rspinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    $rspArray =  Add-VisualFXSettingMemo (ObjectToArray $head $rspinfo)
    return $rspArray
}

#---------------------------------------------------------------------
# Collect Registry BgInfo information
#---------------------------------------------------------------------
Function Get-RegistryBgInfo() {
    $registryBgInfoPath = [ordered]@{
        "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion" = @("Start-Bginfo")
        "HKEY_USERS\.DEFAULT\Software\Sysinternals\Bginfo" = @("EulaAccepted")
    }
    return Get-RegistryNumber $registryBgInfoPath
}

Function Collect-RegistryBgInfo() {
    Param ($head)
    $proc = "Collecting Registry BgInfo information"
    Write-Verbose $proc
    $bginfo = Get-RegistryBgInfo
    If ($null -eq $bginfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $bginfo
}

#---------------------------------------------------------------------
# Collect Registry ClearTypeText information
#---------------------------------------------------------------------
Function Get-RegistryClearTypeText() {
    $registryClearTypeTextPath = [ordered]@{
        "HKEY_CURRENT_USER\Control Panel\Desktop" = @("FontSmoothingType")
    }
    return Get-RegistryNumber $registryClearTypeTextPath
}

Function Collect-RegistryClearTypeText() {
    Param ($head)
    $proc = "Collecting Registry ClearTypeText information"
    Write-Verbose $proc
    $rcttinfo = Get-RegistryClearTypeText
    If ($null -eq $rcttinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rcttinfo
}

#---------------------------------------------------------------------
# Collect Registry information
#---------------------------------------------------------------------	
Function Get-RegistryGeneral() {
    return Get-RegistryNumber $RegistryPath
}

Function Collect-RegistryGeneral() {
    Param ($head)
    If ($RegistryPath.Count -eq 0) {
        return
    }
    $proc = "Collecting Registry information"
    Write-Verbose $proc
    $rsinfo = Get-RegistryGeneral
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
# Collect Network Location Type information
#---------------------------------------------------------------------
Function Get-NetworkLocationType() {
    $registryNetworkLocationTypePath = [ordered]@{
        "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows NT\CurrentVersion\NetworkList\Signatures\010103000F0000F0080000000F0000F0CA711939133749AD29E030257592F5529D8F8E71543936EB34E483FCB10C2BDC" = @("Category")
        "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows NT\CurrentVersion\NetworkList\Signatures\010103000F0000F0010000000F0000F0C967A3643C3AD745950DA7859209176EF5B87C875FA20DF21951640E807D7C24" = @("Category")
        "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows NT\CurrentVersion\NetworkList\Signatures\010103000F0000F0020000000F0000F0ABA0226144020107D469B778399BF3083A7EBB37586084F5B7A71A633E24B5AF" = @("Category")

    }
    return Get-RegistryNumber $registryNetworkLocationTypePath
}

Function Collect-NetworkLocationType() {
    Param ($head)
    $proc = "Collecting Registry Network Location Type information"
    Write-Verbose $proc
    $rltinfo = Get-NetworkLocationType
    If ($null -eq $rltinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rltinfo
}

#---------------------------------------------------------------------
# Collect Taskbar Setting information
#---------------------------------------------------------------------
Function Get-TaskbarSetting() {
    $registryTaskbarSettingPath = [ordered]@{
        "HKEY_CURRENT_USER\Software\Microsoft\Windows\DWM" = @("ColorizationColor","ColorizationAfterglow","AccentColor","ColorPrevalence")
        "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize" = @("ColorPrevalence")
    }
    return Get-RegistryNumber $registryTaskbarSettingPath
}

Function Collect-TaskbarSetting() {
    Param ($head)
    $proc = "Collecting Registry Taskbar Setting information"
    Write-Verbose $proc
    $rtsinfo = Get-TaskbarSetting
    If ($null -eq $rtsinfo) {
        return
    }
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $rtsinfo
}

#---------------------------------------------------------------------
# Collect Execution Policies information
#---------------------------------------------------------------------	
Function Get-ExecutionPolicies() {
    $i = 1
    $epinfo = Get-ExecutionPolicy -List |
        Select-Object `
            @{Name="{0:D2}" -f $i++ + '. Scope';Expression={$_.Scope}},
            @{Name="{0:D2}" -f $i++ + '. ExecutionPolicy';Expression={$_.ExecutionPolicy}}
    return $epinfo
}

Function Collect-ExecutionPolicies() {
    Param ($head)
    $proc = "Collecting Execution Policies information"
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
# Collect Hosts file information
#---------------------------------------------------------------------	
Function Get-HostsFile() {
    #$pattern = '^\s*(?<IP>\d{1,3}(\.\d{1,3}){3})\s+(?<Host>.+)$'
    $pattern = '^(?<Host>[^#].*)$'
    $hentries = @()
    $hfinfo = Get-Content $env:SystemRoot\System32\Drivers\etc\hosts
    $hfinfo | ForEach-Object {
        If (($_.Trim()) -match $pattern) {
            $i = 1
            $hostObject = New-Object PSObject
            $hostObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Host") -Value $($Matches.Host)
            $hentries += $hostObject
        }
    }
    return $hentries
}

Function Collect-HostsFile() {
    Param ($head)
    $proc = "Collecting Hosts file information"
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
# Export data to an CSV file
#---------------------------------------------------------------------
Function Export-CSVOutFile () {
    param($outObject, $outFileName)
    $proc = "Export data to an CSV file: $($outFileName)"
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
Function Change-BackgroundColor() {
    param($workSheet)
    $totalNoOfRecords = $workSheet.Dimension.Rows
    $totalNoOfColums =  $workSheet.Dimension.Colums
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

}

Function Change-FontColor() {
    param($workSheet)
    $totalNoOfRecords = $workSheet.Dimension.Rows
    $totalNoOfColums =  $workSheet.Dimension.Colums
    $rowNo, $colCategory = 1, 1
    $beforeCategoryName, $categoryName = "", ""

    If ($totalNoOfRecords -gt 1) {
        for($i = 1; $i -le $totalNoOfRecords - 1; $i++) {
            $categoryName = $workSheet.Cells.Item($rowNo + $i, $colCategory).text
            If ($beforeCategoryName -eq $categoryName) {
                $fontColor = "White"
            } else {
                $fontColor = "Black"
                $beforeCategoryName = $categoryName
            }
            $workSheet | Format-Cell -StartColumn 1 -EndColumn 1 -StartRow ($rowNo + $i) -EndRow ($rowNo + $i) -Color $fontColor
        }
    }
}

Function Format-ExcelOutFile() {
    $proc = "Format data to an Exce file: $($outFileName)"
    Write-Verbose $proc

    $objExcel = New-Excel -Path $outFileName
    $workBook = $objExcel | Get-Workbook
    foreach($workSheet in @($workBook.Worksheets)) {
        Change-BackgroundColor $workSheet
        Change-FontColor $workSheet
        $workSheet | Set-FreezePane -Row 2
    }

    $objExcel | Save-Excel -Close

    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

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

    Format-ExcelOutFile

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
    param($fwiall, $FWHtmlOutfile)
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
    param($CollectServerInfo, $HtmlOutfile)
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
# Add Remarks
#---------------------------------------------------------------------
Function Add-Remarks() {
    param($CollectServerInfo)
    If ($null -eq $CollectServerInfo) {
        return
    }
    foreach($item in $CollectServerInfo) {
       foreach ($categoryKey in $Remarks.Keys) {
            foreach($subCategoryKey in $Remarks[$categoryKey].keys) {
                $matchFlag = 0
                foreach($subSubCategoryKey in $Remarks[$categoryKey][$subCategoryKey].Keys) {
                    #write-host $Remarks[$categoryKey][$subCategoryKey][$subSubCategoryKey]
                    If(($item.Category).Substring(4) -eq $categoryKey -and ($item.SubCategory).Substring(4) -eq $subCategoryKey) {
                        #write-host "categoryKey: $($categoryKey), subCategoryKey: $($subCategoryKey)"
                        If ($item.Value -like $subSubCategoryKey) {
                            #If ($matchFlag -ne 1) {
                                $item.Remarks = $Remarks[$categoryKey][$subCategoryKey][$subSubCategoryKey]
                                $matchFlag = 1
                                break
                            #}
                        } else {
                            $matchFlag = 2
                        }
                    }
                }
                If ($matchFlag -eq 2 -and [string]::IsNullOrEmpty($item.Remarks)) {
                    $item.Remarks = "Unknown"
                }
            }
        }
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
$i = 0

$CollectServerInfo =  Collect-PowerShell ("{0:D2}" -f $i++ + ". PowerShell Information")
$CollectServerInfo +=  Collect-ComputerSystem ("{0:D2}" -f $i++ + ". Computer System Information")
$CollectServerInfo += Collect-OperatingSystem ("{0:D2}" -f $i++ +". Operating System Information")
$CollectServerInfo += Collect-PhysicalMemory ("{0:D2}" -f $i++ + ". Physical Memory Information")
$CollectServerInfo += Collect-Pagefile ("{0:D2}" -f $i++ + ". PageFile Information")
$CollectServerInfo += Collect-Bios ("{0:D2}" -f $i++ + ". BIOS Information")
$CollectServerInfo += Collect-LogicalDisk ("{0:D2}" -f $i++ + ". Logical Disk Information")
$CollectServerInfo += Collect-VolumeSize ("{0:D2}" -f $i++ + ". Volume Information")
$CollectServerInfo += Collect-NetworkInterface ("{0:D2}" -f $i++ + ". Network Interface Information")

$CollectServerInfo += Collect-NetworkTeaming ("{0:D2}" -f $i++ + ". Network Teaming Information")
$CollectServerInfo += Collect-NetworkConnectionProfile ("{0:D2}" -f $i++ + ". Current Network Place Type Information")
$CollectServerInfo += Collect-NetworkPlaceTypeLocalSecurityPolicy("{0:D2}" -f $i++ + ". Network Place Type Local Security Policy Information")
$CollectServerInfo += Collect-NetworkSpeedAndDuplex ("{0:D2}" -f $i++ + ". Network Speed & Duplex Information")
$CollectServerInfo += Collect-HostsFile ("{0:D2}" -f $i++ + ". Hosts File Information")
$CollectServerInfo += Collect-Services ("{0:D2}" -f $i++ + ". Services Information")

$CollectServerInfo += Collect-Software ("{0:D2}" -f $i++ + ". Software Information")
$CollectServerInfo += Collect-Firewall ("{0:D2}" -f $i++ + ". Firewall Information")
$CollectServerInfo += Collect-EventlogSetting ("{0:D2}" -f $i++ + ". Evnetlog Setting Information")
$CollectServerInfo += Collect-PowerPlan ("{0:D2}" -f $i++ + ". Power Plan Information")
$CollectServerInfo += Collect-PasswordPolicySetting ("{0:D2}" -f $i++ + ". Password Policy Setting Information")
$CollectServerInfo += Collect-LocalSecurityPolicyPassword ("{0:D2}" -f $i++ + ". Local Security Policy Password Information")
$CollectServerInfo += Collect-WindowsOSLicenseKMS ("{0:D2}" -f $i++ + ". Windows OS License / KMS Information")
$CollectServerInfo += Collect-ScreenSaverSetting ("{0:D2}" -f $i++ + ". ScreenSaver Setting Information")
$CollectServerInfo += Collect-KeyboardInputSetting ("{0:D2}" -f $i++ + ". Keyboard Input Setting Information")

$fwiall = Collect-FirewallInboundALL

If ($Excel) {
    Export-FirewallExcelOutFile $fwiall $FWExcelOutfile
} elseif ($Html) {
    Export-FirewallHTMLOutFile $fwiall $FWHtmlOutfile
} else {
    Export-CSVOutFile $fwiall $FWOutfile
}

$CollectServerInfo += Collect-RolesFeatures ("{0:D2}" -f $i++ + ". Windows Roles and Features Information")
$CollectServerInfo += Collect-RegistryServerManagerLogon ("{0:D2}" -f $i++ + ". Registry ServerManager at Logon Information")

$CollectServerInfo += Collect-RegistryRDP ("{0:D2}" -f $i++ + ". Registry RDP Information")
$CollectServerInfo += Collect-RegistryNTP ("{0:D2}" -f $i++ + ". Registry NTP Information")
$CollectServerInfo += Collect-RegistryOwnerOrganization ("{0:D2}" -f $i++ + ". Registry Owner Organization Information")
$CollectServerInfo += Collect-RegistryWindowsUpdate ("{0:D2}" -f $i++ + ". Registry Windows Update Information")
$CollectServerInfo += Collect-RegistrySystemPerformance ("{0:D2}" -f $i++ + ". Registry System Performance Information")
#$CollectServerInfo += Collect-RegistryBgInfo ("{0:D2}" -f $i++ + ". Registry BgInfo Information")
$CollectServerInfo += Collect-RegistryClearTypeText ("{0:D2}" -f $i++ + ". Registry ClearTypeText Information")
$CollectServerInfo += Collect-RegistryGeneral ("{0:D2}" -f $i++ + ". Registry Information")
$CollectServerInfo += Collect-NetworkLocationType ("{0:D2}" -f $i++ + ". Registry Network Location Type Information")
$CollectServerInfo +=Collect-TaskbarSetting ("{0:D2}" -f $i++ + ". Registry Taskbar Setting Information")

$CollectServerInfo += Collect-ExecutionPolicies ("{0:D2}" -f $i++ + ". Execution Policies Information")


Add-Remarks($CollectServerInfo)


If ($Excel) {
    Export-ExcelOutFile $CollectServerInfo $ExcelOutfile
} elseif ($Html) {
    Export-HTMLOutFile $CollectServerInfo $HtmlOutfile
} else {
    Export-CSVOutFile $CollectServerInfo $Outfile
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
