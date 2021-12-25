#---------------------------------------------------------------------
# Utility
#---------------------------------------------------------------------
Function New-PSObject() {
    Param ($Catergory, $SubCatergory, $Subsubcatergory, $Value)
    $memObject = New-Object PSObject
    $memObject | Add-Member NoteProperty -Name "Catergory" -Value $Catergory
    $memObject | Add-Member NoteProperty -Name "SubCatergory" -Value $SubCatergory
    $memObject | Add-Member NoteProperty -Name "Subsubcatergory" -Value $Subsubcatergory
    $memObject | Add-Member NoteProperty -Name "Value" -Value $Value
    return $memObject
}

Function ObjectToArray() {
    Param ($head, $obinfo)
    $obinfoArray = @()
    if ($obinfo -is [Array] ) {
        $count = 1
        foreach ($ob in $obinfo) {
            $ob | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
            ForEach-Object {
                $obinfoArray += New-PSObject $head $_ $count $ob.$_
            }
            $count += 1
        }
    } else {
        $obinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
        ForEach-Object {
            $obinfoArray += New-PSObject $head $_ "-" $obinfo.$_
        }
    }
    return $obinfoArray
}

Function Write-Log() {
    Param ($stat, $msg)
    $ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
    $logfile =  Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "$($ComputerName).log"

    $logdate = Get-Date -Format G
    $logpath = $PSCommandPath | Split-Path -Leaf
    "$($logdate) [$($logpath)]: $($stat) $($msg)" | Out-File -FilePath $logfile -Append
}

Function Check-Error() {
    $ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
    $errorlogfile = Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent)  "$($ComputerName)_error.log"

    If($Error.Count -gt 0) {
        for($i = $Error.Count - 1; $i -ge 0; $i--) {
            $errordate = Get-Date -Format G
            $errormsg = $Error[$i]
            $errordetail = $Error[$i] | Out-String
            Write-Log "Error" $errormsg
            "$($errordate) $($errordetail)" | Out-File -Append -FilePath $errorlogfile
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
        Select-Object Name,Manufacturer,Model,
            @{Name='Physical Processors';Expression={$_.NumberOfProcessors}},
            @{Name='Logical Processors';Expression={$_.NumberOfLogicalProcessors}},
            @{Name='Total Physical Memory (Gb)';Expression={
                $tpm = $_.TotalPhysicalMemory/1GB;
                    "{0:F0}" -f $tpm
                }
            },DnsHostName,Domain
    return $csinfo
}

Function Collect-Computersystem() {
    Param ($head)
    $proc = "Collecting computer system information"
    Write-Verbose $proc
    $csinfo = Get-Computersystem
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
        Select-Object @{Name='Operating System';Expression={$_.Caption}},
            @{Name='Architecture';Expression={$_.OSArchitecture}},
            Version,Organization,
            @{Name='Install Date';Expression={
                $installdate = [datetime]::ParseExact($_.InstallDate.SubString(0,8),"yyyyMMdd",$null);
                $installdate.ToShortDateString()
                }
            },WindowsDirectory
    return $osinfo
}

Function Collect-Operatingsystem() {
    Param ($head)
    $proc = "Collecting operating system information"
    Write-Verbose $proc
    $osinfo = Get-Operatingsystem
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
        $memObject | Add-Member NoteProperty -Name "Device Locator" -Value $bank.DeviceLocator
        $memObject | Add-Member NoteProperty -Name "Manufacturer" -Value $bank.Manufacturer
        $memObject | Add-Member NoteProperty -Name "Speed" -Value $bank.Speed
        $memObject | Add-Member NoteProperty -Name "Capacity (GB)" -Value ("{0:F0}" -f $bank.Capacity/1GB)
        $memorybanks += $memObject
    }
    return $memorybanks
}

Function Collect-physicalmemory() {
    Param ($head)
    $proc = "Collecting physical memory information"
    Write-Verbose $proc
    $memorybanks = Get-Physicalmemory $ComputerName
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
        Select-Object @{Name='Pagefile Name';Expression={$_.Name}},
                    @{Name='Allocated Size (Mb)';Expression={$_.AllocatedBaseSize}}
    return $pagefileinfo
}

Function Collect-Pagefile() {
    Param ($head)
    $proc = "Collecting pagefile information"
    Write-Verbose $proc
    $pagefileinfo = Get-Pagefile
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
        Select-Object Status,Version,Manufacturer,
                    @{Name='Release Date';Expression={
                        $releasedate = [datetime]::ParseExact($_.ReleaseDate.SubString(0,8),"yyyyMMdd",$null);
                        $releasedate.ToShortDateString()
                    }},
                    @{Name='Serial Number';Expression={$_.SerialNumber}}
    return $biosinfo
}

Function Collect-Bios() {
    Param ($head)
    $proc = "Collecting BIOS information"
    Write-Verbose $proc
    $biosinfo = Get-Bios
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
        Select-Object DeviceID,FileSystem,VolumeName,
        @{Expression={$_.Size /1Gb -as [int]};Label="Total Size (GB)"},
        @{Expression={$_.Freespace / 1Gb -as [int]};Label="Free Space (GB)"}
    return $diskinfo
}

Function Collect-Logicaldisk() {
    Param ($head)
    $proc = "Collecting logical disk information"
    Write-Verbose $proc
    $diskinfo = Get-Logicaldisk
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
        Select-Object Label,Name,DeviceID,SystemVolume,
        @{Expression={$_.Capacity /1Gb -as [int]};Label="Total Size (GB)"},
        @{Expression={$_.Freespace / 1Gb -as [int]};Label="Free Space (GB)"}
    return $volinfo
}

Function Collect-Volume() {
    Param ($head)
    $proc = "Collecting volume information"
    Write-Verbose $proc
    $volinfo = Get-Volume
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
Function Get-Networkinterface() {
        $nics = @()
        $nicinfo = @(Get-WmiObject Win32_NetworkAdapter | Where {$_.PhysicalAdapter} |
            Select-Object Name,AdapterType,MACAddress,
            @{Name='ConnectionName';Expression={$_.NetConnectionID}},
            @{Name='Enabled';Expression={$_.NetEnabled}},
            @{Name='Speed';Expression={$_.Speed/1000000}})

        $nwinfo = Get-WmiObject Win32_NetworkAdapterConfiguration |
            Select-Object Description, DHCPServer,  
            @{Name='IpAddress';Expression={$_.IpAddress -join '; '}},  
            @{Name='IpSubnet';Expression={$_.IpSubnet -join '; '}},  
            @{Name='DefaultIPgateway';Expression={$_.DefaultIPgateway -join '; '}},  
            @{Name='DNSServerSearchOrder';Expression={$_.DNSServerSearchOrder -join '; '}}

        foreach ($nic in $nicinfo)
        {
            $nicObject = New-Object PSObject
            $nicObject | Add-Member NoteProperty -Name "Connection Name" -Value $nic.connectionname
            $nicObject | Add-Member NoteProperty -Name "Adapter Name" -Value $nic.Name
            $nicObject | Add-Member NoteProperty -Name "Type" -Value $nic.AdapterType
            $nicObject | Add-Member NoteProperty -Name "MAC" -Value $nic.MACAddress
            $nicObject | Add-Member NoteProperty -Name "Enabled" -Value $nic.Enabled
            $nicObject | Add-Member NoteProperty -Name "Speed (Mbps)" -Value $nic.Speed
    
            $ipaddress = ($nwinfo | Where {$_.Description -eq $nic.Name}).IpAddress
            $nicObject | Add-Member NoteProperty -Name "IPAddress" -Value $ipaddress

            $nics += $nicObject
        }
        return $nics
}

Function Collect-Networkinterface() {
    Param ($head)
    $proc = "Collecting network interface information"
    Write-Verbose $proc
    $nics = Get-Networkinterface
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
        Select-Object Vendor,Name,Version | Where-Object {$_.Name -ne $null} | Sort-Object Vendor,Name
    return $software
}

Function Collect-Software() {
    Param ($head)
    $proc = "Collecting software information"
    Write-Verbose $proc
    $software = Get-Software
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
    $services = Get-WmiObject Win32_Service |
        Select-Object Name,StartName,State,StartMode | Sort-Object Name
    return $services
}

Function Collect-Services() {
    Param ($head)
    $proc = "Collecting services information"
    Write-Verbose $proc
    $services = Get-Services
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
    return ObjectToArray $head $services
}

#---------------------------------------------------------------------
# Collect Server information
#---------------------------------------------------------------------
Function Collect-ServerInfo () {
    [CmdletBinding()]
    
    Param (
        [parameter(ValueFromPipeline=$True)]
        [string[]]$ComputerName
    )
    
    Begin
    {
        #Initialize
        Write-Verbose "=====> Initializing <====="
    
    }
    
    Process
    {
        $proc = "Collecting server information"
        Write-Verbose $proc

        $ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
        $Outfile = Join-Path (Split-Path $MyInvocation.PSCommandPath -Parent) "$($ComputerName).csv"

        $CollectServerInfo =  Collect-Computersystem "01. Computer System Information"
        $CollectServerInfo += Collect-Operatingsystem "02. Operating System Information"
        $CollectServerInfo += Collect-physicalmemory "03. Physical Memory Information"
        $CollectServerInfo += Collect-Pagefile "04. PageFile Information"
        $CollectServerInfo += Collect-Bios "05. BIOS Information"
        $CollectServerInfo += Collect-Logicaldisk "06. Logical Disk Information"
        $CollectServerInfo += Collect-Volume "07. Volume Information"
        $CollectServerInfo += Collect-Networkinterface "08. Network Interface Information"
        $CollectServerInfo += Collect-Software "09. Software Information"
        $CollectServerInfo += Collect-Services "10. Computer Services Information"

        $CollectServerInfo | Export-Csv -Path $Outfile -Encoding Default -NoTypeInformation
        #$CollectServerInfo | ogv

        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }
    }
    
    End
    {
        #Wrap it up
        Write-Verbose "=====> Finished <====="
    }
}

Collect-ServerInfo
