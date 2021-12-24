#---------------------------------------------------------------------
# Utility
#---------------------------------------------------------------------
Function New-PSObject($Catergory, $SubCatergory, $Subsubcatergory, $Value) {
    $memObject = New-Object PSObject
    $memObject | Add-Member NoteProperty -Name "Catergory" -Value $Catergory
    $memObject | Add-Member NoteProperty -Name "SubCatergory" -Value $SubCatergory
    $memObject | Add-Member NoteProperty -Name "Subsubcatergory" -Value $Subsubcatergory
    $memObject | Add-Member NoteProperty -Name "Value" -Value $Value
    return $memObject
}

Function ObjectToArray($head, $obinfo) {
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

#---------------------------------------------------------------------
# Collect computer system information
#---------------------------------------------------------------------
Function Get-Computersystem() {
    $csinfo = Get-WmiObject Win32_ComputerSystem -ErrorAction STOP |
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

Function Collect-Computersystem($head) {

    Write-Verbose "Collecting computer system information"
    $csinfo = Get-Computersystem
    return ObjectToArray $head $csinfo
}

#---------------------------------------------------------------------
# Collect operating system information
#---------------------------------------------------------------------
Function Get-Operatingsystem() {
    $osinfo = Get-WmiObject Win32_OperatingSystem -ErrorAction STOP | 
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

Function Collect-Operatingsystem($head) {
    Write-Verbose "Collecting operating system information"
    $osinfo = Get-Operatingsystem
    return ObjectToArray $head $osinfo
}

#---------------------------------------------------------------------
# Collect physical memory information
#---------------------------------------------------------------------
Function Get-Physicalmemory() {
    $memorybanks = @()
    $physicalmemoryinfo = @(Get-WmiObject Win32_PhysicalMemory -ErrorAction STOP |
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

Function Collect-physicalmemory($head) {
    Write-Verbose "Collecting physical memory information"
    $memorybanks = Get-Physicalmemory $ComputerName
    return ObjectToArray $head $memorybanks
}

#---------------------------------------------------------------------
# Collect pagefile information
#---------------------------------------------------------------------
Function Get-Pagefile() {
    $pagefileinfo = Get-WmiObject Win32_PageFileUsage -ErrorAction STOP |
        Select-Object @{Name='Pagefile Name';Expression={$_.Name}},
                    @{Name='Allocated Size (Mb)';Expression={$_.AllocatedBaseSize}}
    return $pagefileinfo
}

Function Collect-Pagefile($head) {
    Write-Verbose "Collecting pagefile information"
    $pagefileinfo = Get-Pagefile
    return ObjectToArray $head $pagefileinfo
}

#---------------------------------------------------------------------
# Collect BIOS information
#---------------------------------------------------------------------
Function Get-Bios() {
    $biosinfo = Get-WmiObject Win32_Bios -ErrorAction STOP |
        Select-Object Status,Version,Manufacturer,
                    @{Name='Release Date';Expression={
                        $releasedate = [datetime]::ParseExact($_.ReleaseDate.SubString(0,8),"yyyyMMdd",$null);
                        $releasedate.ToShortDateString()
                    }},
                    @{Name='Serial Number';Expression={$_.SerialNumber}}
    return $biosinfo
}

Function Collect-Bios($head) {
    Write-Verbose "Collecting BIOS information"
    $biosinfo = Get-Bios
    return ObjectToArray $head $biosinfo
}

#---------------------------------------------------------------------
# Collect logical disk information
#---------------------------------------------------------------------
Function Get-Logicaldisk() {
    $diskinfo = Get-WmiObject Win32_LogicalDisk -ErrorAction STOP | 
        Select-Object DeviceID,FileSystem,VolumeName,
        @{Expression={$_.Size /1Gb -as [int]};Label="Total Size (GB)"},
        @{Expression={$_.Freespace / 1Gb -as [int]};Label="Free Space (GB)"}
    return $diskinfo
}

Function Collect-Logicaldisk($head) {
    Write-Verbose "Collecting logical disk information"
    $diskinfo = Get-Logicaldisk
    return ObjectToArray $head $diskinfo
}

#---------------------------------------------------------------------
# Collect volume information
#---------------------------------------------------------------------
Function Get-Volume() {
    $volinfo = Get-WmiObject Win32_Volume -ErrorAction STOP | 
        Select-Object Label,Name,DeviceID,SystemVolume,
        @{Expression={$_.Capacity /1Gb -as [int]};Label="Total Size (GB)"},
        @{Expression={$_.Freespace / 1Gb -as [int]};Label="Free Space (GB)"}
    return $volinfo
}

Function Collect-Volume($head) {
    Write-Verbose "Collecting volume information"
    $volinfo = Get-Volume
    return ObjectToArray $head $volinfo
}

#---------------------------------------------------------------------
# Collect network interface information
#--------------------------------------------------------------------- 
Function Get-Networkinterface() {
        $nics = @()
        $nicinfo = @(Get-WmiObject Win32_NetworkAdapter -ErrorAction STOP | Where {$_.PhysicalAdapter} |
            Select-Object Name,AdapterType,MACAddress,
            @{Name='ConnectionName';Expression={$_.NetConnectionID}},
            @{Name='Enabled';Expression={$_.NetEnabled}},
            @{Name='Speed';Expression={$_.Speed/1000000}})

        $nwinfo = Get-WmiObject Win32_NetworkAdapterConfiguration -ErrorAction STOP |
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

Function Collect-Networkinterface($head) {
    Write-Verbose "Collecting network interface information"
    $nics = Get-Networkinterface
    return ObjectToArray $head $nics
}

#---------------------------------------------------------------------
# Collect software information
#---------------------------------------------------------------------
Function Get-Software() {
    $software = Get-WmiObject Win32_Product -ErrorAction STOP |
        Select-Object Vendor,Name,Version | Where-Object {$_.Name -ne $null} | Sort-Object Vendor,Name
    return $software
}

Function Collect-Software($head) {
    Write-Verbose "Collecting software information"
    $software = Get-Software
    return ObjectToArray $head $software
}

#---------------------------------------------------------------------
# Collect services information
#---------------------------------------------------------------------	
Function Get-Services() {
    $services = Get-WmiObject Win32_Service -ErrorAction STOP |
        Select-Object Name,StartName,State,StartMode | Sort-Object Name
    return $services
}

Function Collect-Services($head) {
    Write-Verbose "Collecting services information"
    $services = Get-Services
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
        Write-Verbose "Initializing"
    
    }
    
    Process
    {
        $ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName).ToLower()
        #$ComputerName = $client.ToLower()
        $Outfile = "$($ComputerName).csv"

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
    }
    
    End
    {
        #Wrap it up
        Write-Verbose "=====> Finished <====="
    }
}

Collect-ServerInfo
