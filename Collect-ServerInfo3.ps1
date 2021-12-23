Function New-PSObject($Catergory, $SubCatergory, $Subsubcatergory, $Value) {
    $memObject = New-Object PSObject
    $memObject | Add-Member NoteProperty -Name "Catergory" -Value $Catergory
    $memObject | Add-Member NoteProperty -Name "SubCatergory" -Value $SubCatergory
    $memObject | Add-Member NoteProperty -Name "Subsubcatergory" -Value $Subsubcatergory
    $memObject | Add-Member NoteProperty -Name "Value" -Value $Value
    return $memObject
}

Function Get-Computersystem($ComputerName) {
    $csinfo = Get-WmiObject Win32_ComputerSystem -ComputerName $ComputerName -ErrorAction STOP |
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

Function ComputersystemToArray($head, $csinfo) {
    #$csinfo | Format-Table
    #$csinfo.GetType()
    $csinfoArray = @()
    $csinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
    ForEach-Object {
        $csinfoArray += New-PSObject $head $_ "-" $csinfo.$_
    }
    return $csinfoArray
}

Function Collect-Computersystem($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect computer system information
    #---------------------------------------------------------------------
    Write-Verbose "Collecting computer system information"
    $head = "$($i). Computer System Information"
    $csinfo = Get-Computersystem $ComputerName
    ComputersystemToArray $head $csinfo  | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation
     
}

Function Get-Operatingsystem($ComputerName) {
    $osinfo = Get-WmiObject Win32_OperatingSystem -ComputerName $ComputerName -ErrorAction STOP | 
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

Function OperatingsystemToArray($head, $osinfo) {
    $osinfoArray = @()
    $osinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
    ForEach-Object {
        $osinfoArray += New-PSObject $head $_ "-" $osinfo.$_
    }
    return $osinfoArray

}

Function Collect-Operatingsystem($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect operating system information
    #---------------------------------------------------------------------
    Write-Verbose "Collecting operating system information"
    $head = "$($i). Operating System Information"

    $osinfo = Get-Operatingsystem $ComputerName
    OperatingsystemToArray $head $osinfo  | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation -Append
}


Function Get-Physicalmemory($ComputerName) {
    $memorybanks = @()
    $physicalmemoryinfo = @(Get-WmiObject Win32_PhysicalMemory -ComputerName $ComputerName -ErrorAction STOP |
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

Function PhysicalmemoryToArray($head, $memorybanks) {
    $physicalmemoryArray = @()
    $count = 1
    foreach ($memorybank in $memorybanks) {
        $memorybank | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
        ForEach-Object {
            $physicalmemoryArray += New-PSObject $head $_ $count $memorybank.$_
        }
        $count += 1
    }
    return $physicalmemoryArray

}

Function Collect-physicalmemory($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect physical memory information
    #---------------------------------------------------------------------

    Write-Verbose "Collecting physical memory information"
    $head = "$($i). Physical Memory Information"

    $memorybanks = Get-Physicalmemory $ComputerName
    PhysicalmemoryToArray $head $memorybanks | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation -Append
}

Function Get-Pagefile($ComputerName) {
    $pagefileinfo = Get-WmiObject Win32_PageFileUsage -ComputerName $ComputerName -ErrorAction STOP |
        Select-Object @{Name='Pagefile Name';Expression={$_.Name}},
                    @{Name='Allocated Size (Mb)';Expression={$_.AllocatedBaseSize}}
    return $pagefileinfo
}

Function PagefileToArray($head, $pagefileinfo) {
    $pagefileArray = @()
    $pagefileinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
    ForEach-Object {
        $pagefileArray += New-PSObject $head $_ "-" $pagefileinfo.$_
    }
    return $pagefileArray
}

Function Collect-Pagefile($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect pagefile information
    #---------------------------------------------------------------------
    Write-Verbose "Collecting pagefile information"
    $head = "$($i). PageFile Information"
    
    $pagefileinfo = Get-Pagefile($ComputerName)
    PagefileToArray $head $pagefileinfo  | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation -Append
}

Function Get-Bios($ComputerName) {
    $biosinfo = Get-WmiObject Win32_Bios -ComputerName $ComputerName -ErrorAction STOP |
        Select-Object Status,Version,Manufacturer,
                    @{Name='Release Date';Expression={
                        $releasedate = [datetime]::ParseExact($_.ReleaseDate.SubString(0,8),"yyyyMMdd",$null);
                        $releasedate.ToShortDateString()
                    }},
                    @{Name='Serial Number';Expression={$_.SerialNumber}}
    return $biosinfo
}

Function BiosToArray($head, $biosinfo) {
    $biosArray = @()
    $biosinfo | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
    ForEach-Object {
        $biosArray += New-PSObject $head $_ "-" $biosinfo.$_
    }
    return $biosArray
}

Function Collect-Bios($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect BIOS information
    #---------------------------------------------------------------------
    Write-Verbose "Collecting BIOS information"
    $head = "$($i). BIOS Information"

    $biosinfo = Get-Bios($ComputerName)
    BiosToArray $head $biosinfo  | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation -Append

}

Function Get-Logicaldisk($ComputerName) {
    $diskinfo = Get-WmiObject Win32_LogicalDisk -ComputerName $ComputerName -ErrorAction STOP | 
        Select-Object DeviceID,FileSystem,VolumeName,
        @{Expression={$_.Size /1Gb -as [int]};Label="Total Size (GB)"},
        @{Expression={$_.Freespace / 1Gb -as [int]};Label="Free Space (GB)"}
    return $diskinfo

}

Function LogicaldiskToArray($head, $diskinfo) {
    $diskinfoArray = @()
    $count = 1
    foreach ($disk in $diskinfo) {
        $disk | Get-Member -MemberType NoteProperty | Select -ExpandProperty Name |
        ForEach-Object {
            $diskinfoArray += New-PSObject $head $_ $count $disk.$_
        }
        $count += 1
    }
    return $diskinfoArray

}

Function Collect-Logicaldisk($i, $ComputerName) {
    #---------------------------------------------------------------------
    # Collect logical disk information and convert to HTML fragment
    #---------------------------------------------------------------------
    Write-Verbose "Collecting logical disk information"
    $head = "$($i). Logical Disk Information"

    $diskinfo = Get-Logicaldisk $ComputerName
    LogicaldiskToArray $head $diskinfo  | Export-Csv -Path "result.csv" -Encoding Default -NoTypeInformation -Append

}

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
        #---------------------------------------------------------------------
        # Check if the script has been launched locally with no parameter
        #---------------------------------------------------------------------
    
        $client = [System.Net.Dns]::GetHostByName((hostname)).HostName
        $client = $client.ToLower()
    
        If (!$ComputerName) { $ComputerName = $client }

        Collect-Computersystem 1 $ComputerName
        Collect-Operatingsystem 2 $ComputerName
        Collect-physicalmemory 3 $ComputerName
        Collect-Pagefile 4 $ComputerName
        Collect-Bios 5 $ComputerName
        Collect-Logicaldisk 6 $ComputerName
    }
    
    End
    {
        #Wrap it up
        Write-Verbose "=====> Finished <====="
    }
}

Collect-ServerInfo
