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
    $obinfoArray += New-PSObject $head "#####" "#####" "#####"
    If ($null -eq $obinfo) {
        return $obinfoArray
    }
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

#---------------------------------------------------------------------
# Log
#---------------------------------------------------------------------
$Logfile = ".\CommServe.log"
$Errorlogfile = ".\CommServe_Error.log"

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
# Connect to CommCell
#---------------------------------------------------------------------
Function Connect-CommCell(){
    $proc = "Connecting to CommCell"
    qlogin -u "admin"  -clp "*****************"  -cs "**************"  -csn "*************"
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }
}

#---------------------------------------------------------------------
# Collect Client Computer information
#---------------------------------------------------------------------
Function Get-ClientComputerName() {
    $clientCSV = (qoperation execscript -sn GetClients.sql -format csv | 
                ConvertFrom-Csv |
                Where-Object {$_.Name -ne "----" -and $_.Name -ne "Qscript Execution Succeeded!"})
    return $clientCSV.Name

}

Function Modify-ClientTemplateXML() {
    Param($client)
    [xml]$clientXMLTemplate = Get-Content ".\\get_client_template.xml"
    $clientXMLTemplate.App_GetClientPropertiesRequest.association.entity.clientName = $client
    $clientXMLTemplate.Save(".\\get_client_template.xml")
}

Function Get-ClientComputer() {
    $i = 1
    [xml]$clientXML = qoperation execute -af ".\get_client_template.xml"
    $clientObject = New-Object PSObject
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアント名") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.cliententity.clientName
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアントId") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.cliententity.clientId
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ホスト名") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.cliententity.hostName
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 表示名") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.displayName
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 仮想") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.IsVirtualClient
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 物理") -Value ($clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.ClientNoPhysicalMachine -eq "false").tostring().toLower()
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". OS") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.osinfo.OsDisplayInfo.OSName
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". プラットフォーム") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.osinfo.OsDisplayInfo.ProcessorType
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". オーバーライド") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.timezoneSetByUser
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 説明") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.clientDescription
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インストールディレクトリ") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.installDirectory
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". リリース") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.versionInfo.GalaxyRelease.ReleaseString
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". バージョン") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.client.versionInfo.version
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". パッケージ") -Value ($clientXML.App_GetClientPropertiesResponse.clientProperties.client.versionInfo.PatchStatus.packageInfo.packageName -join '; ')
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". キャッシュソース") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.cacheSource
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ソフトウェアをローカルに格納") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.AutoUpdateLocation
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアントはインターネットからソフトウェアをダウンロードできます") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.forceClientSideDownload
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアントコンピュータグループ") -Value ($clientXML.App_GetClientPropertiesResponse.clientProperties.clientGroups.clientGroupName -join '; ')
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ネットワークルート設定の構成") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.configureFirewallSettings
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミング接続-エンティティ") -Value ($clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.restrictionTo.entity.clientGroupName -join '; ')
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミング接続-状態") -Value ($clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.restrictionTo.state -join '; ')
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミングポート") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.firewallOptions.tunnelconnectionPort
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". キープアライブ、秒") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.firewallOptions.keepAliveSeconds
    $clientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". トンネル初期化、秒") -Value $clientXML.App_GetClientPropertiesResponse.clientProperties.clientProps.firewallConfiguration.firewallOptions.tunnelInitSeconds
    return $clientObject
}
Function Collect-ClientComputer() {
    Param($head)
    $proc = "Collecting Client Computer information"

    $clientComputerName = Get-ClientComputerName
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $clientEntries = @()
    foreach ($client in $clientComputerName) {
        #Write-Host $client

        Modify-ClientTemplateXML $client
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }

        $clientEntries += Get-ClientComputer
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }
    }
    $clientEntries
    #ObjectToArray $head $clientEntries
}

#---------------------------------------------------------------------
# Collect Client Computer Group information
#---------------------------------------------------------------------
Function Get-ClientComputerGroupName() {
    return qlist clientgroup

}

Function Modify-ClientGroupTemplateXML() {
    Param($clientGroup)
    $clientGroup = [string]$clientGroup
    [xml]$clientGroupXMLTemplate = Get-Content ".\\get_clientgroup_template.xml"
    $clientGroupXMLTemplate.App_PerformClientGroupReq.clientGroupDetail.clientGroup.clientGroupName = $clientGroup
    $clientGroupXMLTemplate.Save(".\\get_clientgroup_template.xml")
}

Function Get-ClientGroupComputer() {
    $i = 1
    [xml]$clientGroupXML = qoperation execute -af ".\get_clientgroup_template.xml"
    $clientGroupObject = New-Object PSObject
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". グループ名") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.clientGroup.clientGroupName
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". グループId") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.clientGroup.clientGroupId
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 説明") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.description
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 自動による関連付け") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.isSmartClientGroup

    if (-not [string]::IsNullOrEmpty($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.commCellName)) {
        $clientScope = $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.commCellName
    } elseif (-not [string]::IsNullOrEmpty($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.userName)) {
        $clientScope = $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.userName
    } elseif (-not [string]::IsNullOrEmpty($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.userGroupName)) {
        $clientScope = $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.scgScope.entity.userGroupName
    } else {
        $clientScope = "unknown"
    }
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアントスコープ") -Value $clientScope
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". グループ内のクライアント") -Value ($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.associatedClients.clientName -join '; ')


    return $clientGroupObject
}
Function Collect-ClientComputerGroup() {
    Param($head)
    $proc = "Collecting Client Computer Group information"

    $clientComputerGroupName = Get-ClientComputerGroupName
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $clientGroupEntries = @()
    foreach ($clientGroup in $clientComputerGroupName) {
        #Write-Host $clientGroup

        Modify-ClientGroupTemplateXML $clientGroup
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }

        $clientGroupEntries += Get-ClientGroupComputer
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }
    }
    $clientGroupEntries
    #ObjectToArray $head $clientGroupEntries
}


$i = 1
$CollectCommServeInfo = @()
Connect-CommCell
Collect-ClientComputer ("{0:D2}" -f $i++ + ". Client Computer Information")
Collect-ClientComputerGroup ("{0:D2}" -f $i++ + ". Client Computer Group Information")
qlogout
