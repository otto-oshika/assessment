<#PSScriptInfo

.VERSION 1.0

.GUID cdb62b3a-4255-40d6-803c-b429e8376d94

.AUTHOR XXXX@XXXXXXXXXXXXXXX

.RELEASENOTES
V1.00, 2022/05/06 - First release

#>

<#
.SYNOPSIS
Collect-Commvault.ps1 - PowerShell script to collect information about Commvault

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
$CurrentDir  = Split-Path $MyInvocation.MyCommand.path
$Logfile = Join-Path $CurrentDir ".\CommServe.log"
$Errorlogfile = Join-Path $CurrentDir ".\CommServe_Error.log"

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
    qlogin -u "admin"  -clp "Zaq!2wsx"  -cs "commvaultdxbcs1"  -csn "commvaultdxbcs1"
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
    $client = ([string]$client).Trim()
    [xml]$clientXMLTemplate = Get-Content (Join-Path $CurrentDir "get_client_template.xml")
    $clientXMLTemplate.App_GetClientPropertiesRequest.association.entity.clientName = $client
    $clientXMLTemplate.Save((Join-Path $CurrentDir "get_client_template.xml"))
}

Function Get-ClientComputer() {
    $i = 1
    [xml]$clientXML = qoperation execute -af (Join-Path $CurrentDir "get_client_template.xml")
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
    #$clientEntries
    return ObjectToArray $head $clientEntries
}

#---------------------------------------------------------------------
# Collect Client Computer Group information
#---------------------------------------------------------------------
Function Get-ClientComputerGroupName() {
    return qlist clientgroup

}

Function Modify-ClientGroupTemplateXML() {
    Param($clientGroup)
    $clientGroup = ([string]$clientGroup).Trim()
    [xml]$clientGroupXMLTemplate = Get-Content (Join-Path $CurrentDir "get_clientgroup_template.xml")
    $clientGroupXMLTemplate.App_PerformClientGroupReq.clientGroupDetail.clientGroup.clientGroupName = $clientGroup
    $clientGroupXMLTemplate.Save((Join-Path $CurrentDir "get_clientgroup_template.xml"))
}

Function Get-ClientGroupComputer() {
    $i = 1
    [xml]$clientGroupXML = qoperation execute -af (Join-Path $CurrentDir "get_clientgroup_template.xml")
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

    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ネットワークルート設定の構成") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.configureFirewallSettings
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ネットワークルート設定の構成-基本") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.isTrivialConfig
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミング接続-エンティティ") -Value ($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.restrictionTo.entity.clientGroupName -join '; ')
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミング接続-状態") -Value ($clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.restrictionTo.state -join '; ')
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". インカミングポート") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.firewallOptions.tunnelconnectionPort
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". キープアライブ、秒") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.firewallOptions.keepAliveSeconds
    $clientGroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". トンネル初期化、秒") -Value $clientGroupXML.App_PerformClientGroupResp.clientGroupDetail.firewallConfiguration.firewallOptions.tunnelInitSeconds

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
    #$clientGroupEntries
    return ObjectToArray $head $clientGroupEntries
}

#---------------------------------------------------------------------
# Collect SubClient information
#---------------------------------------------------------------------
Function Get-SubclientName() {
    $clientComputerName = Get-ClientComputerName
    
    $subclientCSVALL= @();
    
    foreach ($client in $clientComputerName) {
        $client = ([string]$client).Trim()
        $subclientCSV = (qoperation execscript -sn GetSubclients.sql -si $client -format csv | 
                ConvertFrom-Csv |
                Where-Object {$_.id -ne "--" -and $_.id -ne "Qscript Execution Succeeded!"} |
                Select-Object *,@{Name='clientComputerName'; Expression={$client}})
        $subclientCSVALL += @($subclientCSV)
    }
    #Write-host $subclientCSVALL.subclientName
    return $subclientCSVALL
}

Function Modify-SubclientTemplateXML() {
    Param($subclient)

    [xml]$subclientXMLTemplate = Get-Content (Join-Path $CurrentDir "get_subclient_template.xml")
    $subclientXMLTemplate.App_GetSubClientPropertiesRequest.association.entity.subclientName = $subclient.subclientName
    $subclientXMLTemplate.App_GetSubClientPropertiesRequest.association.entity.appName = $subclient.iDA
    $subclientXMLTemplate.App_GetSubClientPropertiesRequest.association.entity.clientName = ([string]$subclient.clientComputerName).Trim()
    $subclientXMLTemplate.Save((Join-Path $CurrentDir "get_subclient_template.xml"))
}

Function Get-Subclient() {
    $i = 1
    [xml]$subclientXML = qoperation execute -af (Join-Path $CurrentDir "get_subclient_template.xml")
    $subclientObject = New-Object PSObject
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". クライアント名") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.subClientEntity.clientName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". iDataAgent") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.subClientEntity.appName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". バックアップセット") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.subClientEntity.backupsetName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". サブクライアント名") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.subClientEntity.subclientName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 表示名") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.subClientEntity.displayName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". VSSの使用") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.fsSubClientProp.useVSS
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". VSSオプション") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.fsSubClientProp.vssOptions
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". VSSファイルオプション") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.fsSubClientProp.useVssForAllFilesOptions
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 説明") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.commonProperties.description
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". サブクライアントのコンテンツ") -Value ($subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.content.path -join '; ')
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ストレージポリシー") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.commonProperties.storageDevice.dataBackupStoragePolicy.storagePolicyName
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ソフトウェア圧縮") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.commonProperties.storageDevice.softwareCompression
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 重複排除の有効") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.commonProperties.storageDevice.deDuplicationOptions.enableDeduplication
    $subclientObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 署名を生成") -Value $subclientXML.App_GetSubClientPropertiesResponse.subClientProperties.commonProperties.storageDevice.deDuplicationOptions.generateSignature
    return $subclientObject
}
Function Collect-Subclient() {
    Param($head)
    $proc = "Collecting Subclient information"

    $subclientALL = Get-SubClientName
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    $subClientEntries = @()
    foreach ($subclient in $subclientALL) {
        #Write-Host $client

        Modify-SubclientTemplateXML $subclient
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }

        $subclientEntries += Get-Subclient
        If(Check-Error -ne 0) {
            Write-Log "Error:" "$($proc)"
        } else {
            Write-Log "Info:" "$($proc) - Done"
        }
    }
    #$subclientEntries
    return ObjectToArray $head $subclientEntries
}

#---------------------------------------------------------------------
# Collect User information
#---------------------------------------------------------------------
Function Get-User() {
    $i = 1
    [xml]$userXML = qoperation execute -af (Join-Path $CurrentDir "get_user_template.xml")
    $userObjectArray = @()

    foreach ($user in $userXML.App_GetUserPropertiesResponse.users) {
        $i = 1
        $userObject = New-Object PSObject
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザー名") -Value $user.userEntity.userName
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザーId") -Value $user.userEntity.userId
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". フルネーム") -Value $user.fullName
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 電子メールID") -Value $user.email
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 説明") -Value $user.description
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 有効") -Value $user.enableUser
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". パスワードの有効期間") -Value $user.agePasswordDays
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザーグループのクォータ設定を継承") -Value $user.inheritGroupQuotaSettings
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ファイルシステムのクォータを強制的に使用") -Value $user.enforceFSQuota
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". データ保護を無効化にするクォータ使用率の超過値") -Value $user.quotaLimitInGB
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザーグループEdge Driveクォータ設定を継承") -Value ($user.enforceEdgeDriveQuota -eq "false").tostring().toLower()
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Edge Driveクォータを強制的に使用") -Value $user.enforceEdgeDriveQuota
        $userObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Edge Driveクォータがこれを超過したときに新しいデータのアップロードを無効化") -Value $user.edgeDriveQuotaLimitInGB
        $userObjectArray += $userObject
    }
    return $userObjectArray
}
Function Collect-User() {
    Param($head)
    $proc = "Collecting User information"

    $userEntries = Get-User
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    #$userEntries
    return ObjectToArray $head $userEntries
}

#---------------------------------------------------------------------
# Collect UserGroup information
#---------------------------------------------------------------------
Function Get-Usergroup() {
    $i = 1
    [xml]$usergroupXML = qoperation execute -af (Join-Path $CurrentDir "get_usergroup_template.xml")
    $usergroupObjectArray = @()

    foreach ($usergroup in $usergroupXML.App_GetUserGroupPropertiesResponse.userGroups) {
        $i = 1
        $usergroupObject = New-Object PSObject
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザーグループ名") -Value $usergroup.userGroupEntity.userGroupName
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ユーザーグループId") -Value $usergroup.userGroupEntity.userGroupId
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 説明") -Value $usergroup.description
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 有効") -Value $usergroup.enabled 
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". ファイルシステムのクォータを強制的に使用") -Value $usergroup.enforceFSQuota
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". データ保護を無効化にするクォータ使用率の超過値") -Value $usergroup.quotaLimitInGB
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Edge Driveクォータを強制的に使用") -Value $usergroup.enforceEdgeDriveQuota
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". Edge Driveクォータがこれを超過したときに新しいデータのアップロードを無効化") -Value $usergroup.edgeDriveQuotaLimitInGB
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". パスワードの有効期限") -Value $usergroup.agePasswordDays
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 関連付けられたメンバー") -Value ($usergroup.users.userName -join '; ')
        $usergroupObject | Add-Member NoteProperty -Name ("{0:D2}" -f $i++ + ". 二要素設定の有効化") -Value $usergroup.enableTwoFactorAuthentication
        $usergroupObjectArray += $usergroupObject
    }
    return $usergroupObjectArray
}
Function Collect-Usergroup() {
    Param($head)
    $proc = "Collecting Usergroup information"

    $usergroupEntries = Get-Usergroup
    If(Check-Error -ne 0) {
        Write-Log "Error:" "$($proc)"
    } else {
        Write-Log "Info:" "$($proc) - Done"
    }

    #$usergroupEntries
    return ObjectToArray $head $usergroupEntries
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
    $Yellow = '$this.Subsubcategory -ne "#####" -and $this.Subsubcategory -ne "-" -and $this.Subsubcategory%2 -eq 0'
    $Green = '$this.Subsubcategory -ne "#####" -and $this.Subsubcategory -ne "-" -and $this.Subsubcategory%2  -ne 0'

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
# Main
#---------------------------------------------------------------------
# Computer Name
$ComputerName = ([System.Net.Dns]::GetHostByName((hostname)).HostName)

# Date String
$DateStr = Get-Date -Format "yyyyMMdd-HHmmss"

# Out CSV File
$Outfile = Join-Path $CurrentDir "Commvault_$($ComputerName)_$($DateStr).csv"
# Out Excel File
$ExcelOutfile = Join-Path $CurrentDir "Commvault_$($ComputerName)_$($DateStr).xlsx"
# Out Html File
$HtmlOutfile = Join-Path $CurrentDir "Commvault_$($ComputerName)_$($DateStr).html"

$i = 1
$CollectCommServeInfo = @()
Connect-CommCell
$CollectCommServeInfo += Collect-ClientComputer ("{0:D2}" -f $i++ + ". Client Computer Information")
$CollectCommServeInfo += Collect-ClientComputerGroup ("{0:D2}" -f $i++ + ". Client Computer Group Information")
$CollectCommServeInfo += Collect-Subclient ("{0:D2}" -f $i++ + ". Subclient Information")
$CollectCommServeInfo += Collect-User ("{0:D2}" -f $i++ + ". User Information")
$CollectCommServeInfo += Collect-Usergroup ("{0:D2}" -f $i++ + ". Usergroup Information")

If ($Excel) {
    Export-ExcelOutFile $CollectCommServeInfo $ExcelOutfile
} elseif ($Html) {
    Export-HTMLOutFile $CollectCommServeInfo $HtmlOutfile
} else {
    Export-CSVOutFile $CollectCommServeInfo $Outfile
}
qlogout

If(Check-Error -ne 0) {
    Write-Log "Error:" "$($proc)"
} else {
    Write-Log "Info:" "$($proc) - Done"
}

Write-Verbose "=====> Finished <====="