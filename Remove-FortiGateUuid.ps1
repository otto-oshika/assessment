#requires -Version 5.1
<#
.SYNOPSIS
  FortiGateコンフィグから「set uuid」設定行を削除し、新しいコンフィグファイルを作成します。

.DESCRIPTION
  - 引数指定時はCLIモード
  - 引数なしで起動するとGUIモード（Windows Forms）
  - 元ファイルは変更しません
  - 出力先を省略すると、入力ファイルと同じフォルダーへ「_uuid_removed」を付けて保存します
  - UTF-8 BOM、UTF-16 LE/BE、その他（Windows既定コードページ）を簡易判定して維持します

.EXAMPLE
  .\Remove-FortiGateUuid.ps1

.EXAMPLE
  .\Remove-FortiGateUuid.ps1 -InputPath "C:\Config\FGT.conf"

.EXAMPLE
  .\Remove-FortiGateUuid.ps1 -InputPath "C:\Config\FGT.conf" -OutputPath "C:\Config\FGT_clean.conf"
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$InputPath,

    [Parameter(Position = 1)]
    [string]$OutputPath,

    [switch]$NoGui
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-DetectedEncoding {
    param([Parameter(Mandatory)][string]$Path)

    $bytes = [System.IO.File]::ReadAllBytes($Path)

    if ($bytes.Length -ge 3 -and
        $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.UTF8Encoding]::new($true)
    }

    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.UnicodeEncoding]::new($false, $true)
    }

    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [System.Text.UnicodeEncoding]::new($true, $true)
    }

    # BOMなしUTF-8として厳密に読める場合はUTF-8（BOMなし）と判定します。
    try {
        $strictUtf8 = [System.Text.UTF8Encoding]::new($false, $true)
        $null = $strictUtf8.GetString($bytes)
        return [System.Text.UTF8Encoding]::new($false)
    }
    catch {
        # FortiGate設定に日本語などが含まれるANSIファイルを考慮し、Windows既定を使用します。
        return [System.Text.Encoding]::Default
    }
}

function Get-DefaultOutputPath {
    param([Parameter(Mandatory)][string]$SourcePath)

    $fullPath = [System.IO.Path]::GetFullPath($SourcePath)
    $directory = [System.IO.Path]::GetDirectoryName($fullPath)
    $fileName = [System.IO.Path]::GetFileNameWithoutExtension($fullPath)
    $extension = [System.IO.Path]::GetExtension($fullPath)

    if ([string]::IsNullOrWhiteSpace($extension)) {
        $extension = '.conf'
    }

    $candidate = Join-Path $directory ($fileName + '_uuid_removed' + $extension)
    $number = 1
    while (Test-Path -LiteralPath $candidate) {
        $candidate = Join-Path $directory ($fileName + '_uuid_removed_' + $number + $extension)
        $number++
    }
    return $candidate
}

function Remove-FortiGateUuid {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourcePath,
        [string]$DestinationPath
    )

    if (-not (Test-Path -LiteralPath $SourcePath -PathType Leaf)) {
        throw "入力ファイルが見つかりません: $SourcePath"
    }

    $sourceFullPath = [System.IO.Path]::GetFullPath($SourcePath)
    if ([string]::IsNullOrWhiteSpace($DestinationPath)) {
        $DestinationPath = Get-DefaultOutputPath -SourcePath $sourceFullPath
    }
    $destinationFullPath = [System.IO.Path]::GetFullPath($DestinationPath)

    if ($sourceFullPath -eq $destinationFullPath) {
        throw '入力ファイルと出力ファイルには別のパスを指定してください。'
    }

    $destinationDirectory = [System.IO.Path]::GetDirectoryName($destinationFullPath)
    if (-not (Test-Path -LiteralPath $destinationDirectory -PathType Container)) {
        [System.IO.Directory]::CreateDirectory($destinationDirectory) | Out-Null
    }

    $encoding = Get-DetectedEncoding -Path $sourceFullPath
    $content = [System.IO.File]::ReadAllText($sourceFullPath, $encoding)

    # 行頭の空白を許容し、「set uuid」で始まる設定行だけを対象にします。
    $pattern = '(?m)^[\t ]*set[\t ]+uuid\b[^\r\n]*(?:\r\n|\n|\r|$)'
    $matches = [System.Text.RegularExpressions.Regex]::Matches($content, $pattern)
    $cleaned = [System.Text.RegularExpressions.Regex]::Replace($content, $pattern, '')

    # 最後の改行がないUUID行を削除した場合にも、余計な内容は加えません。
    [System.IO.File]::WriteAllText($destinationFullPath, $cleaned, $encoding)

    [pscustomobject]@{
        InputPath     = $sourceFullPath
        OutputPath    = $destinationFullPath
        RemovedCount  = $matches.Count
        Encoding      = $encoding.WebName
        OutputExists  = Test-Path -LiteralPath $destinationFullPath -PathType Leaf
    }
}

function Show-Ui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'FortiGate UUID行削除ツール'
    $form.StartPosition = 'CenterScreen'
    $form.ClientSize = New-Object System.Drawing.Size(720, 245)
    $form.MinimumSize = New-Object System.Drawing.Size(600, 284)
    $form.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9)

    $label = New-Object System.Windows.Forms.Label
    $label.Text = 'FortiGateコンフィグファイルを指定してください。元ファイルは変更しません。'
    $label.AutoSize = $true
    $label.Location = New-Object System.Drawing.Point(20, 20)
    $form.Controls.Add($label)

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Location = New-Object System.Drawing.Point(20, 55)
    $textBox.Size = New-Object System.Drawing.Size(570, 25)
    $textBox.Anchor = 'Top,Left,Right'
    $form.Controls.Add($textBox)

    $browseButton = New-Object System.Windows.Forms.Button
    $browseButton.Text = '参照...'
    $browseButton.Location = New-Object System.Drawing.Point(605, 53)
    $browseButton.Size = New-Object System.Drawing.Size(90, 29)
    $browseButton.Anchor = 'Top,Right'
    $form.Controls.Add($browseButton)

    $runButton = New-Object System.Windows.Forms.Button
    $runButton.Text = 'UUID行を削除して保存'
    $runButton.Location = New-Object System.Drawing.Point(20, 100)
    $runButton.Size = New-Object System.Drawing.Size(190, 36)
    $form.Controls.Add($runButton)

    $openButton = New-Object System.Windows.Forms.Button
    $openButton.Text = '出力フォルダーを開く'
    $openButton.Location = New-Object System.Drawing.Point(225, 100)
    $openButton.Size = New-Object System.Drawing.Size(170, 36)
    $openButton.Enabled = $false
    $form.Controls.Add($openButton)

    $status = New-Object System.Windows.Forms.Label
    $status.Text = '待機中'
    $status.Location = New-Object System.Drawing.Point(20, 160)
    $status.Size = New-Object System.Drawing.Size(675, 60)
    $status.Anchor = 'Top,Bottom,Left,Right'
    $form.Controls.Add($status)

    $script:lastOutputPath = $null

    $browseButton.Add_Click({
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = 'FortiGateコンフィグファイルを選択'
        $dialog.Filter = 'Config/Text files (*.conf;*.cfg;*.txt)|*.conf;*.cfg;*.txt|All files (*.*)|*.*'
        $dialog.CheckFileExists = $true
        $dialog.Multiselect = $false
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $textBox.Text = $dialog.FileName
            $status.Text = 'ファイルを選択しました。実行ボタンを押してください。'
        }
        $dialog.Dispose()
    })

    $runButton.Add_Click({
        try {
            $runButton.Enabled = $false
            $status.Text = '処理中...'
            $form.Refresh()

            $result = Remove-FortiGateUuid -SourcePath $textBox.Text
            $script:lastOutputPath = $result.OutputPath
            $openButton.Enabled = $true
            $status.Text = "完了: $($result.RemovedCount) 行を削除しました。`r`n出力: $($result.OutputPath)"

            [System.Windows.Forms.MessageBox]::Show(
                "set uuid 行を $($result.RemovedCount) 行削除しました。`r`n`r`n出力ファイル:`r`n$($result.OutputPath)",
                '処理完了',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
        }
        catch {
            $status.Text = "エラー: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show(
                $_.Exception.Message,
                'エラー',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            ) | Out-Null
        }
        finally {
            $runButton.Enabled = $true
        }
    })

    $openButton.Add_Click({
        if ($script:lastOutputPath -and (Test-Path -LiteralPath $script:lastOutputPath)) {
            Start-Process explorer.exe -ArgumentList ('/select,"' + $script:lastOutputPath + '"')
        }
    })

    $form.AcceptButton = $runButton
    [void]$form.ShowDialog()
    $form.Dispose()
}

try {
    if (-not [string]::IsNullOrWhiteSpace($InputPath)) {
        $result = Remove-FortiGateUuid -SourcePath $InputPath -DestinationPath $OutputPath
        Write-Host "完了: set uuid 行を $($result.RemovedCount) 行削除しました。" -ForegroundColor Green
        Write-Host "出力ファイル: $($result.OutputPath)"
        Write-Host "文字コード: $($result.Encoding)"
        exit 0
    }

    if ($NoGui) {
        throw '-NoGuiを指定する場合は、-InputPathも指定してください。'
    }

    Show-Ui
}
catch {
    Write-Error $_.Exception.Message
    exit 1
}
