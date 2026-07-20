Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 创建主窗口
$form = New-Object System.Windows.Forms.Form
$form.Text = "重复文件清理器 (MD5)"
$form.Size = New-Object System.Drawing.Size(800,600)
$form.StartPosition = "CenterScreen"

# 文件夹选择
$labelPath = New-Object System.Windows.Forms.Label
$labelPath.Text = "目标目录:"
$labelPath.Location = New-Object System.Drawing.Point(10,20)
$labelPath.Size = New-Object System.Drawing.Size(80,25)
$form.Controls.Add($labelPath)

$textBoxPath = New-Object System.Windows.Forms.TextBox
$textBoxPath.Location = New-Object System.Drawing.Point(100,20)
$textBoxPath.Size = New-Object System.Drawing.Size(500,25)
$textBoxPath.Text = (Split-Path -Parent $MyInvocation.MyCommand.Path)
$form.Controls.Add($textBoxPath)

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = "浏览..."
$btnBrowse.Location = New-Object System.Drawing.Point(610,20)
$btnBrowse.Size = New-Object System.Drawing.Size(80,25)
$btnBrowse.Add_Click({
    $folderDialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderDialog.Description = "选择要扫描的目录"
    if ($folderDialog.ShowDialog() -eq "OK") {
        $textBoxPath.Text = $folderDialog.SelectedPath
    }
})
$form.Controls.Add($btnBrowse)

# 递归复选框
$chkRecurse = New-Object System.Windows.Forms.CheckBox
$chkRecurse.Text = "递归子目录"
$chkRecurse.Location = New-Object System.Drawing.Point(100,60)
$chkRecurse.Size = New-Object System.Drawing.Size(120,25)
$form.Controls.Add($chkRecurse)

# 开始扫描按钮
$btnScan = New-Object System.Windows.Forms.Button
$btnScan.Text = "1. 扫描并分组"
$btnScan.Location = New-Object System.Drawing.Point(100,100)
$btnScan.Size = New-Object System.Drawing.Size(150,30)
$form.Controls.Add($btnScan)

# 显示结果的文本框（只读）
$txtResult = New-Object System.Windows.Forms.TextBox
$txtResult.Multiline = $true
$txtResult.ScrollBars = "Vertical"
$txtResult.ReadOnly = $true
$txtResult.Location = New-Object System.Drawing.Point(20,150)
$txtResult.Size = New-Object System.Drawing.Size(740,300)
$form.Controls.Add($txtResult)

# 进度条
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(20,470)
$progressBar.Size = New-Object System.Drawing.Size(740,25)
$form.Controls.Add($progressBar)

# 执行删除按钮
$btnDelete = New-Object System.Windows.Forms.Button
$btnDelete.Text = "2. 执行删除（慎用）"
$btnDelete.Enabled = $false
$btnDelete.Location = New-Object System.Drawing.Point(100,520)
$btnDelete.Size = New-Object System.Drawing.Size(150,30)
$form.Controls.Add($btnDelete)

# 查看日志按钮
$btnLog = New-Object System.Windows.Forms.Button
$btnLog.Text = "查看日志"
$btnLog.Enabled = $false
$btnLog.Location = New-Object System.Drawing.Point(300,520)
$btnLog.Size = New-Object System.Drawing.Size(100,30)
$form.Controls.Add($btnLog)

# 状态标签
$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "就绪"
$lblStatus.Location = New-Object System.Drawing.Point(20,560)
$lblStatus.Size = New-Object System.Drawing.Size(740,25)
$form.Controls.Add($lblStatus)

# 全局变量存储分组结果和日志路径
$script:groups = $null
$script:logPath = $null

# 扫描逻辑（已修复 -LiteralPath）
$btnScan.Add_Click({
    # 关键修复：去除首尾空格，并使用 -LiteralPath
    $path = $textBoxPath.Text.Trim()
    if (-not (Test-Path -LiteralPath $path)) {
        [System.Windows.Forms.MessageBox]::Show("目录不存在！`n请检查路径是否有效。", "错误")
        return
    }
    $btnScan.Enabled = $false
    $btnDelete.Enabled = $false
    $txtResult.Clear()
    $lblStatus.Text = "正在扫描文件..."
    $progressBar.Value = 0

    # 使用 -LiteralPath 获取文件，避免通配符干扰
    $files = Get-ChildItem -File -LiteralPath $path -Recurse:$chkRecurse.Checked
    if ($files.Count -eq 0) {
        $txtResult.AppendText("没有找到文件。`r`n")
        $lblStatus.Text = "完成，无文件"
        $btnScan.Enabled = $true
        return
    }
    $txtResult.AppendText("找到 $($files.Count) 个文件，开始计算 MD5...`r`n")

    # 计算MD5并分组
    $groups = @{}
    $total = $files.Count
    $i = 0
    $skipped = 0
    $logEntries = @()

    foreach ($f in $files) {
        $i++
        $percent = [int](($i / $total) * 100)
        $progressBar.Value = $percent
        $lblStatus.Text = "处理: $($f.Name) ($i/$total)"
        
        try {
            # Get-FileHash 也使用 -LiteralPath
            $hashInfo = Get-FileHash -LiteralPath $f.FullName -Algorithm MD5 -ErrorAction Stop
            $hash = $hashInfo.Hash
        } catch {
            $skipped++
            $logEntries += [PSCustomObject]@{ TimeStamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss"); FilePath = $f.FullName; MD5 = "ERROR"; Action = "Skipped"; Reason = $_.Exception.Message }
            continue
        }
        if (-not $groups.ContainsKey($hash)) { $groups[$hash] = @() }
        $groups[$hash] += $f
    }

    $script:groups = $groups
    $txtResult.AppendText("`r`n计算完成。共 $($groups.Count) 个唯一MD5，跳过 $skipped 个。`r`n")

    # 显示分组摘要
    $dupCount = ($groups.Values | Where-Object { $_.Count -gt 1 }).Count
    $txtResult.AppendText("重复组数: $dupCount`r`n")
    $txtResult.AppendText("-----------------------------`r`n")
    $idx = 0
    foreach ($key in $groups.Keys) {
        $group = $groups[$key]
        if ($group.Count -gt 1) {
            $idx++
            $txtResult.AppendText("组$idx (MD5: $key) 共 $($group.Count) 个文件：`r`n")
            $sorted = $group | Sort-Object { $_.Name.Length }, Name
            $keep = $sorted[0]
            $txtResult.AppendText("  保留: $($keep.Name) (长度 $($keep.Name.Length))`r`n")
            for ($j = 1; $j -lt $sorted.Count; $j++) {
                $txtResult.AppendText("  删除: $($sorted[$j].Name) (长度 $($sorted[$j].Name.Length))`r`n")
            }
        }
    }

    # 生成日志路径（保存扫描摘要）
    $logPath = Join-Path $path "DuplicateCleaner_$(Get-Date -Format yyyyMMdd_HHmmss).csv"
    $script:logPath = $logPath
    # 先写入扫描摘要
    $logEntries | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8

    $lblStatus.Text = "扫描完成，请点击「执行删除」"
    $btnScan.Enabled = $true
    $btnDelete.Enabled = $true
    $btnLog.Enabled = $true
    $progressBar.Value = 100
})

# 删除逻辑（无改动，但已使用 -LiteralPath 删除）
$btnDelete.Add_Click({
    if ($script:groups -eq $null) {
        [System.Windows.Forms.MessageBox]::Show("请先执行扫描！", "提示")
        return
    }
    $result = [System.Windows.Forms.MessageBox]::Show("确认要删除重复文件吗？（仅保留每个MD5组中最短文件名）", "确认删除", "YesNo", "Warning")
    if ($result -eq "No") { return }

    $btnDelete.Enabled = $false
    $removed = 0
    $logEntries = @()

    foreach ($key in $script:groups.Keys) {
        $group = $script:groups[$key]
        if ($group.Count -gt 1) {
            $sorted = $group | Sort-Object { $_.Name.Length }, Name
            $keep = $sorted[0]
            $logEntries += [PSCustomObject]@{ TimeStamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss"); FilePath = $keep.FullName; MD5 = $key; Action = "Keep"; Reason = "最短文件名" }
            for ($j = 1; $j -lt $sorted.Count; $j++) {
                $del = $sorted[$j]
                try {
                    Remove-Item -LiteralPath $del.FullName -Force -ErrorAction Stop
                    $removed++
                    $action = "Deleted"
                    $reason = "MD5重复，保留 $($keep.Name)"
                } catch {
                    $action = "DeleteFailed"
                    $reason = $_.Exception.Message
                }
                $logEntries += [PSCustomObject]@{ TimeStamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss"); FilePath = $del.FullName; MD5 = $key; Action = $action; Reason = $reason }
            }
        } else {
            $logEntries += [PSCustomObject]@{ TimeStamp = (Get-Date -Format "yyyy-MM-dd HH:mm:ss"); FilePath = $group[0].FullName; MD5 = $key; Action = "Unique"; Reason = "无重复" }
        }
    }

    # 导出完整日志（覆盖之前的摘要）
    $logEntries | Export-Csv -LiteralPath $script:logPath -NoTypeInformation -Encoding UTF8

    $txtResult.AppendText("`r`n删除完成！共删除 $removed 个文件。`r`n")
    $lblStatus.Text = "删除完成，已删除 $removed 个文件。日志: $script:logPath"
    $btnDelete.Enabled = $false
    $btnLog.Enabled = $true
})

# 查看日志按钮
$btnLog.Add_Click({
    if ($script:logPath -and (Test-Path -LiteralPath $script:logPath)) {
        Start-Process -FilePath $script:logPath
    } else {
        [System.Windows.Forms.MessageBox]::Show("日志文件不存在", "提示")
    }
})

# 启动窗体
$form.ShowDialog() | Out-Null