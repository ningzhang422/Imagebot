@echo off
setlocal
set "IMGDIR=%~dp0"
set "SELF=%~f0"
powershell -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -Command "$m='#=='+'PS'+'==#'; $raw=[IO.File]::ReadAllText($env:SELF,[Text.Encoding]::UTF8); try { iex (($raw -split [regex]::Escape($m),2)[1]) } catch { Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.MessageBox]::Show($_.ToString(),'Error') }"
endlocal
exit /b

#==PS==#
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$dir = $env:IMGDIR
if (-not $dir) { $dir = (Get-Location).Path }
$dir = $dir.TrimEnd('\')
$exts = @('.jpg','.jpeg','.png','.bmp','.gif','.tif','.tiff')
$outSubName = '已处理'

function Add-Log([string]$msg) {
    [void]$lst.Items.Add($msg)
    $lst.TopIndex = $lst.Items.Count - 1
}

# ============ 工作线程脚本:独立处理一张图片 ============
# ==WORKER-BEGIN==
$workerSB = {
    param($path, $o)
    Add-Type -AssemblyName System.Drawing

    function Encode-Img($image, [string]$targetExt, [int]$quality, $codec) {
        $msOut = New-Object System.IO.MemoryStream
        if ($targetExt -eq '.jpg') {
            $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
            $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]$quality)
            $image.Save($msOut, $codec, $ep)
            $ep.Dispose()
        } else {
            $fmt = switch ($targetExt) {
                '.png' { [System.Drawing.Imaging.ImageFormat]::Png }
                '.bmp' { [System.Drawing.Imaging.ImageFormat]::Bmp }
                '.gif' { [System.Drawing.Imaging.ImageFormat]::Gif }
                '.tif' { [System.Drawing.Imaging.ImageFormat]::Tiff }
            }
            $image.Save($msOut, $fmt)
        }
        $bytes = $msOut.ToArray()
        $msOut.Dispose()
        return ,$bytes
    }

    function Resize-Img($image, [int]$nw, [int]$nh) {
        $b = New-Object System.Drawing.Bitmap($nw, $nh)
        $g = [System.Drawing.Graphics]::FromImage($b)
        $g.CompositingMode = [System.Drawing.Drawing2D.CompositingMode]::SourceCopy
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBilinear
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $g.DrawImage($image, 0, 0, $nw, $nh)
        $g.Dispose()
        return $b
    }

    $name = [System.IO.Path]::GetFileName($path)
    $ms = $null; $img = $null; $work = $null
    try {
        $jpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
        $beforeLen = (Get-Item -LiteralPath $path).Length
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $ms = New-Object System.IO.MemoryStream(,$bytes)
        $img = [System.Drawing.Image]::FromStream($ms, $false, $false)
        $work = $img

        # 按 EXIF 方向自动转正
        if ($img.PropertyIdList -contains 274) {
            $ori = [int]$img.GetPropertyItem(274).Value[0]
            switch ($ori) {
                3 { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
                6 { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
                8 { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
            }
            if ($ori -ne 1) { $img.RemovePropertyItem(274) }
        }

        # 裁切与最长边缩放合并为一次绘制
        $srcW = $work.Width; $srcH = $work.Height
        $sx = 0; $sy = 0; $cropW = $srcW; $cropH = $srcH
        if ($o.Crop -and $srcW -ne $srcH) {
            $side = [Math]::Min($srcW, $srcH)
            $sx = [int][Math]::Floor(($srcW - $side) / 2)
            $sy = [int][Math]::Floor(($srcH - $side) / 2)
            $cropW = $side; $cropH = $side
        }
        $outW = $cropW; $outH = $cropH
        if ($o.Compress -and $o.MaxSide -gt 0) {
            $longest = [Math]::Max($outW, $outH)
            if ($longest -gt $o.MaxSide) {
                $scale = $o.MaxSide / $longest
                $outW = [Math]::Max(1, [int][Math]::Round($outW * $scale))
                $outH = [Math]::Max(1, [int][Math]::Round($outH * $scale))
            }
        }
        if ($outW -ne $srcW -or $outH -ne $srcH) {
            $bmp = New-Object System.Drawing.Bitmap($outW, $outH)
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            $g.CompositingMode = [System.Drawing.Drawing2D.CompositingMode]::SourceCopy
            $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBilinear
            $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
            $g.DrawImage($work, (New-Object System.Drawing.Rectangle(0,0,$outW,$outH)), (New-Object System.Drawing.Rectangle($sx,$sy,$cropW,$cropH)), [System.Drawing.GraphicsUnit]::Pixel)
            $g.Dispose()
            if ($work -ne $img) { $work.Dispose() }
            $work = $bmp
        }

        # 确定输出格式
        $srcExt = [System.IO.Path]::GetExtension($path).ToLower()
        if ($srcExt -eq '.jpeg') { $srcExt = '.jpg' }
        if ($srcExt -eq '.tiff') { $srcExt = '.tif' }
        $targetExt = switch ($o.Fmt) {
            '保持原格式' { $srcExt }
            'JPG'        { '.jpg' }
            'PNG'        { '.png' }
            'BMP'        { '.bmp' }
            'TIFF'       { '.tif' }
            'GIF'        { '.gif' }
        }

        # 转 JPG:透明区域填充白底
        if ($targetExt -eq '.jpg' -and $srcExt -ne '.jpg') {
            $flat = New-Object System.Drawing.Bitmap($work.Width, $work.Height)
            $gf = [System.Drawing.Graphics]::FromImage($flat)
            $gf.Clear([System.Drawing.Color]::White)
            $gf.DrawImage($work, 0, 0, $work.Width, $work.Height)
            $gf.Dispose()
            if ($work -ne $img) { $work.Dispose() }
            $work = $flat
        }

        # 编码 + 大小上限控制
        $userQ = if ($o.Compress) { $o.Quality } else { 95 }
        $quality = $userQ
        $data = Encode-Img $work $targetExt $quality $jpegCodec
        $capNote = ''

        if ($o.Compress -and $o.LimitKB -gt 0 -and $data.Length -gt ($o.LimitKB * 1024)) {
            $limitBytes = $o.LimitKB * 1024

            # 第一步:JPG 二分搜索不超限的最高质量(最低 10)
            if ($targetExt -eq '.jpg') {
                $dMin = Encode-Img $work '.jpg' 10 $jpegCodec
                if ($dMin.Length -le $limitBytes) {
                    $lo = 10; $hi = $quality
                    $data = $dMin; $quality = 10
                    while ($hi - $lo -gt 4) {
                        $mid = [int](($lo + $hi) / 2)
                        $d = Encode-Img $work '.jpg' $mid $jpegCodec
                        if ($d.Length -le $limitBytes) { $lo = $mid; $data = $d; $quality = $mid } else { $hi = $mid }
                    }
                } else {
                    $data = $dMin; $quality = 10
                }
            }

            # 第二步:仍超限(PNG/BMP 等只有这一步):按 √(上限/当前) 一步跳到目标尺寸
            $guard = 0
            while ($data.Length -gt $limitBytes -and $guard -lt 6 -and [Math]::Min($work.Width, $work.Height) -gt 50) {
                $guard++
                $ratio = [Math]::Min(0.95, [Math]::Sqrt($limitBytes / $data.Length) * 0.92)
                $nw = [Math]::Max(50, [int]($work.Width * $ratio))
                $nh = [Math]::Max(50, [int]($work.Height * $ratio))
                $small = Resize-Img $work $nw $nh
                if ($work -ne $img) { $work.Dispose() }
                $work = $small
                $data = Encode-Img $work $targetExt $quality $jpegCodec
            }

            if ($data.Length -gt $limitBytes) {
                $capNote = '（已达最小尺寸仍超限）'
            } else {
                $capNote = "（自动压至 $($work.Width)x$($work.Height)" + $(if ($targetExt -eq '.jpg' -and $quality -lt $userQ) { " 质量$quality" } else { '' }) + '）'
            }
        }

        # 写出文件
        $base = [System.IO.Path]::GetFileNameWithoutExtension($path)
        $outPath = Join-Path $o.TargetDir ($base + $targetExt)
        [System.IO.File]::WriteAllBytes($outPath, $data)

        # 覆盖模式下转换了格式:删除原文件(大小写不同视为同一文件)
        if ($o.Overwrite -and -not [string]::Equals($outPath, $path, [System.StringComparison]::OrdinalIgnoreCase)) {
            Remove-Item -LiteralPath $path -Force
        }

        return [pscustomobject]@{
            Ok = $true; Name = $name; OutName = ($base + $targetExt)
            BeforeKB = [Math]::Round($beforeLen / 1KB); AfterKB = [Math]::Round($data.Length / 1KB); Note = $capNote
        }
    } catch {
        return [pscustomobject]@{ Ok = $false; Name = $name; Err = $_.Exception.Message }
    } finally {
        if ($work -and $work -ne $img) { $work.Dispose() }
        if ($img) { $img.Dispose() }
        if ($ms) { $ms.Dispose() }
    }
}
# ==WORKER-END==

# ============ 界面 ============
$form = New-Object System.Windows.Forms.Form
$form.Text = '图片批量处理工具'
$form.ClientSize = New-Object System.Drawing.Size(520,683)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI',9)

$lblDir = New-Object System.Windows.Forms.Label
$lblDir.Location = New-Object System.Drawing.Point(15,12)
$lblDir.Size = New-Object System.Drawing.Size(490,18)
$lblDir.AutoEllipsis = $true
$lblDir.Text = "目标文件夹：$dir"
$form.Controls.Add($lblDir)

# ---- 功能1:压缩 ----
$grpC = New-Object System.Windows.Forms.GroupBox
$grpC.Location = New-Object System.Drawing.Point(15,36)
$grpC.Size = New-Object System.Drawing.Size(490,152)
$grpC.Text = '功能 1：压缩'
$form.Controls.Add($grpC)

$chkCompress = New-Object System.Windows.Forms.CheckBox
$chkCompress.Location = New-Object System.Drawing.Point(15,24)
$chkCompress.Size = New-Object System.Drawing.Size(250,22)
$chkCompress.Text = '启用压缩'
$chkCompress.Checked = $true
$grpC.Controls.Add($chkCompress)

$lblQ = New-Object System.Windows.Forms.Label
$lblQ.Location = New-Object System.Drawing.Point(15,57)
$lblQ.Size = New-Object System.Drawing.Size(75,20)
$lblQ.Text = '质量：75'
$grpC.Controls.Add($lblQ)

$tb = New-Object System.Windows.Forms.TrackBar
$tb.Location = New-Object System.Drawing.Point(92,50)
$tb.Size = New-Object System.Drawing.Size(380,35)
$tb.Minimum = 10
$tb.Maximum = 100
$tb.Value = 75
$tb.TickFrequency = 10
$grpC.Controls.Add($tb)

$lblMax = New-Object System.Windows.Forms.Label
$lblMax.Location = New-Object System.Drawing.Point(15,92)
$lblMax.Size = New-Object System.Drawing.Size(195,20)
$lblMax.Text = '最长边限制（0 = 不缩放）：'
$grpC.Controls.Add($lblMax)

$numMax = New-Object System.Windows.Forms.NumericUpDown
$numMax.Location = New-Object System.Drawing.Point(212,89)
$numMax.Size = New-Object System.Drawing.Size(90,24)
$numMax.Maximum = 20000
$numMax.Increment = 100
$numMax.Value = 0
$grpC.Controls.Add($numMax)

$lblPx = New-Object System.Windows.Forms.Label
$lblPx.Location = New-Object System.Drawing.Point(308,92)
$lblPx.Size = New-Object System.Drawing.Size(50,20)
$lblPx.Text = '像素'
$grpC.Controls.Add($lblPx)

$lblCap = New-Object System.Windows.Forms.Label
$lblCap.Location = New-Object System.Drawing.Point(15,122)
$lblCap.Size = New-Object System.Drawing.Size(195,20)
$lblCap.Text = '大小上限（0 = 不限制）：'
$grpC.Controls.Add($lblCap)

$numCap = New-Object System.Windows.Forms.NumericUpDown
$numCap.Location = New-Object System.Drawing.Point(212,119)
$numCap.Size = New-Object System.Drawing.Size(90,24)
$numCap.Maximum = 1000000
$numCap.Increment = 50
$numCap.Value = 500
$grpC.Controls.Add($numCap)

$lblKb = New-Object System.Windows.Forms.Label
$lblKb.Location = New-Object System.Drawing.Point(308,122)
$lblKb.Size = New-Object System.Drawing.Size(170,20)
$lblKb.Text = 'KB（超限自动降质/缩尺寸）'
$grpC.Controls.Add($lblKb)

# ---- 功能2:裁切 ----
$grpR = New-Object System.Windows.Forms.GroupBox
$grpR.Location = New-Object System.Drawing.Point(15,196)
$grpR.Size = New-Object System.Drawing.Size(490,56)
$grpR.Text = '功能 2：裁切'
$form.Controls.Add($grpR)

$chkCrop = New-Object System.Windows.Forms.CheckBox
$chkCrop.Location = New-Object System.Drawing.Point(15,22)
$chkCrop.Size = New-Object System.Drawing.Size(300,22)
$chkCrop.Text = '居中裁切为 1:1 正方形'
$chkCrop.Checked = $true
$grpR.Controls.Add($chkCrop)

# ---- 功能3:输出格式 ----
$grpF = New-Object System.Windows.Forms.GroupBox
$grpF.Location = New-Object System.Drawing.Point(15,260)
$grpF.Size = New-Object System.Drawing.Size(490,60)
$grpF.Text = '功能 3：输出格式'
$form.Controls.Add($grpF)

$lblFmt = New-Object System.Windows.Forms.Label
$lblFmt.Location = New-Object System.Drawing.Point(15,26)
$lblFmt.Size = New-Object System.Drawing.Size(100,20)
$lblFmt.Text = '导出为：'
$grpF.Controls.Add($lblFmt)

$cmbFmt = New-Object System.Windows.Forms.ComboBox
$cmbFmt.Location = New-Object System.Drawing.Point(115,22)
$cmbFmt.Size = New-Object System.Drawing.Size(180,26)
$cmbFmt.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
[void]$cmbFmt.Items.AddRange(@('保持原格式','JPG','PNG','BMP','TIFF','GIF'))
$cmbFmt.SelectedIndex = 0
$grpF.Controls.Add($cmbFmt)

$lblFmtTip = New-Object System.Windows.Forms.Label
$lblFmtTip.Location = New-Object System.Drawing.Point(305,26)
$lblFmtTip.Size = New-Object System.Drawing.Size(175,20)
$lblFmtTip.Text = '转 JPG 时透明区域填白底'
$lblFmtTip.ForeColor = [System.Drawing.Color]::Gray
$grpF.Controls.Add($lblFmtTip)

# ---- 输出方式 ----
$grpO = New-Object System.Windows.Forms.GroupBox
$grpO.Location = New-Object System.Drawing.Point(15,328)
$grpO.Size = New-Object System.Drawing.Size(490,80)
$grpO.Text = '输出方式'
$form.Controls.Add($grpO)

$rbSub = New-Object System.Windows.Forms.RadioButton
$rbSub.Location = New-Object System.Drawing.Point(15,22)
$rbSub.Size = New-Object System.Drawing.Size(460,22)
$rbSub.Text = '输出到子文件夹「已处理」（推荐，保留原图）'
$rbSub.Checked = $true
$grpO.Controls.Add($rbSub)

$rbOver = New-Object System.Windows.Forms.RadioButton
$rbOver.Location = New-Object System.Drawing.Point(15,48)
$rbOver.Size = New-Object System.Drawing.Size(460,22)
$rbOver.Text = '直接覆盖原图（不可恢复，请谨慎；转格式时删除原文件）'
$grpO.Controls.Add($rbOver)

# ---- 开始按钮 / 进度 / 日志 ----
$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Location = New-Object System.Drawing.Point(15,418)
$btnStart.Size = New-Object System.Drawing.Size(490,40)
$btnStart.Text = '开始处理'
$btnStart.Font = New-Object System.Drawing.Font('Microsoft YaHei UI',11,[System.Drawing.FontStyle]::Bold)
$form.Controls.Add($btnStart)

$pb = New-Object System.Windows.Forms.ProgressBar
$pb.Location = New-Object System.Drawing.Point(15,468)
$pb.Size = New-Object System.Drawing.Size(490,22)
$form.Controls.Add($pb)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Location = New-Object System.Drawing.Point(15,496)
$lblStatus.Size = New-Object System.Drawing.Size(295,18)
$lblStatus.Text = '就绪'
$form.Controls.Add($lblStatus)

$lblTime = New-Object System.Windows.Forms.Label
$lblTime.Location = New-Object System.Drawing.Point(315,496)
$lblTime.Size = New-Object System.Drawing.Size(190,18)
$lblTime.TextAlign = [System.Drawing.ContentAlignment]::TopRight
$lblTime.Text = ''
$form.Controls.Add($lblTime)

$lst = New-Object System.Windows.Forms.ListBox
$lst.Location = New-Object System.Drawing.Point(15,518)
$lst.Size = New-Object System.Drawing.Size(490,150)
$lst.HorizontalScrollbar = $true
$form.Controls.Add($lst)

# ============ 事件 ============
$tb.Add_ValueChanged({ $lblQ.Text = "质量：$($tb.Value)" })

$chkCompress.Add_CheckedChanged({
    $tb.Enabled = $chkCompress.Checked
    $numMax.Enabled = $chkCompress.Checked
    $lblMax.Enabled = $chkCompress.Checked
    $numCap.Enabled = $chkCompress.Checked
    $lblCap.Enabled = $chkCompress.Checked
})

$btnStart.Add_Click({
    if (-not $chkCompress.Checked -and -not $chkCrop.Checked -and $cmbFmt.SelectedIndex -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show('请至少选择一个功能（压缩 / 裁切 / 转换格式）。','提示')
        return
    }

    $files = @(Get-ChildItem -LiteralPath $dir -File | Where-Object { $exts -contains $_.Extension.ToLower() })
    if ($files.Count -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show('当前文件夹未找到图片文件（jpg / jpeg / png / bmp / gif / tif）。','提示')
        return
    }

    if ($rbOver.Checked) {
        $r = [System.Windows.Forms.MessageBox]::Show("将直接覆盖 $($files.Count) 张原图，无法恢复！`n确定继续吗？",'确认覆盖',[System.Windows.Forms.MessageBoxButtons]::YesNo,[System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    $outDir = Join-Path $dir $outSubName
    if ($rbSub.Checked) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
    $targetDir = if ($rbSub.Checked) { $outDir } else { $dir }

    $opts = @{
        Crop      = $chkCrop.Checked
        Compress  = $chkCompress.Checked
        Quality   = [int]$tb.Value
        MaxSide   = [int]$numMax.Value
        LimitKB   = [int]$numCap.Value
        Fmt       = $cmbFmt.SelectedItem.ToString()
        Overwrite = $rbOver.Checked
        TargetDir = $targetDir
    }

    $btnStart.Enabled = $false
    $grpC.Enabled = $false
    $grpR.Enabled = $false
    $grpF.Enabled = $false
    $grpO.Enabled = $false
    $lst.Items.Clear()
    $pb.Maximum = $files.Count
    $pb.Value = 0

    $threads = [Math]::Max(2, [Math]::Min([Environment]::ProcessorCount, $files.Count))
    $pool = $null
    $ok = 0; $fail = 0
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $pool = [runspacefactory]::CreateRunspacePool(1, $threads)
        $pool.Open()
        $workerText = $workerSB.ToString()

        $jobs = @(foreach ($f in $files) {
            $psw = [powershell]::Create()
            $psw.RunspacePool = $pool
            [void]$psw.AddScript($workerText).AddArgument($f.FullName).AddArgument($opts)
            [pscustomobject]@{ PS = $psw; Handle = $psw.BeginInvoke(); Name = $f.Name; Done = $false }
        })

        $lblStatus.Text = "已提交 $($jobs.Count) 个任务，$threads 线程并行处理中…"
        $lblTime.Text = '用时 00:00'
        $doneCount = 0
        while ($doneCount -lt $jobs.Count) {
            $progressed = $false
            foreach ($j in $jobs) {
                if (-not $j.Done -and $j.Handle.IsCompleted) {
                    $j.Done = $true
                    $progressed = $true
                    try {
                        $r = $j.PS.EndInvoke($j.Handle) | Select-Object -First 1
                        if ($r -and $r.Ok) {
                            $ok++
                            Add-Log ("OK    {0} -> {1}    {2:N0} KB -> {3:N0} KB  {4}" -f $r.Name, $r.OutName, $r.BeforeKB, $r.AfterKB, $r.Note)
                        } else {
                            $fail++
                            $err = if ($r) { $r.Err } else { '未知错误' }
                            Add-Log ("失败  {0}  {1}" -f $j.Name, $err)
                        }
                    } catch {
                        $fail++
                        Add-Log ("失败  {0}  {1}" -f $j.Name, $_.Exception.Message)
                    }
                    $j.PS.Dispose()
                    $doneCount++
                }
            }
            if ($progressed) {
                $pb.Value = $doneCount
                $lblStatus.Text = "已完成 $doneCount / $($jobs.Count)（$threads 线程并行）"
            }
            # 计时器:实时显示用时与预计剩余时间
            $el = $sw.Elapsed
            $timeTxt = '用时 {0:00}:{1:00}' -f [Math]::Floor($el.TotalMinutes), $el.Seconds
            if ($doneCount -gt 0 -and $doneCount -lt $jobs.Count) {
                $rem = $el.TotalSeconds / $doneCount * ($jobs.Count - $doneCount)
                $timeTxt += '，剩余约 {0:00}:{1:00}' -f [Math]::Floor($rem / 60), [Math]::Floor($rem % 60)
            }
            $lblTime.Text = $timeTxt

            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 30
        }

        $sw.Stop()
        $elapsed = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
        $lblTime.Text = '总用时 {0:00}:{1:00}' -f [Math]::Floor($sw.Elapsed.TotalMinutes), $sw.Elapsed.Seconds
        $lblStatus.Text = "完成：成功 $ok，失败 $fail，耗时 $elapsed 秒（$threads 线程）"
        $msg = "处理完成！`n成功：$ok    失败：$fail    耗时：$elapsed 秒（$threads 线程并行）"
        if ($rbSub.Checked) { $msg += "`n输出位置：$outDir" }
        [void][System.Windows.Forms.MessageBox]::Show($msg, '完成')
        if ($rbSub.Checked -and $ok -gt 0) { Start-Process explorer.exe $outDir }
    } finally {
        if ($pool) { $pool.Close(); $pool.Dispose() }
        $btnStart.Enabled = $true
        $grpC.Enabled = $true
        $grpR.Enabled = $true
        $grpF.Enabled = $true
        $grpO.Enabled = $true
    }
})

[void]$form.ShowDialog()
