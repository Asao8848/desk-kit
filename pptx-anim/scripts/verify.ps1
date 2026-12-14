param([Parameter(Mandatory=$true)][string]$Deck,
      [string]$Slides = "",
      [string]$OutDir = "")

# verify.ps1 —— 让 PowerPoint 自己读一遍成品：效果数 / 顺序 / 触发方式 / 时长，并可选导出 PNG。
# 用法: powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File verify.ps1 -Deck out.pptx [-Slides "2,6"] [-OutDir D:\tmp\png]
# 说明: 这是 PowerPoint 端的结构验收，不是视觉验收；观感仍要人眼看放映。

$ErrorActionPreference = "Stop"
Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800

if ($Slides -eq "") {
  $Slides = ((1..999) -join ",")   # 空则尽量全读，超出页数会报错，下面按实际页数截断
}

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = -1
$pres = $ppt.Presentations.Open($Deck, $false, $false, -1)
$total = $pres.Slides.Count
Write-Output ("deck: " + $Deck + "  页数: " + $total)

if ($OutDir -ne "") {
  $OutDir = [System.IO.Path]::GetFullPath($OutDir).TrimEnd('\')
  if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
}

foreach ($i in ($Slides -split ",")) {
  $idx = [int]$i.Trim()
  if ($idx -lt 1 -or $idx -gt $total) { continue }
  $s = $pres.Slides.Item($idx)
  $seq = $s.TimeLine.MainSequence
  Write-Output ("slide " + $idx + " effects=" + $seq.Count)
  for ($k = 1; $k -le $seq.Count; $k++) {
    $e = $seq.Item($k)
    $t = $e.Timing
    Write-Output ("   #" + $k + " shape=" + $e.Shape.Id + " name=" + $e.Shape.Name +
                  " effect=" + $e.EffectType + " trigger=" + $t.TriggerType + " dur=" + $t.Duration)
  }
  if ($OutDir -ne "") {
    $png = Join-Path $OutDir ("verify_slide" + $idx + ".png")
    $s.Export($png, "PNG", 1600, 900)
    Write-Output ("   png -> " + $png)
  }
}
$pres.Close()
$ppt.Quit()
Write-Output "verify done"
