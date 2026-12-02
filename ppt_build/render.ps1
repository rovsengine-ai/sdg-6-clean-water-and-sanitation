param([string]$Deck = "E:\Documents\cn\dev_aat\DEV_AAT_SDG6_Presentation.pptx",
      [string]$OutDir = ".ender",
      [int[]]$Only = @())
New-Item -ItemType Directory -Force $OutDir | Out-Null
$ppt = New-Object -ComObject PowerPoint.Application
try {
    # ReadOnly, Untitled, WithWindow=false
    $pres = $ppt.Presentations.Open($Deck, -1, 0, 0)
    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {
        if ($Only.Count -gt 0 -and -not ($Only -contains $i)) { continue }
        $file = Join-Path $OutDir ("slide-{0:D2}.png" -f $i)
        $pres.Slides.Item($i).Export($file, "PNG", 1600, 900)
    }
    $pres.Close()
    Write-Output "rendered $count slides to $OutDir"
} finally {
    $ppt.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
