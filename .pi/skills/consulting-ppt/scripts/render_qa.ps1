param([string]$Pptx, [string]$Output)
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
    $pres = $app.Presentations.Open($Pptx, -1, 0, 0)
    $width = [double]$pres.PageSetup.SlideWidth
    $height = [double]$pres.PageSetup.SlideHeight
    $items = @()
    foreach ($slide in $pres.Slides) {
        $slide.Export((Join-Path $Output ('slide-{0}.png' -f $slide.SlideIndex)), 'PNG', 1600, [int](1600*$height/$width))
        foreach ($shape in $slide.Shapes) {
            if ($shape.Visible -eq 0 -or $shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
            try {
                if ($shape.Rotation -ne 0 -or $shape.TextFrame2.Orientation -ne 1) {
                    $items += @{slide=$slide.SlideIndex; id=$shape.Id; kind='unsupported_text_orientation'}
                    continue
                }
                $r = $shape.TextFrame.TextRange
                if ($r.BoundLeft -lt -2 -or $r.BoundTop -lt -2 -or ($r.BoundLeft+$r.BoundWidth) -gt ($width+2) -or ($r.BoundTop+$r.BoundHeight) -gt ($height+2)) {
                    $items += @{slide=$slide.SlideIndex; id=$shape.Id; kind='text_outside_slide'}
                } elseif ($r.BoundWidth -gt ($shape.Width+2) -or $r.BoundHeight -gt ($shape.Height+2)) {
                    $items += @{slide=$slide.SlideIndex; id=$shape.Id; kind='possible_text_overflow'}
                }
            } catch {
                $items += @{slide=$slide.SlideIndex; id=$shape.Id; kind='text_bounds_unavailable'}
            }
        }
    }
    @{slides=$pres.Slides.Count; findings=$items} | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $Output 'render.json')
} finally {
    if ($null -ne $pres) { $pres.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
    # PowerPoint may reuse an existing user instance. Do not Quit or kill it.
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
