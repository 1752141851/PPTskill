param([Parameter(Mandatory=$true)][string]$InputPath,
      [Parameter(Mandatory=$true)][string]$ReportPath,
      [string]$ExportDir='', [int]$Width=1600, [int]$Height=900)
$ErrorActionPreference='Stop'
$app=$null; $pres=$null; $owned=$false
$ownedProcessIds=@(); $quitRequested=$false
$result=@{ok=$false; open_status='NOT_RUN'; render_status='NOT_RUN'; playback_status='NOT_RUN'; reason=''}
try {
    # PowerPoint may share its automation server. Never attach/quit a user's session.
    if (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
        throw 'PowerPoint is already running. Existing user session was left untouched.'
    }
    $app=New-Object -ComObject PowerPoint.Application
    if ($app.Presentations.Count -ne 0) { throw 'PowerPoint has existing presentations; probe stopped.' }
    $owned=$true
    $ownedProcessIds=@((Get-Process POWERPNT -ErrorAction SilentlyContinue).Id)
    $app.AutomationSecurity=3  # msoAutomationSecurityForceDisable
    $result.open_status='FAIL'
    $pres=$app.Presentations.Open($InputPath,-1,0,0)
    $result.open_status='PASS'
    $result.version=[string]$app.Version
    $result.pages=[int]$pres.Slides.Count
    $result.width_pt=[double]$pres.PageSetup.SlideWidth
    $result.height_pt=[double]$pres.PageSetup.SlideHeight
    $records=@()
    if ($ExportDir) { $result.render_status='FAIL'; New-Item -ItemType Directory -Path $ExportDir -Force | Out-Null }
    for ($i=1; $i -le $pres.Slides.Count; $i++) {
        $slide=$pres.Slides.Item($i)
        $main=@(); $interactive=@(); $media=@()
        for ($j=1; $j -le $slide.TimeLine.MainSequence.Count; $j++) {
            $e=$slide.TimeLine.MainSequence.Item($j)
            $main+=@{index=$j; shape=[string]$e.Shape.Name; effect=[int]$e.EffectType;
                trigger=[int]$e.Timing.TriggerType; duration=[double]$e.Timing.Duration;
                delay=[double]$e.Timing.TriggerDelayTime}
        }
        for ($g=1; $g -le $slide.TimeLine.InteractiveSequences.Count; $g++) {
            $seq=$slide.TimeLine.InteractiveSequences.Item($g); $effects=@()
            for ($j=1; $j -le $seq.Count; $j++) {
                $e=$seq.Item($j); $triggerShape=$null
                try { $triggerShape=[string]$e.Timing.TriggerShape.Name } catch {}
                $effects+=@{index=$j; shape=[string]$e.Shape.Name; effect=[int]$e.EffectType;
                    trigger=[int]$e.Timing.TriggerType; trigger_shape=$triggerShape;
                    duration=[double]$e.Timing.Duration; delay=[double]$e.Timing.TriggerDelayTime}
            }
            $interactive+=@{group=$g; effects=$effects}
        }
        foreach ($shape in $slide.Shapes) {
            try {
                $kind=[int]$shape.MediaType
                if ($kind -eq 1 -or $kind -eq 2) { $media+=@{name=[string]$shape.Name; media_type=$kind} }
            } catch {}
        }
        $records+=@{page=$i; transition=[int]$slide.SlideShowTransition.EntryEffect;
            duration=[double]$slide.SlideShowTransition.Duration; main_sequence=$main;
            interactive_sequences=$interactive; media=$media}
        if ($ExportDir) { $slide.Export((Join-Path $ExportDir ('slide{0:D3}.png' -f $i)),'PNG',$Width,$Height) }
    }
    $result.slides=$records
    if ($ExportDir) { $result.render_status='PASS' }
    $result.ok=$true
} catch {
    $result.reason=$_.Exception.Message
    if ($result.open_status -eq 'NOT_RUN') { $result.open_status='BLOCKED' }
    if ($ExportDir -and $result.render_status -eq 'NOT_RUN') { $result.render_status='BLOCKED' }
} finally {
    if ($null -ne $pres) { try {$pres.Close()} catch {} }
    if ($null -ne $app) {
        if ($owned -and $app.Presentations.Count -eq 0) { try {$app.Quit(); $quitRequested=$true} catch {} }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
    if ($quitRequested) {
        # Let only the session we just closed finish shutting down. No process kill.
        $pres=$null; $slide=$null; $shape=$null; $e=$null; $seq=$null; $app=$null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        if ($ownedProcessIds.Count -gt 0) {
            Wait-Process -Id $ownedProcessIds -Timeout 5 -ErrorAction SilentlyContinue
        }
    }
    $result | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
}
if (-not $result.ok) { exit 2 }
