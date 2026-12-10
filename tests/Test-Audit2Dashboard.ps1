param([string]$SourceRoot=(Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference='Stop'
# Tray and dashboard, audit round 2 (1.8.1): the process probe really finds the monitor and the
# supervisor (UI-1), a probe that fails or hangs never reads as "stopped" or as old green (UI-2),
# "open on this machine" only ever opens an existing folder through explorer.exe (SEC-2), every
# json read lets the supervisor replace the file (ST-5), the headline never covers the pause
# button (UI-3) and the tray's test alert says whether it worked (UI-4).
# The tray sources are compiled into a scratch library and called by reflection: the real tray
# never starts. Every child process runs with LOCALAPPDATA inside the scratch folder.
if($PSVersionTable.PSEdition -ne 'Desktop'){'SKIP: Windows PowerShell only.';return}
function Assert($Condition,[string]$Message){if(-not $Condition){throw $Message}}
function V([string]$Text){[regex]::Unescape($Text)}
$failures=New-Object Collections.Generic.List[string]
function Check([string]$Name,[scriptblock]$Body){
    try { & $Body; Write-Host "PASS: $Name" }
    catch { $failures.Add($Name); Write-Host "FAIL: $Name :: $($_.Exception.Message)" }
}

$testRoot=Join-Path $env:TEMP ('OdsmAudit2Ui-'+[guid]::NewGuid().ToString('N'))
$realLocalAppData=$env:LOCALAPPDATA
$env:LOCALAPPDATA=Join-Path $testRoot 'la'
$app=Join-Path $testRoot 'OneDriveSyncMonitor'
$libraries=Join-Path $app 'libraries'
New-Item -ItemType Directory -Force -Path $libraries,$env:LOCALAPPDATA | Out-Null
$utf8=New-Object Text.UTF8Encoding($false)
$children=New-Object Collections.Generic.List[Diagnostics.Process]
$ps=Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'

try {
    # ---- Build: same compiler, references and sources as Build-TrayApp.ps1, as a library ----
    $csc=Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    $dll=Join-Path $testRoot 'Tray.dll'
    $refs=@('System.dll','System.Core.dll','System.Drawing.dll','System.Management.dll','System.Windows.Forms.dll') | ForEach-Object { '/reference:'+$_ }
    $buildOutput=& $csc /nologo /target:library /optimize+ "/out:$dll" @refs (Join-Path $SourceRoot 'AppLogo.cs') (Join-Path $SourceRoot 'OneDriveSyncMonitorTray.cs') (Join-Path $SourceRoot 'DashboardForm.Operations.cs')
    Assert ($LASTEXITCODE -eq 0) "Tray sources do not compile: $($buildOutput -join ' ')"
    Add-Type -AssemblyName System.Windows.Forms,System.Drawing,System.Management
    $assembly=[Reflection.Assembly]::LoadFile($dll)
    $trayType=$assembly.GetType('TrayApplicationContext',$true)
    $formType=$assembly.GetType('DashboardForm',$true)
    $ni=[Reflection.BindingFlags]'NonPublic,Instance'
    $ns=[Reflection.BindingFlags]'NonPublic,Static'
    Add-Type -TypeDefinition @"
using System; using System.Threading;
public static class Audit2UiHooks {
    public static readonly ManualResetEventSlim Gate = new ManualResetEventSlim(true);
    public static Func<bool> Constant(bool value) { return () => value; }
    public static Func<bool> Gated() { return () => { Gate.Wait(); return true; }; }
    public static Func<bool> Failing() { return () => { throw new InvalidOperationException("WMI probe failed"); }; }
    // Called on a pool thread, where a PowerShell script block cannot run.
    public static readonly System.Collections.Generic.List<string> Told = new System.Collections.Generic.List<string>();
    public static Action<string> Tell() { return text => { lock (Told) Told.Add(text); }; }
}
"@
    $trayText=[IO.File]::ReadAllText((Join-Path $SourceRoot 'OneDriveSyncMonitorTray.cs'),$utf8)
    $operationsText=[IO.File]::ReadAllText((Join-Path $SourceRoot 'DashboardForm.Operations.cs'),$utf8)

    # A healthy install: one library in sync, monitor OK, forced sync off (nothing else is amber).
    $now=[DateTime]::UtcNow.ToString('o')
    $status=[ordered]@{CheckedUtc=$now;Libraries=@([ordered]@{Id='0123456789abcdef01234567';Name='Design';Status='Monitoring';SourceRoot='C:\x';ReviewRequired=0;Pending=0;FilesTracked=400000;CheckedUtc=$now})}
    [IO.File]::WriteAllText((Join-Path $libraries 'status.json'),(ConvertTo-Json -Depth 5 $status),$utf8)
    [IO.File]::WriteAllText((Join-Path $app 'state.json'),'{"Status":"OK","Issues":[]}',$utf8)
    [IO.File]::WriteAllText((Join-Path $app 'config.json'),'{"ForcedSyncEnabled":false,"NotifyItEmailEnabled":true}',$utf8)
    $monitorScript=Join-Path $app 'OneDriveSyncMonitor.ps1'
    $supervisorScript=Join-Path $app 'MultiLibrarySync.ps1'
    [IO.File]::WriteAllText($supervisorScript,"Start-Sleep -Seconds 90`r`n",$utf8)
    function New-Tray {
        # The tray's own fields as its constructor sets them; no icon, no monitor start.
        $tray=[Runtime.Serialization.FormatterServices]::GetUninitializedObject($trayType)
        $trayType.GetField('installPath',$ni).SetValue($tray,$app)
        $trayType.GetField('monitorScript',$ni).SetValue($tray,$monitorScript)
        $trayType.GetField('statePath',$ni).SetValue($tray,(Join-Path $app 'state.json'))
        $trayType.GetField('probeLock',$ni).SetValue($tray,(New-Object Object))
        $trayType.GetField('probeUtc',$ni).SetValue($tray,[DateTime]::MinValue)
        $tray
    }
    function Pump([int]$Milliseconds){$watch=[Diagnostics.Stopwatch]::StartNew(); while($watch.ElapsedMilliseconds -lt $Milliseconds){[Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 20}}
    function New-Form($Monitor,$Supervisor){
        $form=$formType.GetConstructors()[0].Invoke([object[]]@([string]$app,$Monitor,$Supervisor,[Audit2UiHooks]::Constant($true),[Action]{}))
        Pump 300
        $form
    }
    function Field($Form,[string]$Name){$formType.GetField($Name,$ni).GetValue($Form)}
    $amber=[Drawing.Color]::FromArgb(255,208,140)

    # ---- UI-1: the probe finds a real powershell.exe -File <script> child of this user ----
    Check 'UI-1 probe finds the running monitor and supervisor' {
        [IO.File]::WriteAllText($monitorScript,"Start-Sleep -Seconds 90`r`n",$utf8)
        foreach($script in $monitorScript,$supervisorScript){
            $children.Add((Start-Process $ps -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',"`"$script`"" -WindowStyle Hidden -PassThru))
        }
        $owned=$trayType.GetMethod('OwnedScriptIds',$ns)
        $ids=$null
        for($i=0;$i -lt 40;$i++){
            $ids=$owned.Invoke($null,[object[]]@(,[string[]]@($monitorScript,$supervisorScript)))
            if($ids[$monitorScript].Count -gt 0 -and $ids[$supervisorScript].Count -gt 0){break}
            Start-Sleep -Milliseconds 250
        }
        Assert ($ids[$monitorScript] -contains $children[0].Id) "Monitor pid $($children[0].Id) not found: $($ids[$monitorScript] -join ',')"
        Assert ($ids[$supervisorScript] -contains $children[1].Id) "Supervisor pid $($children[1].Id) not found: $($ids[$supervisorScript] -join ',')"
        $tray=New-Tray
        Assert ($trayType.GetMethod('IsMonitorRunning',$ni).Invoke($tray,@())) 'IsMonitorRunning is false while the monitor runs.'
        Assert ($trayType.GetMethod('SupervisorState',$ni).Invoke($tray,@()) -eq $true) 'SupervisorState is not true while the supervisor runs.'
        $text=$trayType.GetMethod('ReadTrayStatus',$ni).Invoke($tray,@())
        Assert ($text -like 'OK (*') "Tray status with everything running: $text"
        foreach($child in $children){ try { $child.Kill(); $child.WaitForExit(5000) | Out-Null } catch {} }
        $tray=New-Tray
        Assert (-not $trayType.GetMethod('IsMonitorRunning',$ni).Invoke($tray,@())) 'IsMonitorRunning is true after the monitor exited.'
    }
    Check 'UI-1 every WMI query whose objects get InvokeMethod selects the key (Handle)' {
        foreach($pair in @(@('OneDriveSyncMonitorTray.cs',$trayText),@('DashboardForm.Operations.cs',$operationsText))){
            if($pair[1] -notmatch 'InvokeMethod\('){continue}
            foreach($m in [regex]::Matches($pair[1],'(?i)"SELECT\s+(.+?)\s+FROM\s+Win32_')){
                $columns=$m.Groups[1].Value
                Assert ($columns -match '(?i)\bHandle\b|\*') "$($pair[0]): $($m.Value) has no Handle, InvokeMethod on its objects throws."
            }
        }
    }

    # ---- UI-2: bounded WMI query; a failed probe is unknown; old data turns the headline amber ----
    Check 'UI-2 the process query has a 15 s timeout' {
        $body=[regex]::Match($trayText,'(?s)OwnedScriptIds\(params.*?return ids;').Value
        Assert ($body -match 'EnumerationOptions' -and $body -match 'Timeout\s*=\s*TimeSpan\.FromSeconds\(15\)') 'ManagementObjectSearcher has no 15-second EnumerationOptions.Timeout.'
    }
    Check 'UI-2 tray: a failed probe reads Unknown, not Stopped' {
        $tray=New-Tray
        # A null script path makes the probe itself throw, as a broken WMI does.
        $trayType.GetField('monitorScript',$ni).SetValue($tray,$null)
        $text=$trayType.GetMethod('ReadTrayStatus',$ni).Invoke($tray,@())
        Assert ($text -notmatch 'Stopped' -and $text -like 'Unknown*') "Tray status after a failed probe: $text"
    }
    Check 'UI-2 dashboard: a failed probe reads unknown, not stopped' {
        $form=New-Form ([Audit2UiHooks]::Failing()) ([Audit2UiHooks]::Failing())
        try {
            $formType.GetMethod('RefreshNow',$ni).Invoke($form,@())
            $headline=Field $form 'headline'; $activity=Field $form 'activity'; $pause=Field $form 'pauseButton'
            Assert ($headline.ForeColor.ToArgb() -eq $amber.ToArgb()) "Headline is not amber: $($headline.Text)"
            Assert ($headline.Text -like ('*'+(V 'ch\u01b0a r\u00f5')+'*') -and $headline.Text -notmatch (V 'd\u1eebng')) "Headline after a failed probe: $($headline.Text)"
            Assert ($activity.Text -like ('Monitor: '+(V 'ch\u01b0a r\u00f5')+'*') -and $activity.Text -notmatch (V '\u0111\u00e3 d\u1eebng')) "Activity after a failed probe: $($activity.Text)"
            Assert ($pause.Enabled -and $pause.Text -eq (V 'T\u1ea1m d\u1eebng \u0111\u1ed3ng b\u1ed9')) "A failed probe must still let the operator pause: enabled=$($pause.Enabled) text=$($pause.Text)"
        } finally { $form.Dispose() }
        $form=New-Form ([Audit2UiHooks]::Constant($true)) ([Audit2UiHooks]::Constant($true))
        try {
            $formType.GetMethod('RefreshNow',$ni).Invoke($form,@())
            Assert ((Field $form 'pauseButton').Enabled) 'The pause button is disabled although the probe answers.'
        } finally { $form.Dispose() }
    }
    Check 'UI-2 dashboard: no refresh for longer than the limit turns a green headline amber "data is old"' {
        $limitField=$formType.GetField('StaleAfter',$ns)
        Assert ($limitField -and $limitField.GetValue($null) -eq [TimeSpan]::FromSeconds(60)) 'No 60-second staleness limit (DashboardForm.StaleAfter).'
        $limitField.SetValue($null,[TimeSpan]::FromSeconds(2))
        [Audit2UiHooks]::Gate.Set()
        $form=New-Form ([Audit2UiHooks]::Gated()) ([Audit2UiHooks]::Constant($true))
        try {
            $headline=Field $form 'headline'
            $formType.GetMethod('RefreshNow',$ni).Invoke($form,@())
            $green=$headline.Text
            Assert ($green -eq (V 'M\u1ecdi th\u1ee9 \u0111\u00e3 \u0111\u1ed3ng b\u1ed9')) "Fixture is not green: $green"
            # The probe hangs (WMI stuck): refreshes pile up behind it and nothing is applied.
            [Audit2UiHooks]::Gate.Reset()
            $form.RefreshData(); Pump 7000
            Assert ($headline.Text -like ((V 'D\u1eef li\u1ec7u \u0111\u00e3 c\u0169')+'*') -and $headline.ForeColor.ToArgb() -eq $amber.ToArgb()) "Headline while the probe hangs: $($headline.Text)"
            [Audit2UiHooks]::Gate.Set(); Pump 1500
            Assert ($headline.Text -eq $green) "Headline after the probe answered again: $($headline.Text)"
        } finally { [Audit2UiHooks]::Gate.Set(); $limitField.SetValue($null,[TimeSpan]::FromSeconds(60)); $form.Dispose() }
    }

    # ---- SEC-2: open-on-this-machine never shell-executes a path ----------------------------------
    Check 'SEC-2 a file where the folder should be is never run' {
        $lib=Join-Path $testRoot 'lib'
        New-Item -ItemType Directory -Force -Path $lib | Out-Null
        $marker=Join-Path $lib 'SHELLEXEC-MARKER.txt'
        [IO.File]::WriteAllText((Join-Path $lib 'Ban ve.cmd'),"@echo ran > `"%~dp0SHELLEXEC-MARKER.txt`"`r`n")
        $form=[Runtime.Serialization.FormatterServices]::GetUninitializedObject($formType)
        $roots=New-Object 'Collections.Generic.Dictionary[string,string]'; $roots['lib1']=$lib
        $formType.GetField('roots',$ni).SetValue($form,$roots)
        $formType.GetField('ui',$ni).SetValue($form,[Threading.Tasks.TaskScheduler]::Default)
        $told=[Audit2UiHooks]::Told
        $formType.GetField('tellHook',$ni).SetValue($form,[Audit2UiHooks]::Tell())
        $formType.GetMethod('OpenLibraryFile',$ni).Invoke($form,[object[]]@('lib1','Ban ve.cmd\A-101.dwg'))
        for($i=0;$i -lt 30 -and $told.Count -eq 0 -and -not (Test-Path -LiteralPath $marker);$i++){Start-Sleep -Milliseconds 200}
        Start-Sleep -Milliseconds 1500
        Assert (-not (Test-Path -LiteralPath $marker)) 'The dashboard shell-executed "Ban ve.cmd".'
        Assert ($told.Count -eq 1) "The refusal was not shown: $($told.Count) message(s)."
        $opener=$formType.GetMethod('FolderOpener',$ns)
        Assert ($null -eq $opener.Invoke($null,[object[]]@([string](Join-Path $lib 'Ban ve.cmd')))) 'A file is opened as a folder.'
        Assert ($null -eq $opener.Invoke($null,[object[]]@([string](Join-Path $lib 'missing')))) 'A missing folder is opened.'
        $start=$opener.Invoke($null,[object[]]@([string]$lib))
        $explorer=Join-Path $env:WINDIR 'explorer.exe'
        Assert ($start -and $start.FileName -eq $explorer -and $start.Arguments -eq ('"'+$lib+'"') -and -not $start.UseShellExecute) "An existing folder is not opened through explorer.exe: $($start.FileName) $($start.Arguments)"
        $reveal=$formType.GetMethod('FileRevealer',$ns).Invoke($null,[object[]]@([string](Join-Path $lib 'Ban ve.cmd')))
        Assert ($reveal.FileName -eq $explorer -and $reveal.Arguments -eq ('/select,"'+(Join-Path $lib 'Ban ve.cmd')+'"') -and -not $reveal.UseShellExecute) "A file is not revealed through explorer.exe: $($reveal.FileName) $($reveal.Arguments)"
    }
    Check 'SEC-2 no dashboard path is shell-executed' {
        $form=[regex]::Match($trayText,'(?s)internal sealed partial class DashboardForm.*').Value + $operationsText
        Assert ($form -notmatch 'UseShellExecute\s*=\s*true') 'DashboardForm still shell-executes a path.'
        foreach($m in [regex]::Matches($trayText+$operationsText,'(?m)^.*\b(OpenFolder|OpenPath)\(.*$')){
            Assert ($m.Value -notmatch '\bstatic\b') "Opening is not refused through the form: $($m.Value.Trim())"
        }
    }

    # ---- ST-5: readers never block the supervisor's File.Replace ----------------------------------
    Check 'ST-5 an open reader does not block File.Replace' {
        $target=Join-Path $testRoot 'replace-target.json'
        $temp=Join-Path $testRoot 'replace-target.json.tmp'
        [IO.File]::WriteAllText($target,'{"Name":"'+(V '\u0110\u1ed3ng b\u1ed9')+'"}',(New-Object Text.UTF8Encoding($true)))
        [IO.File]::WriteAllText($temp,'{"Name":"new"}',$utf8)
        $stream=$formType.GetMethod('OpenShared',$ns).Invoke($null,[object[]]@([string]$target))
        try { [IO.File]::Replace($temp,$target,[NullString]::Value) } catch { throw "File.Replace failed while a dashboard reader was open: $($_.Exception.InnerException.Message)" }
        finally { $stream.Dispose() }
        $text=$formType.GetMethod('ReadSharedText',$ns).Invoke($null,[object[]]@([string]$target))
        Assert ($text -eq '{"Name":"new"}') "Read after replace: $text"
        [IO.File]::WriteAllText($target,'{"Name":"'+(V '\u0110\u1ed3ng b\u1ed9')+'"}',(New-Object Text.UTF8Encoding($true)))
        Assert ($formType.GetMethod('ReadSharedText',$ns).Invoke($null,[object[]]@([string]$target)) -eq ('{"Name":"'+(V '\u0110\u1ed3ng b\u1ed9')+'"}')) 'UTF-8 with BOM read wrongly.'
        [IO.File]::WriteAllText($target,'{"Name":"'+(V '\u0110\u1ed3ng b\u1ed9')+'"}',$utf8)
        Assert ($formType.GetMethod('ReadSharedText',$ns).Invoke($null,[object[]]@([string]$target)) -eq ('{"Name":"'+(V '\u0110\u1ed3ng b\u1ed9')+'"}')) 'UTF-8 without BOM read wrongly.'
    }
    Check 'ST-5 no tray or dashboard read bypasses the shared reader' {
        foreach($m in [regex]::Matches($trayText+$operationsText,'(?m)^.*\bFile\.(ReadAllText|ReadAllLines|ReadAllBytes|ReadLines|OpenRead|OpenText)\(.*$')){
            throw "Unshared read: $($m.Value.Trim())"
        }
    }

    # ---- UI-3: the headline never covers the pause button ---------------------------------------
    Check 'UI-3 a long headline ends in an ellipsis left of the pause button' {
        $long='The sync supervisor was restarted 6 times in the last hour. Last error: Exception calling Replace with 4 argument(s): The process cannot access the file'
        [IO.File]::WriteAllText((Join-Path $app 'state.json'),(ConvertTo-Json -Depth 4 @{Status='Critical';Issues=@(@{Severity='Critical';Code='Sync.NoProgress';Message=$long})}),$utf8)
        $form=New-Form ([Audit2UiHooks]::Constant($true)) ([Audit2UiHooks]::Constant($true))
        try {
            $formType.GetMethod('RefreshNow',$ni).Invoke($form,@())
            $headline=Field $form 'headline'; $pause=Field $form 'pauseButton'
            Assert ($headline.Text.Length -gt 120) "Fixture headline too short: $($headline.Text)"
            Assert ($headline.AutoEllipsis -and -not $headline.AutoSize) 'The headline does not end in an ellipsis.'
            foreach($size in @((New-Object Drawing.Size(1180,760)),(New-Object Drawing.Size(900,600)))){
                $form.Size=$size; $form.PerformLayout(); Pump 200
                Assert ($headline.Right -le $pause.Left - 8) "At $($size.Width)x$($size.Height) the headline (x $($headline.Left)..$($headline.Right)) reaches the pause button (x $($pause.Left))."
                Assert ($headline.Width -ge 300 -and $headline.Bottom -le $headline.Parent.ClientSize.Height) "At $($size.Width)x$($size.Height) the headline is $($headline.Width)x$($headline.Height) at y $($headline.Top)."
            }
        } finally { $form.Dispose(); [IO.File]::WriteAllText((Join-Path $app 'state.json'),'{"Status":"OK","Issues":[]}',$utf8) }
    }

    # ---- UI-4: the tray's test alert reports the helper's exit code -------------------------------
    Check 'UI-4 test alert says whether the monitor exited 0' {
        $codeFile=Join-Path $testRoot 'alert-exit.txt'
        $argsFile=Join-Path $testRoot 'alert-args.txt'
        # Stub monitor: no network; exits with the code the test asks for.
        [IO.File]::WriteAllText($monitorScript,("param([switch]`$TestAlert,[string]`$ConfigPath)`r`n"+
            "Set-Content -LiteralPath '$argsFile' -Value (`"TestAlert=`$TestAlert Config=`$ConfigPath`")`r`n"+
            "exit [int](Get-Content -LiteralPath '$codeFile')`r`n"),$utf8)
        $run=$trayType.GetMethod('TestAlertResult',$ns)
        Set-Content -LiteralPath $codeFile -Value 0
        $ok=$run.Invoke($null,[object[]]@([string]$app,60000))
        Assert ($ok -like ((V '\u0110\u00e3 g\u1eedi c\u1ea3nh b\u00e1o th\u1eed')+'*')) "Exit 0 reported as: $ok"
        Assert ((Get-Content -LiteralPath $argsFile) -eq ('TestAlert=True Config='+(Join-Path $app 'config.json'))) "Stub got: $(Get-Content -LiteralPath $argsFile)"
        Set-Content -LiteralPath $codeFile -Value 3
        $bad=$run.Invoke($null,[object[]]@([string]$app,60000))
        Assert ($bad -like ('*'+(V 'kh\u00f4ng th\u00e0nh c\u00f4ng')+'*') -and $bad -match '\b3\b') "Exit 3 reported as: $bad"
        Assert ($trayText -match '(?s)"G\S+i test alert".{0,800}TestAlertResult') 'The tray menu does not report the test alert result.'
    }
} catch {
    $failures.Add('setup'); Write-Host "FAIL: setup :: $($_.Exception.Message)"
} finally {
    foreach($child in $children){ try { if(-not $child.HasExited){$child.Kill()} } catch {} }
    $env:LOCALAPPDATA=$realLocalAppData
    Start-Sleep -Milliseconds 300
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}
if($failures.Count -gt 0){ Write-Host "FAIL: $($failures.Count) check(s) failed: $($failures -join ', ')"; exit 1 }
Write-Host 'PASS: audit round 2 tray and dashboard (probe, unknown and old data, folder opening, shared reads, headline width, test alert).'
exit 0
