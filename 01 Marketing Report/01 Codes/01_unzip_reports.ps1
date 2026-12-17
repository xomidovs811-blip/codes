<#
  Unzip 1C marketing reports from the server - FAST PowerShell version.

  Source:      \\192.168.1.101\1c_reports\22.Запись для маркетинга
  Destination: D:\audit automation\01 Marketing Report\00 Unzip files

  Why it is fast:
    * all new zips are copied from the server in ONE robocopy run, multithreaded
    * several zips are extracted AT THE SAME TIME (one per CPU core, max 4)
    * uses the built-in .NET zip library (no 7-Zip needed)
    * zips that were already unzipped and did not change are skipped instantly

  Safe:
    * logs in to the server with SERVER_USER / SERVER_PASSWORD
    * skips zips 1C is still writing (changed less than a minute ago)
    * extracts into "<name>.partial" first and only then swaps the folder in,
      so a failed run never leaves a broken folder
    * Russian names (cp866) fixed, bad characters replaced, long paths supported
    * only one copy runs at a time; log in unzip_log.txt next to the script
    * uses the same marker as the Python version, so both can be mixed

  Options:   -Force         unzip everything again
             -DryRun        only show what would be done
             -NoPause       do not wait for Enter at the end (for Task Scheduler)
             -Source DIR    use another source folder
             -Dest DIR      use another destination folder

  IMPORTANT: keep this file saved as "UTF-8 with BOM" (Notepad: Save as ->
  Encoding "UTF-8 with BOM"), otherwise the Russian folder name gets broken.
#>
param(
    [switch]$Force,
    [switch]$DryRun,
    [switch]$NoPause,
    [string]$Source,      # optional: use another source folder
    [string]$Dest         # optional: use another destination folder
)

# ========================= SETTINGS =========================
$SOURCE_DIR = '\\192.168.1.101\1c_reports\22.Запись для маркетинга'
$DEST_DIR   = 'D:\audit automation\01 Marketing Report\00 Unzip files'

# Login for the server (leave empty to use your normal Windows login)
$SERVER_USER     = ''        # e.g. 'Auditor' or '192.168.1.101\Auditor'
$SERVER_PASSWORD = ''

$SKIP_ALREADY_UNZIPPED  = $true   # skip zips already unzipped and not changed
$MIN_FILE_AGE_SECONDS   = 60      # skip zips changed less than this ago (1C still writing)
$EXTRACT_NESTED_ZIPS    = $true   # also unpack zips found inside the zip
$DELETE_ZIP_AFTER_UNZIP = $false  # delete the original zip on the server after unzip
$PARALLEL_EXTRACTIONS   = [Math]::Max(1, [Math]::Min(4, [Environment]::ProcessorCount))
$COPY_THREADS           = 16      # robocopy threads for copying from the server
$MAX_LOG_SIZE_MB        = 5
# ============================================================
if ($Source) { $SOURCE_DIR = $Source }
if ($Dest)   { $DEST_DIR   = $Dest }

$ErrorActionPreference = 'Stop'
$MARKER_NAME = '.unzip_info.txt'
$LOCK_NAME   = '.unzip_running.lock'
$ScriptDir   = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$LOG_FILE    = Join-Path $ScriptDir 'unzip_log.txt'
$OnWindows   = [Environment]::OSVersion.Platform -eq 'Win32NT'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

# ------------- helpers shared by the main script and the parallel workers -------------
$CommonCode = @'
$OnWindows = [Environment]::OSVersion.Platform -eq 'Win32NT'

function LP([string]$p) {
    # Long path support on Windows (paths longer than 260 characters)
    if (-not $OnWindows -or $p.StartsWith('\\?\')) { return $p }
    $p = [IO.Path]::GetFullPath($p)
    if ($p.StartsWith('\\')) { return '\\?\UNC\' + $p.Substring(2) }
    return '\\?\' + $p
}

function Get-SafePart([string]$s) {
    # Make one file/folder name valid for Windows
    $s = [regex]::Replace($s, '[<>:"|?*\x00-\x1f]', '_').TrimEnd(' ', '.')
    if ($s -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)') { $s = '_' + $s }
    if (-not $s) { $s = '_' }
    return $s
}

function Remove-Dir([string]$p) {
    $lp = LP $p
    if (-not [IO.Directory]::Exists($lp)) { return }
    try { [IO.Directory]::Delete($lp, $true) }
    catch {
        # read-only files cannot be deleted on Windows - unlock them and retry
        foreach ($f in [IO.Directory]::GetFiles($lp, '*', 'AllDirectories')) {
            [IO.File]::SetAttributes($f, [IO.FileAttributes]::Normal)
        }
        [IO.Directory]::Delete($lp, $true)
    }
}
'@
. ([scriptblock]::Create($CommonCode))

# ------------------------------- the parallel worker -------------------------------
# Extracts one local zip into <target>.partial, then swaps it in as <target>.
$Worker = {
    param($CommonCode, $LocalZip, $TargetDir, $Signature, $MarkerName, $ExtractNested)
    $ErrorActionPreference = 'Stop'
    . ([scriptblock]::Create($CommonCode))
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    try { [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance) } catch {}
    $enc = [Text.Encoding]::GetEncoding(866)   # Russian names in zips made by 1C/Windows
    $unsafe = New-Object 'System.Collections.Generic.List[string]'
    $sep = [IO.Path]::DirectorySeparatorChar

    function Expand-One([string]$zip, [string]$dest, [int]$depth) {
        $count = 0
        $za = [IO.Compression.ZipFile]::Open((LP $zip), 'Read', $enc)
        try {
            foreach ($e in $za.Entries) {
                $parts = @($e.FullName -split '[\\/]' | Where-Object { $_ -ne '' -and $_ -ne '.' })
                if ($parts.Count -eq 0 -or $parts -contains '..' -or $e.FullName -match '^[A-Za-z]:') {
                    $unsafe.Add($e.FullName); continue
                }
                $out = [IO.Path]::Combine($dest, (($parts | ForEach-Object { Get-SafePart $_ }) -join $sep))
                if ($e.FullName -match '[\\/]$') {
                    [void][IO.Directory]::CreateDirectory((LP $out)); continue
                }
                [void][IO.Directory]::CreateDirectory((LP ([IO.Path]::GetDirectoryName($out))))
                $in = $e.Open()
                try {
                    $fs = [IO.File]::Create((LP $out))
                    try { $in.CopyTo($fs, 1048576) } finally { $fs.Dispose() }
                } finally { $in.Dispose() }
                try { [IO.File]::SetLastWriteTime((LP $out), $e.LastWriteTime.DateTime) } catch {}
                $count++
            }
        } finally { $za.Dispose() }

        if ($ExtractNested -and $depth -lt 3) {
            foreach ($inner in [IO.Directory]::GetFiles((LP $dest), '*.zip', 'AllDirectories')) {
                $innerDest = [IO.Path]::Combine([IO.Path]::GetDirectoryName($inner),
                             [IO.Path]::GetFileNameWithoutExtension($inner).Trim())
                if ([IO.Directory]::Exists($innerDest) -or [IO.File]::Exists($innerDest)) { $innerDest += '_zip' }
                try {
                    [void][IO.Directory]::CreateDirectory($innerDest)
                    $n = Expand-One $inner $innerDest ($depth + 1)
                    [IO.File]::Delete($inner)
                    $count += $n - 1
                } catch {
                    Remove-Dir $innerDest
                    $unsafe.Add("inner zip kept, could not unpack: $([IO.Path]::GetFileName($inner))")
                }
            }
        }
        return $count
    }

    $partial = $TargetDir + '.partial'
    $old     = $TargetDir + '.old'
    try {
        Remove-Dir $partial
        [void][IO.Directory]::CreateDirectory((LP $partial))
        try {
            $count = Expand-One $LocalZip $partial 0
            $marker = LP ([IO.Path]::Combine($partial, $MarkerName))
            [IO.File]::WriteAllText($marker, $Signature)
            try { [IO.File]::SetAttributes($marker, [IO.FileAttributes]::Hidden) } catch {}
        } catch { Remove-Dir $partial; throw }

        # Swap: old folder aside first, so an open Excel file never loses data
        Remove-Dir $old
        if ([IO.Directory]::Exists((LP $TargetDir))) {
            try { [IO.Directory]::Move((LP $TargetDir), (LP $old)) }
            catch {
                Remove-Dir $partial
                throw "cannot replace the old folder - close any open files from '$TargetDir' and run again"
            }
        }
        [IO.Directory]::Move((LP $partial), (LP $TargetDir))
        try { Remove-Dir $old } catch {}
        [pscustomobject]@{ Ok = $true; Count = $count; Error = $null; Notes = @($unsafe) }
    } catch {
        [pscustomobject]@{ Ok = $false; Count = 0; Error = $_.Exception.Message; Notes = @($unsafe) }
    } finally {
        try { [IO.File]::Delete($LocalZip) } catch {}
    }
}

# ----------------------------------- logging -----------------------------------
function Write-Log([string]$msg) {
    $line = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $msg
    Write-Host $line
    try { [IO.File]::AppendAllText($LOG_FILE, $line + [Environment]::NewLine, [Text.Encoding]::UTF8) } catch {}
}

function Format-Size([double]$n) {
    foreach ($u in 'B', 'KB', 'MB', 'GB') {
        if ($n -lt 1024 -or $u -eq 'GB') { if ($u -eq 'B') { return "$n B" } else { return ('{0:N1} {1}' -f $n, $u) } }
        $n /= 1024
    }
}

# ------------------------------ server / login ------------------------------
function Test-ServerPort([string]$server) {
    $tcp = New-Object Net.Sockets.TcpClient
    try { return $tcp.ConnectAsync($server, 445).Wait(3000) } catch { return $false } finally { $tcp.Dispose() }
}

function Invoke-NetUse([string[]]$netArgs) {
    $out = & net.exe use @netArgs 2>&1 | Out-String
    return @{ Code = $LASTEXITCODE; Text = $out.Trim() }
}

function Connect-Share([string]$share, [string]$server) {
    if (-not ($OnWindows -and $SERVER_USER)) { return $false }
    $users = if ($SERVER_USER -match '[\\@]') { @($SERVER_USER) } else { @($SERVER_USER, "$server\$SERVER_USER") }
    $r = $null
    foreach ($u in $users) {
        Write-Log "Logging in to $share as $u ..."
        for ($attempt = 0; $attempt -lt 2; $attempt++) {
            $r = Invoke-NetUse @($share, $SERVER_PASSWORD, "/user:$u", '/persistent:no')
            if ($r.Code -eq 0) { Write-Log '   Logged in.'; return $true }
            if ($r.Text -match '1219' -and $attempt -eq 0) {
                Write-Log '   Old connection to the server found - closing it and trying again...'
                [void](Invoke-NetUse @($share, '/delete', '/y'))
                [void](Invoke-NetUse @("\\$server\IPC`$", '/delete', '/y'))
                continue
            }
            break
        }
        Write-Log "   Could not log in: $($r.Text)"
    }
    if ($r -and $r.Text -match '\b(1326|86)\b') {
        Write-Log '   Wrong user name or password - check SERVER_USER / SERVER_PASSWORD.'
    } elseif ($r -and $r.Text -match '1219') {
        Write-Log '   Windows is still connected with another login. Close Explorer windows of the server (or restart the PC).'
    }
    return $false
}

function Open-Source {
    if ($SOURCE_DIR.StartsWith('\\')) {
        $parts  = $SOURCE_DIR.TrimStart('\').Split('\')
        $server = $parts[0]
        $share  = "\\$server\$($parts[1])"
        if (-not (Test-ServerPort $server)) {
            Write-Log "ERROR: server $server does not answer (port 445). Check the network / VPN."
            return $false
        }
        if ($SERVER_USER -and -not [IO.Directory]::Exists($SOURCE_DIR)) {
            if (-not (Connect-Share $share $server)) { Write-Log 'ERROR: could not log in to the server.'; return $false }
        }
    }
    for ($i = 1; $i -le 3; $i++) {
        try { [void][IO.Directory]::GetFiles($SOURCE_DIR, '*.zip'); return $true }
        catch {
            $err = $_.Exception.Message
            if ($i -lt 3 -and $err -notmatch 'denied|отказано|гостев|guest|password|парол') {
                Write-Log "   Opening server folder failed ($err). Retry in 5 s..."; Start-Sleep 5
            } else { break }
        }
    }
    Write-Log "ERROR: cannot open the server folder: $err"
    if (-not $SERVER_USER) { Write-Log '   Fill in SERVER_USER and SERVER_PASSWORD at the top of this script.' }
    else { Write-Log '   Logged in, but this user cannot open the folder - ask the server admin for read access.' }
    return $false
}

# --------------------------------- main ---------------------------------
function Invoke-Main {
    try { if ((Get-Item -LiteralPath $LOG_FILE -ErrorAction SilentlyContinue).Length -gt $MAX_LOG_SIZE_MB * 1MB) {
        Move-Item -LiteralPath $LOG_FILE (Join-Path $ScriptDir 'unzip_log.old.txt') -Force } } catch {}

    Write-Log ('=' * 60)
    Write-Log ('Start unzipping (PowerShell)' + $(if ($DryRun) { '  [DRY RUN - nothing will be changed]' } else { '' }))
    Write-Log "From: $SOURCE_DIR"
    Write-Log "To:   $DEST_DIR"
    $started = Get-Date

    if (-not (Open-Source)) { return 1 }
    [void][IO.Directory]::CreateDirectory($DEST_DIR)

    # One copy at a time
    $lock = Join-Path $DEST_DIR $LOCK_NAME
    if ((Test-Path -LiteralPath $lock) -and ((Get-Date) - (Get-Item -LiteralPath $lock -Force).LastWriteTime).TotalHours -gt 6) {
        Remove-Item -LiteralPath $lock -Force
    }
    try { $lockStream = [IO.File]::Open($lock, 'CreateNew', 'Write') }
    catch { Write-Log "Another copy of this script is already running - exiting. (If not, delete $lock)"; return 1 }

    $done = 0; $skipped = 0; $waiting = 0
    $errors = New-Object 'System.Collections.Generic.List[string]'
    $tempDir = Join-Path $DEST_DIR ".unzip_tmp_$PID"
    try {
        # leftovers from a crashed run
        Get-ChildItem -LiteralPath $DEST_DIR -Directory -Force |
            Where-Object { $_.Name -like '.unzip_tmp_*' -or $_.Name -like '*.partial' } |
            ForEach-Object { try { Remove-Dir $_.FullName } catch {} }

        $zips = @((New-Object IO.DirectoryInfo $SOURCE_DIR).GetFiles('*.zip') |
                  Where-Object { $_.Extension -eq '.zip' } | Sort-Object Name)
        if ($zips.Count -eq 0) { Write-Log 'No .zip files found.'; return 0 }
        Write-Log "Found $($zips.Count) zip file(s)"

        # 1. Decide what to do with every zip (fast - only reads size/date)
        $todo = New-Object 'System.Collections.Generic.List[object]'
        $nowUtc = (Get-Date).ToUniversalTime()
        foreach ($z in $zips) {
            $sig = '{0}|{1}' -f $z.Length, ([DateTimeOffset]$z.LastWriteTimeUtc).ToUnixTimeSeconds()
            $target = Join-Path $DEST_DIR (Get-SafePart $z.BaseName.Trim())
            $age = ($nowUtc - $z.LastWriteTimeUtc).TotalSeconds
            if ($age -lt $MIN_FILE_AGE_SECONDS) {
                Write-Log "Waiting (changed $([int]$age) s ago, 1C may still be writing): $($z.Name)"; $waiting++; continue
            }
            if ($SKIP_ALREADY_UNZIPPED -and -not $Force -and [IO.Directory]::Exists((LP $target))) {
                $mk = LP (Join-Path $target $MARKER_NAME)
                $old = if ([IO.File]::Exists($mk)) { [IO.File]::ReadAllText($mk).Trim() } else { $null }
                if ($null -eq $old -or $old -eq $sig) { $skipped++; continue }
                Write-Log "Zip changed on server, unzipping again: $($z.Name)"
            }
            $todo.Add([pscustomobject]@{ Zip = $z; Sig = $sig; Target = $target })
        }
        if ($skipped) { Write-Log "Skipped $skipped zip(s) already unzipped and unchanged" }
        if ($todo.Count -eq 0) { Write-Log 'Nothing new to unzip.'; return 0 }
        if ($DryRun) {
            foreach ($t in $todo) { Write-Log "[dry run] would unzip: $($t.Zip.Name)  ->  $($t.Target)" }
            return 0
        }

        # 2. Copy all new zips from the server in one multithreaded robocopy run
        [void][IO.Directory]::CreateDirectory($tempDir)
        $totalZip = ($todo | ForEach-Object { $_.Zip.Length } | Measure-Object -Sum).Sum
        Write-Log "Copying $($todo.Count) zip(s) from the server ($(Format-Size $totalZip))..."
        $names = @($todo | ForEach-Object { $_.Zip.Name })
        for ($i = 0; $i -lt $names.Count; $i += 40) {
            $chunk = $names[$i..([Math]::Min($i + 39, $names.Count - 1))]
            if ($OnWindows) {
                & robocopy.exe $SOURCE_DIR $tempDir @chunk "/MT:$COPY_THREADS" /R:3 /W:5 /COPY:DAT /NP /NFL /NDL /NJH /NJS | Out-Null
            } else {
                foreach ($n in $chunk) { Copy-Item -LiteralPath (Join-Path $SOURCE_DIR $n) -Destination $tempDir }
            }
        }

        # 3. Check copies + disk space, then start the parallel extraction
        $free = $null
        try { $free = (New-Object IO.DriveInfo ([IO.Path]::GetPathRoot([IO.Path]::GetFullPath($DEST_DIR)))).AvailableFreeSpace } catch {}
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $pool = [RunspaceFactory]::CreateRunspacePool(1, $PARALLEL_EXTRACTIONS)
        $pool.Open()
        $jobs = New-Object 'System.Collections.Generic.List[object]'
        $reserved = 0
        foreach ($t in $todo) {
            $local = Join-Path $tempDir $t.Zip.Name
            if (-not (Test-Path -LiteralPath $local) -or (Get-Item -LiteralPath $local).Length -ne $t.Zip.Length) {
                Write-Log "ERROR with $($t.Zip.Name): copy from server failed or file changed during copy"
                $errors.Add($t.Zip.Name); continue
            }
            try {
                $za = [IO.Compression.ZipFile]::OpenRead($local)
                try { $need = ($za.Entries | Measure-Object -Property Length -Sum).Sum } finally { $za.Dispose() }
            } catch {
                Write-Log "ERROR: damaged zip file: $($t.Zip.Name) ($($_.Exception.Message))"
                $errors.Add($t.Zip.Name); Remove-Item -LiteralPath $local -Force; continue
            }
            if ($null -ne $free -and ($reserved + $need * 1.1) -gt $free) {
                Write-Log "ERROR with $($t.Zip.Name): not enough disk space (need $(Format-Size $need))"
                $errors.Add($t.Zip.Name); Remove-Item -LiteralPath $local -Force; continue
            }
            $reserved += $need * 1.1
            $ps = [PowerShell]::Create()
            $ps.RunspacePool = $pool
            [void]$ps.AddScript($Worker)
            foreach ($a in @($CommonCode, $local, $t.Target, $t.Sig, $MARKER_NAME, $EXTRACT_NESTED_ZIPS)) { [void]$ps.AddArgument($a) }
            $jobs.Add([pscustomobject]@{ PS = $ps; Handle = $ps.BeginInvoke(); Item = $t; Need = $need })
        }
        if ($jobs.Count) { Write-Log "Extracting $($jobs.Count) zip(s), $PARALLEL_EXTRACTIONS at a time..." }

        # 4. Collect results as they finish
        $pending = New-Object 'System.Collections.Generic.List[object]'
        foreach ($j in $jobs) { $pending.Add($j) }
        while ($pending.Count) {
            foreach ($j in @($pending)) {
                if (-not $j.Handle.IsCompleted) { continue }
                [void]$pending.Remove($j)
                $name = $j.Item.Zip.Name
                try { $r = @($j.PS.EndInvoke($j.Handle))[-1] } catch { $r = [pscustomobject]@{ Ok = $false; Error = $_.Exception.Message; Notes = @() } }
                $j.PS.Dispose()
                foreach ($n in $r.Notes) { Write-Log "   $name - skipped: $n" }
                if ($r.Ok) {
                    $done++
                    Write-Log "OK: $name  ->  $($j.Item.Target)  ($($r.Count) files, $(Format-Size $j.Need))"
                    if ($DELETE_ZIP_AFTER_UNZIP) {
                        try { Remove-Item -LiteralPath $j.Item.Zip.FullName -Force; Write-Log "   Deleted original on server: $name" }
                        catch { Write-Log "   Could not delete original on server: $($_.Exception.Message)" }
                    }
                } else {
                    Write-Log "ERROR with ${name}: $($r.Error)"; $errors.Add($name)
                }
            }
            if ($pending.Count) { Start-Sleep -Milliseconds 100 }
        }
        $pool.Close(); $pool.Dispose()
    } finally {
        try { Remove-Dir $tempDir } catch {}
        $lockStream.Dispose()
        Remove-Item -LiteralPath $lock -Force -ErrorAction SilentlyContinue
        Write-Log ('Finished in {0:N0} s. Unzipped: {1}, skipped: {2}, waiting: {3}, errors: {4}' -f `
            ((Get-Date) - $started).TotalSeconds, $done, $skipped, $waiting, $errors.Count)
        if ($errors.Count) {
            Write-Log 'Files with errors (will be tried again next run):'
            foreach ($e in $errors) { Write-Log "   - $e" }
        }
    }
    if ($errors.Count) { return 1 } else { return 0 }
}

$exitCode = 1
try { $exitCode = [int](@(Invoke-Main)[-1]) }
catch { Write-Log "*** UNEXPECTED ERROR *** $($_.Exception.Message)"; Write-Log $_.ScriptStackTrace }
if (-not $NoPause -and [Environment]::UserInteractive -and $Host.Name -eq 'ConsoleHost') {
    Read-Host 'Press Enter to close' | Out-Null
}
exit $exitCode
