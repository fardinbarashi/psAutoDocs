# Autodoc v1.0
function Invoke-AutodocGraphBatch {
    <#
        Sends many GET requests to Microsoft Graph as JSON batches: 20 requests
        per POST /$batch (the Graph limit) instead of one call each, the same
        data with far fewer round trips.
        - -Requests: objects with Id (unique) and Url (relative, e.g. /users/{id}/authentication/methods)
        - Returns a hashtable Id -> result with Status, Value (all items, also
          from later pages), Body and Error (text, $null when it worked).
        - Throttling: requests in a batch are throttled one by one (status 429
          inside a batch that itself returns 200). Such a request (and 503/504)
          goes into a queue and is sent again in a later batch once its own
          Retry-After has passed; the other requests keep going meanwhile, so
          one throttled request does not stop the whole collection. Only when
          nothing else is left, or most of a batch was throttled, does it wait.
          A batch call that fails as a whole is queued again with a growing pause.
        - With -ProgressLabel a line "Progress: <label> <n> of <total> <unit>"
          is written every -ProgressEvery requests (the window counts down with it).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Requests,
        [string]$ApiVersion = 'v1.0',
        [string]$ProgressLabel,
        [string]$ProgressUnit = 'requests',
        [int]$ProgressEvery = 200,
        [int]$MaxAttempts = 10
    )

    $results = @{}
    $total = $Requests.Count
    $nextReport = $ProgressEvery
    $getKey = {
        param($map, [string]$name)
        if ($null -eq $map) { return $null }
        if ($map -is [System.Collections.IDictionary]) { foreach ($k in @($map.Keys)) { if ("$k" -eq $name) { return $map[$k] } }; return $null }
        $map.$name
    }
    $setResult = {
        param($id, $status, $value, $rb, $err)
        $results[$id] = [pscustomobject]@{ Status = $status; Value = @($value | Where-Object { $null -ne $_ }); Body = $rb; Error = $err }
    }

    $nextNew = 0                                                          # next request not sent yet
    $retryQueue = [System.Collections.Generic.List[object]]::new()       # Req, NotBefore, Attempts
    $pauseUntil = [datetime]::MinValue                                     # most of a batch was throttled: everyone waits
    $throttled = 0

    while ($nextNew -lt $total -or $retryQueue.Count) {
        $now = Get-Date
        # waiting for Graph: only when most of the last batch was throttled, or nothing else is left to send
        $due = @($retryQueue | Where-Object { $_.NotBefore -le $now })
        if ($now -lt $pauseUntil -or (-not $due.Count -and $nextNew -ge $total)) {
            $until = if ($now -lt $pauseUntil) { $pauseUntil } else { ($retryQueue | Sort-Object NotBefore | Select-Object -First 1).NotBefore }
            $wait = [int][math]::Ceiling(($until - $now).TotalSeconds)
            if ($wait -gt 0) {
                Write-Host "  Waiting $wait s for Microsoft Graph ($($retryQueue.Count) request(s) to send again)..." -ForegroundColor DarkYellow
                Start-Sleep -Seconds $wait
            }
            $pauseUntil = [datetime]::MinValue
            continue
        }

        # the batch: requests whose wait is over first, then new ones, 20 at most
        $batch = [System.Collections.Generic.List[object]]::new()
        foreach ($q in $due) { if ($batch.Count -ge 20) { break }; $batch.Add($q); [void]$retryQueue.Remove($q) }
        while ($batch.Count -lt 20 -and $nextNew -lt $total) { $batch.Add([pscustomobject]@{ Req = $Requests[$nextNew]; NotBefore = $now; Attempts = 0 }); $nextNew++ }
        foreach ($b in $batch) { $b.Attempts++ }

        $body = @{ requests = @($batch | ForEach-Object { @{ id = "$($_.Req.Id)"; method = 'GET'; url = "$($_.Req.Url)" } }) } | ConvertTo-Json -Depth 5 -Compress
        $responses = $null
        try {
            $reply = Invoke-MgGraphRequest -Method POST -Uri "$ApiVersion/`$batch" -Body $body -ContentType 'application/json' -ErrorAction Stop
            $responses = @(& $getKey $reply 'responses')
        }
        catch {
            $detail = Get-AutodocErrorDetail $_
            $maxAttempt = 0; foreach ($b in $batch) { if ($b.Attempts -gt $maxAttempt) { $maxAttempt = $b.Attempts } }
            $wait = [int][math]::Min(60, [math]::Pow(2, $maxAttempt))
            foreach ($b in $batch) {
                if ($b.Attempts -ge $MaxAttempts) { & $setResult "$($b.Req.Id)" 0 @() $null "The batch request failed: $detail" }
                else { $b.NotBefore = (Get-Date).AddSeconds($wait); $retryQueue.Add($b) }
            }
            Write-Host "  A Graph batch request failed ($detail) - its $($batch.Count) request(s) are sent again in $wait s." -ForegroundColor DarkYellow
            continue
        }

        $answered = @{}; $batchThrottled = 0; $maxWait = 0
        foreach ($resp in $responses) {
            $id = "$(& $getKey $resp 'id')"
            $item = $batch | Where-Object { "$($_.Req.Id)" -eq $id } | Select-Object -First 1
            if (-not $item) { continue }
            $answered[$id] = $true
            $status = 0; [void][int]::TryParse("$(& $getKey $resp 'status')", [ref]$status)
            if (($status -eq 429 -or $status -eq 503 -or $status -eq 504) -and $item.Attempts -lt $MaxAttempts) {
                $ra = 0; [void][int]::TryParse("$(& $getKey (& $getKey $resp 'headers') 'Retry-After')", [ref]$ra)
                if ($ra -le 0) { $ra = [int][math]::Pow(2, $item.Attempts) }
                $item.NotBefore = (Get-Date).AddSeconds($ra); $retryQueue.Add($item)
                $batchThrottled++; $throttled++; $maxWait = [math]::Max($maxWait, $ra)
                continue
            }
            $rb = & $getKey $resp 'body'
            $err = $null; $value = @()
            if ($status -ge 200 -and $status -lt 300) {
                $value = @(& $getKey $rb 'value')
                # more than one page: the rest straight from Graph
                $next = "$(& $getKey $rb '@odata.nextLink')"
                while ($next) {
                    try {
                        $page = Invoke-MgGraphRequest -Method GET -Uri $next -ErrorAction Stop
                        $value += @(& $getKey $page 'value')
                        $next = "$(& $getKey $page '@odata.nextLink')"
                    }
                    catch { $err = "Next page failed: $(Get-AutodocErrorDetail $_)"; $next = '' }
                }
            }
            elseif ($status -eq 429 -or $status -eq 503 -or $status -eq 504) {
                $err = "$status - Microsoft Graph still asked to wait after $MaxAttempts attempts"
            }
            else {
                $e = & $getKey $rb 'error'
                $err = "$status $(& $getKey $e 'code'): $(& $getKey $e 'message')".Trim()
            }
            & $setResult $id $status $value $rb $err
        }
        # a request the batch did not answer is sent again
        foreach ($b in $batch) {
            if ($answered.ContainsKey("$($b.Req.Id)")) { continue }
            if ($b.Attempts -lt $MaxAttempts) { $b.NotBefore = (Get-Date).AddSeconds(2); $retryQueue.Add($b) }
            else { & $setResult "$($b.Req.Id)" 0 @() $null 'No answer in the batch response.' }
        }
        # most of the batch throttled: Graph wants this app to slow down as a whole
        if ($batchThrottled -ge [math]::Ceiling($batch.Count / 2)) { $pauseUntil = (Get-Date).AddSeconds($maxWait) }

        $done = $results.Count
        if ($ProgressLabel -and ($done -ge $nextReport -or $done -eq $total)) {
            Write-Host "Progress: $ProgressLabel $done of $total $ProgressUnit"
            while ($nextReport -le $done) { $nextReport += $ProgressEvery }
        }
    }
    if ($throttled) { Write-Host "  Microsoft Graph slowed down (429) $throttled request(s); each was sent again after its own wait time." -ForegroundColor DarkGray }
    $results
}

function Get-AutodocItemValue {
    <# A property of an item from a Graph JSON answer (hashtable or object), by exact name. #>
    param($Item, [Parameter(Mandatory)][string]$Name)
    if ($null -eq $Item) { return $null }
    if ($Item -is [System.Collections.IDictionary]) {
        foreach ($k in @($Item.Keys)) { if ("$k" -eq $Name) { return $Item[$k] } }
        return $null
    }
    $Item.$Name
}
