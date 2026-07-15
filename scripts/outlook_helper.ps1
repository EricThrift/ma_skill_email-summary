param (
    [Parameter(Mandatory=$true)]
    [ValidateSet("Export", "Update")]
    [string]$Action,

    [Parameter(Mandatory=$false)]
    [string]$ActionsJsonPath,

    [Parameter(Mandatory=$false)]
    [string]$ReportContentPath,

    [Parameter(Mandatory=$false)]
    [string]$ReportPath
)

$ErrorActionPreference = "Stop"

# Helper function to get Outlook connection
function Get-OutlookConnection {
    $outlook = $null
    try {
        $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
    } catch {
        Write-Host "Outlook is not active. Starting Outlook..."
        $outlookPath = "C:\Program Files\Microsoft Office\Root\Office16\OUTLOOK.EXE"
        if (Test-Path $outlookPath) {
            Start-Process -FilePath $outlookPath
            Start-Sleep -Seconds 10
            try {
                $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
            } catch {
                try {
                    $outlook = New-Object -ComObject Outlook.Application
                } catch {
                    throw "Failed to connect to Outlook: $_"
                }
            }
        } else {
            throw "Outlook executable not found at $outlookPath"
        }
    }
    return $outlook
}

try {
    $outlook = Get-OutlookConnection
    $outlookNameSpace = $outlook.GetNamespace("MAPI")
    $inbox = $outlookNameSpace.GetDefaultFolder(6)
    $sentFolder = $outlookNameSpace.GetDefaultFolder(5)
    
    # =========================================================================
    # 1. AUTOMATIC CLEANUP OF REPLIED EMAILS (Unflag & Mark Read)
    # =========================================================================
    Write-Host "Checking for completed follow-ups (sent replies)..."
    
    # Get Sent Items from the past 7 days using robust PowerShell comparison
    $cutoffDate = (Get-Date).AddDays(-7)
    $sentItems = $sentFolder.Items
    $sentItems.Sort("[SentOn]", $true)
    $recentSent = @()
    foreach ($sentItem in $sentItems) {
        if ($sentItem.MessageClass -ne $null -and $sentItem.MessageClass.StartsWith("IPM.Note")) {
            if ($sentItem.SentOn -eq $null) { continue }
            if ($sentItem.SentOn -lt $cutoffDate) { break }
            $recentSent += $sentItem
        }
    }
    Write-Host "Found $($recentSent.Count) recent sent items."
    
    # Gather items to check for cleanup:
    # 1. Flagged items from the To-Do folder (reliable, covers all dates)
    # 2. Recent items from the Inbox (past 14 days)
    $itemsToCheck = @{}
    
    try {
        $todoFolder = $outlookNameSpace.GetDefaultFolder(28) # olFolderToDo = 28
        foreach ($item in $todoFolder.Items) {
            if ($item.MessageClass -ne $null -and $item.MessageClass.StartsWith("IPM.Note")) {
                if ($item.FlagStatus -eq 2) {
                    try {
                        $inboxItem = $outlookNameSpace.GetItemFromID($item.EntryID)
                        if ($inboxItem -ne $null) {
                            $itemsToCheck[$inboxItem.EntryID] = $inboxItem
                        }
                    } catch {
                        $itemsToCheck[$item.EntryID] = $item
                    }
                }
            }
        }
    } catch {
        Write-Warning "Failed to read To-Do folder for cleanup: $_"
    }
    
    # Gather recent Inbox items (past 14 days) to bypass index bugs
    $inboxCutoff = (Get-Date).AddDays(-14)
    $inboxCutoffStr = $inboxCutoff.ToString("MM/dd/yyyy hh:mm tt")
    $recentInboxItems = $inbox.Items.Restrict("[ReceivedTime] >= '$inboxCutoffStr'")
    foreach ($item in $recentInboxItems) {
        if ($item.MessageClass -ne $null -and $item.MessageClass.StartsWith("IPM.Note")) {
            $itemsToCheck[$item.EntryID] = $item
        }
    }
    
    Write-Host "Checking $($itemsToCheck.Count) unique inbox items for sent replies..."
    
    # Sync inbox status based on Sent replies
    $cleanupCount = 0
    foreach ($entryID in $itemsToCheck.Keys) {
        $inboxItem = $itemsToCheck[$entryID]
        $replyFound = $false
        $replyItem = $null
        
        foreach ($sentItem in $recentSent) {
            if ($sentItem.ConversationID -eq $inboxItem.ConversationID -and $sentItem.SentOn -gt $inboxItem.ReceivedTime) {
                $replyFound = $true
                $replyItem = $sentItem
                break
            }
        }
        
        if ($replyFound) {
            $changed = $false
            if ($inboxItem.FlagStatus -eq 2) {
                Write-Host "Found sent reply for: '$($inboxItem.Subject)'. Unflagging Inbox item..."
                $inboxItem.ClearTaskFlag()
                $changed = $true
            }
            if ($inboxItem.UnRead) {
                Write-Host "Found sent reply for: '$($inboxItem.Subject)'. Marking Inbox item as read..."
                $inboxItem.UnRead = $false
                $changed = $true
            }
            if ($changed) {
                $inboxItem.Save()
                $cleanupCount++
            }
        }
    }
    Write-Host "Cleanup completed. Updated $cleanupCount items."
    
    # =========================================================================
    # 2. RUN SPECIFIC ACTIONS (Export / Update)
    # =========================================================================
    if ($Action -eq "Export") {
        Write-Host "Exporting emails..."
        
        # Combine unique items in a Hashtable keyed by EntryID
        $itemsToExport = @{}
        
        # 1. Retrieve ALL flagged items from To-Do folder (no date limit, extremely robust)
        $flaggedCount = 0
        try {
            $todoFolder = $outlookNameSpace.GetDefaultFolder(28)
            foreach ($item in $todoFolder.Items) {
                if ($item.MessageClass -ne $null -and $item.MessageClass.StartsWith("IPM.Note")) {
                    if ($item.FlagStatus -eq 2) {
                        try {
                            $inboxItem = $outlookNameSpace.GetItemFromID($item.EntryID)
                            if ($inboxItem -ne $null) {
                                $itemsToExport[$inboxItem.EntryID] = $inboxItem
                                $flaggedCount++
                            }
                        } catch {
                            $itemsToExport[$item.EntryID] = $item
                            $flaggedCount++
                        }
                    }
                }
            }
        } catch {
            Write-Warning "Failed to read from To-Do folder: $_"
        }
        Write-Host "Found $flaggedCount flagged email items using To-Do folder."
        
        # 2. Retrieve recent items (past 7 days)
        $exportCutoff = (Get-Date).AddDays(-7)
        $exportCutoffStr = $exportCutoff.ToString("MM/dd/yyyy hh:mm tt")
        $recentItems = $inbox.Items.Restrict("[ReceivedTime] >= '$exportCutoffStr'")
        $recentCount = 0
        foreach ($item in $recentItems) {
            if ($item.MessageClass -ne $null -and $item.MessageClass.StartsWith("IPM.Note")) {
                if (-not $itemsToExport.ContainsKey($item.EntryID)) {
                    $itemsToExport[$item.EntryID] = $item
                    $recentCount++
                }
            }
        }
        Write-Host "Found $recentCount additional recent items."
        
        # 3. Retrieve unread items (capped to avoid excessive size)
        $unreadItems = $inbox.Items.Restrict("[Unread] = true")
        $unreadCount = 0
        foreach ($item in $unreadItems) {
            if ($unreadCount -ge 100) { break }
            if ($item.MessageClass -ne $null -and $item.MessageClass.StartsWith("IPM.Note")) {
                if (-not $itemsToExport.ContainsKey($item.EntryID)) {
                    $itemsToExport[$item.EntryID] = $item
                    $unreadCount++
                }
            }
        }
        Write-Host "Found $unreadCount additional unread items."
        
        # Convert to list and sort by ReceivedTime descending
        $resultsList = @()
        foreach ($entryID in $itemsToExport.Keys) {
            $resultsList += $itemsToExport[$entryID]
        }
        $resultsList = $resultsList | Sort-Object -Property ReceivedTime -Descending
        
        Write-Host "Total unique items being exported: $($resultsList.Count)"
        
        $results = @()
        foreach ($item in $resultsList) {
            $isUnread = $item.UnRead
            $isFlagged = ($item.FlagStatus -eq 2)
            
            # Check if it has a reply in recentSent
            $hasReply = $false
            foreach ($sentItem in $recentSent) {
                if ($sentItem.ConversationID -eq $item.ConversationID -and $sentItem.SentOn -gt $item.ReceivedTime) {
                    $hasReply = $true
                    break
                }
            }
            
            $body = ""
            try {
                if ($item.Body) {
                    $body = $item.Body
                    if ($body.Length -gt 1000) {
                        $body = $body.Substring(0, 1000) + "..."
                    }
                }
            } catch {
                $body = "[Error retrieving body]"
            }
            
            $results += [PSCustomObject]@{
                EntryID      = $item.EntryID
                ConversationID = $item.ConversationID
                Subject      = $item.Subject
                Sender       = $item.SenderName
                SenderEmail  = $item.SenderEmailAddress
                ReceivedTime = $item.ReceivedTime
                IsUnread     = $isUnread
                IsFlagged    = $isFlagged
                HasReply     = $hasReply
                BodySnippet  = $body
            }
        }
        
        $scratchDir = "C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch"
        if (-not (Test-Path $scratchDir)) {
            New-Item -ItemType Directory -Path $scratchDir -Force | Out-Null
        }
        $exportPath = Join-Path $scratchDir "extracted_emails.json"
        
        $results | ConvertTo-Json -Depth 3 | Out-File -FilePath $exportPath -Encoding utf8
        Write-Host "Emails exported successfully to $exportPath"
    }
    elseif ($Action -eq "Update") {
        if (-not (Test-Path $ActionsJsonPath)) {
            throw "Actions JSON file not found at $ActionsJsonPath"
        }
        $actions = Get-Content -Raw -Path $ActionsJsonPath -Encoding utf8 | ConvertFrom-Json
        
        # Apply updates from Actions JSON
        Write-Host "Applying updates from actions file..."
        foreach ($act in $actions) {
            try {
                $entryID = $act.EntryID
                $mailItem = $outlookNameSpace.GetItemFromID($entryID)
                
                if ($mailItem -ne $null) {
                    # Create draft reply if specified
                    if ($act.DraftReplyText) {
                        Write-Host "Creating draft reply for: $($mailItem.Subject)"
                        $reply = $mailItem.Reply()
                        $reply.Body = $act.DraftReplyText
                        $reply.Save()
                    }
                    
                    # Update flag status if specified
                    if ($act.FlagStatus -eq "Flag") {
                        Write-Host "Flagging email: $($mailItem.Subject)"
                        $mailItem.MarkAsTask(4) # olMarkNoDate = 4
                        $mailItem.Save()
                    } elseif ($act.FlagStatus -eq "Unflag") {
                        Write-Host "Unflagging email: $($mailItem.Subject)"
                        $mailItem.ClearTaskFlag()
                        $mailItem.Save()
                    }
                    
                    # Mark as read once included in the report
                    if ($act.MarkRead -eq $true -or $act.MarkRead -eq "true") {
                        Write-Host "Marking as read: $($mailItem.Subject)"
                        $mailItem.UnRead = $false
                        $mailItem.Save()
                    }
                }
            } catch {
                Write-Warning "Failed to update email with EntryID $($act.EntryID): $_"
            }
        }
        
        # Save report as Word Docx
        if ($ReportContentPath -and (Test-Path $ReportContentPath)) {
            $dateStr = (Get-Date).ToString("yyyy-MM-dd")
            $finalReportPath = ""
            if ($ReportPath) {
                $finalReportPath = Join-Path $ReportPath "Report_$dateStr.docx"
            } else {
                $finalReportPath = "C:\Users\thrift-e\OneDrive - University of Winnipeg\email\Report_$dateStr.docx"
            }
            
            $parentDir = Split-Path $finalReportPath
            if (-not (Test-Path $parentDir)) {
                New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
            }
            
            # Since Word needs to open an HTML file to import formatting, we copy/write it as a temp HTML file
            $tempHtmlPath = Join-Path $parentDir "temp_report_$dateStr.html"
            Copy-Item -Path $ReportContentPath -Destination $tempHtmlPath -Force
            
            Write-Host "Converting report to Word docx format..."
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            try {
                $doc = $word.Documents.Open($tempHtmlPath)
                $doc.SaveAs2($finalReportPath, 16) # wdFormatDocumentDefault = 16
                $doc.Close()
            } finally {
                $word.Quit()
                # Clean up the temp HTML file
                if (Test-Path $tempHtmlPath) {
                    Remove-Item -Path $tempHtmlPath -Force
                }
            }
            Write-Host "Report saved to $finalReportPath"
            
            # Show Windows Toast notification
            try {
                [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType=WindowsRuntime] | Out-Null
                $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
                $textNodes = $template.GetElementsByTagName("text")
                $textNodes.Item(0).AppendChild($template.CreateTextNode("Outlook Agent")) | Out-Null
                $textNodes.Item(1).AppendChild($template.CreateTextNode("Outlook Email Daily Report is ready!`nSaved to $finalReportPath")) | Out-Null
                $toast = [Windows.UI.Notifications.ToastNotification]::new($template)
                $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier("{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe")
                $notifier.Show($toast)
            } catch {
                # Fallback to Wscript.Shell Popup if Toast fails
                $wshell = New-Object -ComObject Wscript.Shell
                $wshell.Popup("Outlook Email Daily Report is ready!`nSaved to $finalReportPath", 0, "Outlook Agent", 64) | Out-Null
            }
        }
    }
} catch {
    Write-Error "Action $Action failed: $_"
    exit 1
}
