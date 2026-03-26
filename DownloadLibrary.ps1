# Add necessary assemblies
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Web

# Global variable to store selected folders
$script:SelectedFolders = @()
$script:SyncAllFolders = $true
$script:FailedFiles = New-Object System.Collections.ArrayList

# Helper function to get library server relative URL
function Get-LibraryServerRelativeUrl {
    param(
        [string]$SiteUrl,
        [string]$LibraryName
    )
    
    try {
        $uri = [System.Uri]$SiteUrl
        $sitePath = $uri.AbsolutePath.TrimEnd('/')
        
        if ([string]::IsNullOrWhiteSpace($sitePath) -or $sitePath -eq '/') {
            return "/$LibraryName"
        } else {
            return "$sitePath/$LibraryName"
        }
    } catch {
        return "/$LibraryName"
    }
}

# Function to verify and get correct library path
function Get-VerifiedLibraryPath {
    param(
        [string]$SiteUrl,
        [string]$LibraryName,
        [System.Net.NetworkCredential]$Credential
    )
    
    $SiteUrl = $SiteUrl.TrimEnd('/')
    
    try {
        $listUrl = "$SiteUrl/_api/web/lists/getbytitle('$LibraryName')"
        
        $webClient = New-Object System.Net.WebClient
        $webClient.Credentials = $Credential
        $webClient.Headers.Add("Accept", "application/json;odata=verbose")
        
        $response = $webClient.DownloadString($listUrl)
        $data = ConvertFrom-Json $response
        
        if ($data.d.RootFolder.ServerRelativeUrl) {
            $webClient.Dispose()
            return $data.d.RootFolder.ServerRelativeUrl
        }
        
        $webClient.Dispose()
    } catch {}
    
    return Get-LibraryServerRelativeUrl -SiteUrl $SiteUrl -LibraryName $LibraryName
}


function Show-FolderSelectionDialog {
    param(
        [string]$SiteUrl,
        [string]$LibraryName,
        [string]$Username,
        [string]$Password
    )
    
    $folderForm = New-Object System.Windows.Forms.Form
    $folderForm.Text = "Select Folders to Sync"
    $folderForm.Size = New-Object System.Drawing.Size(600, 600)
    $folderForm.StartPosition = "CenterScreen"
    $folderForm.FormBorderStyle = "FixedDialog"
    $folderForm.MaximizeBox = $false
    
    $lblMessage = New-Object System.Windows.Forms.Label
    $lblMessage.Location = New-Object System.Drawing.Point(20, 20)
    $lblMessage.Size = New-Object System.Drawing.Size(550, 60)
    $lblMessage.Text = "For large libraries, Recomended to: Sync entire library (fastest) Or manually enter specific folder paths"
    $lblMessage.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $folderForm.Controls.Add($lblMessage)
    
    # Option 1: Sync All
    $radioAll = New-Object System.Windows.Forms.RadioButton
    $radioAll.Location = New-Object System.Drawing.Point(20, 90)
    $radioAll.Size = New-Object System.Drawing.Size(450, 25)
    $radioAll.Text = "Sync entire library (Recommended - Instant)"
    $radioAll.Checked = $true
    $radioAll.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $radioAll.Add_CheckedChanged({
        if ($radioAll.Checked) {
            $txtFolders.Enabled = $false
            $treeView.Enabled = $false
            $btnLoadTree.Enabled = $false
            $btnSelectAll.Enabled = $false
            $btnDeselectAll.Enabled = $false
        }
    })
    $folderForm.Controls.Add($radioAll)
    
    # Option 2: Manual Entry
    $radioManual = New-Object System.Windows.Forms.RadioButton
    $radioManual.Location = New-Object System.Drawing.Point(20, 120)
    $radioManual.Size = New-Object System.Drawing.Size(450, 25)
    $radioManual.Text = "Sync specific folders (enter paths manually - Instant)"
    $radioManual.Font = New-Object System.Drawing.Font("Segoe UI", 10)
    $radioManual.Add_CheckedChanged({
        if ($radioManual.Checked) {
            $txtFolders.Enabled = $true
            $treeView.Enabled = $false
            $btnLoadTree.Enabled = $false
            $btnSelectAll.Enabled = $false
            $btnDeselectAll.Enabled = $false
        }
    })
    $folderForm.Controls.Add($radioManual)
    
    $lblInstructions = New-Object System.Windows.Forms.Label
    $lblInstructions.Location = New-Object System.Drawing.Point(40, 145)
    $lblInstructions.Size = New-Object System.Drawing.Size(520, 20)
    $lblInstructions.Text = "Enter folder paths (one per line), e.g.: /Shared Documents/Finance/2024"
    $lblInstructions.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
    $lblInstructions.ForeColor = [System.Drawing.Color]::Gray
    $folderForm.Controls.Add($lblInstructions)
    
    $txtFolders = New-Object System.Windows.Forms.TextBox
    $txtFolders.Location = New-Object System.Drawing.Point(40, 170)
    $txtFolders.Size = New-Object System.Drawing.Size(520, 80)
    $txtFolders.Multiline = $true
    $txtFolders.ScrollBars = "Vertical"
    $txtFolders.Enabled = $false
    $folderForm.Controls.Add($txtFolders)
    
    # Option 3: Tree View
    $radioTree = New-Object System.Windows.Forms.RadioButton
    $radioTree.Location = New-Object System.Drawing.Point(20, 260)
    $radioTree.Size = New-Object System.Drawing.Size(450, 25)
    $radioTree.Text = "Browse folders visually (click 'Load Tree' - may take time for large libraries)"
    $radioTree.Font = New-Object System.Drawing.Font("Segoe UI", 10)
    $radioTree.Add_CheckedChanged({
        if ($radioTree.Checked) {
            $txtFolders.Enabled = $false
            $treeView.Enabled = $true
            $btnLoadTree.Enabled = $true
            $btnSelectAll.Enabled = $true
            $btnDeselectAll.Enabled = $true
        }
    })
    $folderForm.Controls.Add($radioTree)
    
    # Load Tree Button
    $btnLoadTree = New-Object System.Windows.Forms.Button
    $btnLoadTree.Location = New-Object System.Drawing.Point(40, 290)
    $btnLoadTree.Size = New-Object System.Drawing.Size(120, 30)
    $btnLoadTree.Text = "Load Tree"
    $btnLoadTree.Enabled = $false
    $btnLoadTree.Add_Click({
        # Validate credentials first
        if ([string]::IsNullOrWhiteSpace($Username) -or [string]::IsNullOrWhiteSpace($Password)) {
            [System.Windows.Forms.MessageBox]::Show("Username and Password are required to load folder tree", "Missing Credentials", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        
        $btnLoadTree.Enabled = $false
        $btnLoadTree.Text = "Loading..."
        $folderForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        [System.Windows.Forms.Application]::DoEvents()
        
        # Parallel folder enumeration
        $SiteUrl = $SiteUrl.TrimEnd('/')
        $libraryServerRelativeUrl = Get-LibraryServerRelativeUrl -SiteUrl $SiteUrl -LibraryName $LibraryName
        
        $securePassword = ConvertTo-SecureString $Password -AsPlainText -Force
        $credential = New-Object System.Management.Automation.PSCredential($Username, $securePassword)
        $networkCred = $credential.GetNetworkCredential()
        
        $script:allFolders = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
        $script:foldersQueue = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
        $script:processedFolders = [System.Collections.Hashtable]::Synchronized(@{})
        
        $script:foldersQueue.Enqueue($libraryServerRelativeUrl)
        
        $folderEnumScript = {
            param($SiteUrl, $Username, $Password, $Queue, $AllFolders, $Processed)
            
            try {
                $securePass = ConvertTo-SecureString $Password -AsPlainText -Force
                $cred = New-Object System.Management.Automation.PSCredential($Username, $securePass)
                $networkCred = $cred.GetNetworkCredential()
                
                while ($Queue.Count -gt 0) {
                    $folderUrl = $null
                    
                    $lockTaken = $false
                    try {
                        [System.Threading.Monitor]::Enter($Queue.SyncRoot, [ref]$lockTaken)
                        if ($Queue.Count -gt 0) {
                            $folderUrl = $Queue.Dequeue()
                        }
                    } finally {
                        if ($lockTaken) {
                            [System.Threading.Monitor]::Exit($Queue.SyncRoot)
                        }
                    }
                    
                    if (-not $folderUrl) { break }
                    if ($Processed.ContainsKey($folderUrl)) { continue }
                    $Processed[$folderUrl] = $true
                    
                    $foldersUrl = "$SiteUrl/_api/web/GetFolderByServerRelativeUrl('$folderUrl')/Folders?`$select=Name,ServerRelativeUrl,ItemCount"
                    
                    try {
                        $wc = New-Object System.Net.WebClient
                        $wc.Credentials = $networkCred
                        $wc.Headers.Add("Accept", "application/json;odata=verbose")
                        
                        $response = $wc.DownloadString($foldersUrl)
                        $data = ConvertFrom-Json $response
                        
                        if ($data.d.results) {
                            foreach ($folder in $data.d.results) {
                                if ($folder.Name -ne "Forms") {
                                    $folderInfo = @{
                                        Name = $folder.Name
                                        ServerRelativeUrl = $folder.ServerRelativeUrl
                                        ItemCount = $folder.ItemCount
                                    }
                                    $AllFolders.Add($folderInfo) | Out-Null
                                    $Queue.Enqueue($folder.ServerRelativeUrl)
                                }
                            }
                        }
                        
                        $wc.Dispose()
                    } catch {}
                }
                
                return $true
            } catch {
                return $false
            }
        }
        
        # Use 10 threads for faster enumeration
        $enumPool = [runspacefactory]::CreateRunspacePool(1, 10)
        $enumPool.Open()
        $enumJobs = New-Object System.Collections.ArrayList
        
        for ($i = 0; $i -lt 10; $i++) {
            $ps = [powershell]::Create()
            $ps.RunspacePool = $enumPool
            
            [void]$ps.AddScript($folderEnumScript)
            [void]$ps.AddArgument($SiteUrl)
            [void]$ps.AddArgument($Username)
            [void]$ps.AddArgument($Password)
            [void]$ps.AddArgument($script:foldersQueue)
            [void]$ps.AddArgument($script:allFolders)
            [void]$ps.AddArgument($script:processedFolders)
            
            $job = [PSCustomObject]@{
                Pipe = $ps
                Result = $ps.BeginInvoke()
            }
            
            [void]$enumJobs.Add($job)
        }
        
        # Wait for completion
        $startTime = Get-Date
        while ($enumJobs.Count -gt 0) {
            $finished = @()
            
            for ($i = 0; $i -lt $enumJobs.Count; $i++) {
                if ($enumJobs[$i].Result.IsCompleted) {
                    $enumJobs[$i].Pipe.EndInvoke($enumJobs[$i].Result) | Out-Null
                    $enumJobs[$i].Pipe.Dispose()
                    $finished += $i
                }
            }
            
            for ($i = $finished.Count - 1; $i -ge 0; $i--) {
                $enumJobs.RemoveAt($finished[$i])
            }
            
            $btnLoadTree.Text = "Loading... $($script:allFolders.Count) folders"
            [System.Windows.Forms.Application]::DoEvents()
            
            Start-Sleep -Milliseconds 100
        }
        
        $enumPool.Close()
        $enumPool.Dispose()
        
        $elapsed = (Get-Date) - $startTime
        $folders = $script:allFolders
        
        if ($folders.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No folders found", "Info", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } else {
            # Build tree
            $folderTree = @{}
            foreach ($folder in $folders) {
                $relativePath = $folder.ServerRelativeUrl -replace "^$libraryServerRelativeUrl/", ""
                $parts = $relativePath.Split('/')
                $parentPath = if ($parts.Count -gt 1) { 
                    ($parts[0..($parts.Count-2)] -join '/')
                } else { 
                    "" 
                }
                
                if (-not $folderTree.ContainsKey($parentPath)) {
                    $folderTree[$parentPath] = @()
                }
                $folderTree[$parentPath] += @{
                    Name = $folder.Name
                    RelativePath = $relativePath
                    ServerRelativeUrl = $folder.ServerRelativeUrl
                    ItemCount = $folder.ItemCount
                }
            }
            
            # Add root folders to tree
            function Add-ChildNodes {
                param(
                    [System.Windows.Forms.TreeNode]$ParentNode,
                    [string]$ParentPath,
                    [hashtable]$FolderTree
                )
                
                if ($FolderTree.ContainsKey($ParentPath)) {
                    foreach ($folder in $FolderTree[$ParentPath]) {
                        $childNode = New-Object System.Windows.Forms.TreeNode
                        $childNode.Text = "$($folder.Name) ($($folder.ItemCount) items)"
                        $childNode.Tag = $folder.ServerRelativeUrl
                        $childNode.Checked = $true
                        
                        Add-ChildNodes -ParentNode $childNode -ParentPath $folder.RelativePath -FolderTree $FolderTree
                        
                        $ParentNode.Nodes.Add($childNode) | Out-Null
                    }
                }
            }
            
            $treeView.Nodes.Clear()
            if ($folderTree.ContainsKey("")) {
                foreach ($folder in $folderTree[""]) {
                    $node = New-Object System.Windows.Forms.TreeNode
                    $node.Text = "$($folder.Name) ($($folder.ItemCount) items)"
                    $node.Tag = $folder.ServerRelativeUrl
                    $node.Checked = $true
                    
                    Add-ChildNodes -ParentNode $node -ParentPath $folder.RelativePath -FolderTree $folderTree
                    
                    $treeView.Nodes.Add($node) | Out-Null
                }
            }
            
            $btnLoadTree.Text = "Loaded $($folders.Count) folders in $([math]::Round($elapsed.TotalSeconds))s"
        }
        
        $folderForm.Cursor = [System.Windows.Forms.Cursors]::Default
    })
    $folderForm.Controls.Add($btnLoadTree)
    
    # Tree View
    $treeView = New-Object System.Windows.Forms.TreeView
    $treeView.Location = New-Object System.Drawing.Point(40, 330)
    $treeView.Size = New-Object System.Drawing.Size(520, 180)
    $treeView.CheckBoxes = $true
    $treeView.Enabled = $false
    $folderForm.Controls.Add($treeView)
    
    # Select/Deselect All Buttons
    $btnSelectAll = New-Object System.Windows.Forms.Button
    $btnSelectAll.Location = New-Object System.Drawing.Point(40, 520)
    $btnSelectAll.Size = New-Object System.Drawing.Size(100, 25)
    $btnSelectAll.Text = "Select All"
    $btnSelectAll.Enabled = $false
    $btnSelectAll.Add_Click({
        function Set-NodeChecked {
            param([System.Windows.Forms.TreeNode]$Node, [bool]$Checked)
            $Node.Checked = $Checked
            foreach ($child in $Node.Nodes) {
                Set-NodeChecked -Node $child -Checked $Checked
            }
        }
        foreach ($node in $treeView.Nodes) {
            Set-NodeChecked -Node $node -Checked $true
        }
    })
    $folderForm.Controls.Add($btnSelectAll)
    
    $btnDeselectAll = New-Object System.Windows.Forms.Button
    $btnDeselectAll.Location = New-Object System.Drawing.Point(150, 520)
    $btnDeselectAll.Size = New-Object System.Drawing.Size(100, 25)
    $btnDeselectAll.Text = "Deselect All"
    $btnDeselectAll.Enabled = $false
    $btnDeselectAll.Add_Click({
        function Set-NodeChecked {
            param([System.Windows.Forms.TreeNode]$Node, [bool]$Checked)
            $Node.Checked = $Checked
            foreach ($child in $Node.Nodes) {
                Set-NodeChecked -Node $child -Checked $Checked
            }
        }
        foreach ($node in $treeView.Nodes) {
            Set-NodeChecked -Node $node -Checked $false
        }
    })
    $folderForm.Controls.Add($btnDeselectAll)
    
    # OK and Cancel Buttons
    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Location = New-Object System.Drawing.Point(380, 520)
    $btnOK.Size = New-Object System.Drawing.Size(90, 25)
    $btnOK.Text = "OK"
    $btnOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $folderForm.Controls.Add($btnOK)
    
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Location = New-Object System.Drawing.Point(480, 520)
    $btnCancel.Size = New-Object System.Drawing.Size(90, 25)
    $btnCancel.Text = "Cancel"
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $folderForm.Controls.Add($btnCancel)
    
    $folderForm.AcceptButton = $btnOK
    $folderForm.CancelButton = $btnCancel
    
    $result = $folderForm.ShowDialog()
    
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        if ($radioAll.Checked) {
            # Sync entire library
            $script:SyncAllFolders = $true
        } elseif ($radioManual.Checked) {
            # Manual entry
            $script:SyncAllFolders = $false
            $script:SelectedFolders = @()
            $lines = $txtFolders.Text -split "`r?`n"
            foreach ($line in $lines) {
                $line = $line.Trim()
                if (![string]::IsNullOrWhiteSpace($line)) {
                    $script:SelectedFolders += $line
                }
            }
            
            if ($script:SelectedFolders.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please enter at least one folder path", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return $false
            }
        } elseif ($radioTree.Checked) {
            # Tree selection
            $script:SyncAllFolders = $false
            $script:SelectedFolders = @()
            
            function Get-CheckedNodes {
                param([System.Windows.Forms.TreeNode]$Node)
                
                if ($Node.Checked) {
                    $script:SelectedFolders += $Node.Tag
                }
                
                foreach ($child in $Node.Nodes) {
                    Get-CheckedNodes -Node $child
                }
            }
            
            foreach ($node in $treeView.Nodes) {
                Get-CheckedNodes -Node $node
            }
            
            if ($script:SelectedFolders.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one folder", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return $false
            }
        }
        
        return $true
    }
    
    return $false
}

# Helper function to shorten long filenames (Windows 260 char limit)
function Get-SafeLocalPath {
    param(
        [string]$LocalPath,
        [string]$RelativePath,
        [string]$FileName
    )
    
    $fullPath = if ($RelativePath) {
        Join-Path (Join-Path $LocalPath $RelativePath) $FileName
    } else {
        Join-Path $LocalPath $FileName
    }
    
    # Check if path is too long (Windows MAX_PATH is 260)
    if ($fullPath.Length -gt 250) {
        # Shorten the filename
        $extension = [System.IO.Path]::GetExtension($FileName)
        $nameWithoutExt = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
        
        # Calculate how many chars we need to trim
        $maxNameLength = 250 - $LocalPath.Length - $RelativePath.Length - $extension.Length - 10
        
        if ($maxNameLength -lt 20) {
            $maxNameLength = 20
        }
        
        if ($nameWithoutExt.Length -gt $maxNameLength) {
            # Hash the full name to keep it unique
            $hash = [System.BitConverter]::ToString([System.Security.Cryptography.MD5]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($FileName))).Replace("-", "").Substring(0, 8)
            $shortenedName = $nameWithoutExt.Substring(0, $maxNameLength) + "_" + $hash + $extension
            
            $fullPath = if ($RelativePath) {
                Join-Path (Join-Path $LocalPath $RelativePath) $shortenedName
            } else {
                Join-Path $LocalPath $shortenedName
            }
        }
    }
    
    return $fullPath
}

# Export failed files to CSV
function Export-FailedFiles {
    param([string]$ExportPath)
    
    if ($script:FailedFiles.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No failed files to export", "Export", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "CSV Files (*.csv)|*.csv"
    $saveDialog.FileName = "FailedFiles_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    $saveDialog.InitialDirectory = $ExportPath
    
    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $script:FailedFiles | Export-Csv -Path $saveDialog.FileName -NoTypeInformation -Encoding UTF8
            [System.Windows.Forms.MessageBox]::Show("Failed files exported to:`n$($saveDialog.FileName)", "Export Complete", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
}

# Retry failed files
function Retry-FailedFiles {
    param(
        [string]$SiteUrl,
        [string]$Username,
        [string]$Password,
        [System.Windows.Forms.RichTextBox]$LogBox,
        [System.Windows.Forms.ProgressBar]$ProgressBar,
        [System.Windows.Forms.Label]$StatusLabel
    )
    
    if ($script:FailedFiles.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No failed files to retry", "Retry", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    
    $LogBox.AppendText("`n=== RETRYING FAILED FILES ===`n")
    $LogBox.AppendText("Retrying $($script:FailedFiles.Count) files...`n`n")
    [System.Windows.Forms.Application]::DoEvents()
    
    $securePassword = ConvertTo-SecureString $Password -AsPlainText -Force
    $credential = New-Object System.Management.Automation.PSCredential($Username, $securePassword)
    $networkCred = $credential.GetNetworkCredential()
    
    $ProgressBar.Maximum = $script:FailedFiles.Count
    $ProgressBar.Value = 0
    
    $retriedSuccess = 0
    $retriedFailed = 0
    $newFailedFiles = New-Object System.Collections.ArrayList
    
    $webClient = New-Object System.Net.WebClient
    $webClient.Credentials = $networkCred
    
    foreach ($failedFile in $script:FailedFiles) {
        $StatusLabel.Text = "Retrying: $($failedFile.FileName) ($($retriedSuccess + $retriedFailed + 1)/$($script:FailedFiles.Count))"
        [System.Windows.Forms.Application]::DoEvents()
        
        $folder = Split-Path $failedFile.LocalPath -Parent
        if (!(Test-Path $folder)) {
            New-Item -ItemType Directory -Path $folder -Force | Out-Null
        }
        
        $downloaded = $false
        $methods = @(
            "$SiteUrl$($failedFile.SharePointPath)",
            "$SiteUrl/_api/web/GetFileByServerRelativeUrl('$($failedFile.SharePointPath)')/`$value"
        )
        
        foreach ($url in $methods) {
            try {
                $webClient.DownloadFile($url, $failedFile.LocalPath)
                $downloaded = $true
                break
            } catch {
                continue
            }
        }
        
        if ($downloaded) {
            $retriedSuccess++
            $LogBox.AppendText("[SUCCESS] $($failedFile.FileName)`n")
        } else {
            $retriedFailed++
            $newFailedFiles += $failedFile
            $LogBox.AppendText("[STILL FAILED] $($failedFile.FileName)`n")
        }
        
        $LogBox.SelectionStart = $LogBox.Text.Length
        $LogBox.ScrollToCaret()
        $ProgressBar.Value = $retriedSuccess + $retriedFailed
        [System.Windows.Forms.Application]::DoEvents()
    }
    
    $webClient.Dispose()
    $script:FailedFiles = $newFailedFiles
    
    $LogBox.AppendText("`n========================================`n")
    $LogBox.AppendText("Retry Complete! Successful: $retriedSuccess | Still Failed: $retriedFailed`n")
    $LogBox.AppendText("========================================`n")
    
    $StatusLabel.Text = "Retry complete! $retriedSuccess succeeded, $retriedFailed still failed"
    
    [System.Windows.Forms.MessageBox]::Show(
        "Retry completed!`n`nSuccessful: $retriedSuccess`nStill Failed: $retriedFailed",
        "Retry Complete",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )
}

function Start-SmartDownload {
    param(
        [string]$SiteUrl,
        [string]$LibraryName,
        [string]$LocalPath,
        [string]$Username,
        [string]$Password,
        [System.Windows.Forms.RichTextBox]$LogBox,
        [System.Windows.Forms.ProgressBar]$ProgressBar,
        [System.Windows.Forms.Label]$StatusLabel
    )
    
    try {
        if ([string]::IsNullOrWhiteSpace($Username) -or [string]::IsNullOrWhiteSpace($Password)) {
            throw "Username and Password are required!"
        }
        
        $SiteUrl = $SiteUrl.TrimEnd('/')
        
        $StatusLabel.Text = "Connecting to SharePoint..."
        $LogBox.AppendText("=== SMART DOWNLOAD MODE (Parallel + Long Filename Support) ===`n")
        $LogBox.AppendText("Site URL: $SiteUrl`n")
        $LogBox.AppendText("Library: $LibraryName`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $securePassword = ConvertTo-SecureString $Password -AsPlainText -Force
        $credential = New-Object System.Management.Automation.PSCredential($Username, $securePassword)
        $networkCred = $credential.GetNetworkCredential()
        
        $LogBox.AppendText("Verifying library path...`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $libraryServerRelativeUrl = Get-VerifiedLibraryPath -SiteUrl $SiteUrl -LibraryName $LibraryName -Credential $networkCred
        
        $LogBox.AppendText("Library Path: $libraryServerRelativeUrl`n")
        
        if ($script:SyncAllFolders) {
            $LogBox.AppendText("Mode: Sync entire library`n`n")
        } else {
            $LogBox.AppendText("Mode: Sync selected folders only ($($script:SelectedFolders.Count) folders)`n`n")
        }
        
        [System.Windows.Forms.Application]::DoEvents()
        
        # PARALLEL FOLDER ENUMERATION
        $LogBox.AppendText("Starting PARALLEL file enumeration...`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $enumStartTime = Get-Date
        
        $script:allFiles = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
        $script:processedFolders = [System.Collections.Hashtable]::Synchronized(@{})
        $script:foldersToProcess = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
        
        if ($script:SyncAllFolders) {
            $script:foldersToProcess.Enqueue($libraryServerRelativeUrl)
        } else {
            foreach ($selectedFolder in $script:SelectedFolders) {
                $script:foldersToProcess.Enqueue($selectedFolder)
            }
        }
        
        $enumerationScript = {
            param($SiteUrl, $Username, $Password, $FoldersQueue, $FilesCollection, $ProcessedFolders)
            
            try {
                $securePass = ConvertTo-SecureString $Password -AsPlainText -Force
                $cred = New-Object System.Management.Automation.PSCredential($Username, $securePass)
                $networkCred = $cred.GetNetworkCredential()
                
                $localFilesFound = 0
                
                while ($FoldersQueue.Count -gt 0) {
                    $folderUrl = $null
                    
                    $lockTaken = $false
                    try {
                        [System.Threading.Monitor]::Enter($FoldersQueue.SyncRoot, [ref]$lockTaken)
                        if ($FoldersQueue.Count -gt 0) {
                            $folderUrl = $FoldersQueue.Dequeue()
                        }
                    } finally {
                        if ($lockTaken) {
                            [System.Threading.Monitor]::Exit($FoldersQueue.SyncRoot)
                        }
                    }
                    
                    if (-not $folderUrl) { break }
                    
                    if ($ProcessedFolders.ContainsKey($folderUrl)) { continue }
                    $ProcessedFolders[$folderUrl] = $true
                    
                    $filesUrl = "$SiteUrl/_api/web/GetFolderByServerRelativeUrl('$folderUrl')/Files?`$select=ServerRelativeUrl,Name,TimeLastModified,Length"
                    
                    try {
                        $wc = New-Object System.Net.WebClient
                        $wc.Credentials = $networkCred
                        $wc.Headers.Add("Accept", "application/json;odata=verbose")
                        
                        $response = $wc.DownloadString($filesUrl)
                        $data = ConvertFrom-Json $response
                        
                        if ($data.d.results) {
                            foreach ($file in $data.d.results) {
                                $FilesCollection.Add($file) | Out-Null
                                $localFilesFound++
                            }
                        }
                        
                        $wc.Dispose()
                    } catch {}
                    
                    $foldersUrl = "$SiteUrl/_api/web/GetFolderByServerRelativeUrl('$folderUrl')/Folders"
                    
                    try {
                        $wc = New-Object System.Net.WebClient
                        $wc.Credentials = $networkCred
                        $wc.Headers.Add("Accept", "application/json;odata=verbose")
                        
                        $response = $wc.DownloadString($foldersUrl)
                        $data = ConvertFrom-Json $response
                        
                        if ($data.d.results) {
                            foreach ($subfolder in $data.d.results) {
                                if ($subfolder.Name -ne "Forms") {
                                    $FoldersQueue.Enqueue($subfolder.ServerRelativeUrl)
                                }
                            }
                        }
                        
                        $wc.Dispose()
                    } catch {}
                }
                
                return $localFilesFound
                
            } catch {
                return 0
            }
        }
        
        $EnumRunspacePool = [runspacefactory]::CreateRunspacePool(1, 10)
        $EnumRunspacePool.Open()
        $EnumJobs = New-Object System.Collections.ArrayList
        
        for ($i = 0; $i -lt 10; $i++) {
            $PowerShell = [powershell]::Create()
            $PowerShell.RunspacePool = $EnumRunspacePool
            
            [void]$PowerShell.AddScript($enumerationScript)
            [void]$PowerShell.AddArgument($SiteUrl)
            [void]$PowerShell.AddArgument($Username)
            [void]$PowerShell.AddArgument($Password)
            [void]$PowerShell.AddArgument($script:foldersToProcess)
            [void]$PowerShell.AddArgument($script:allFiles)
            [void]$PowerShell.AddArgument($script:processedFolders)
            
            $JobObj = [PSCustomObject]@{
                Pipe = $PowerShell
                Result = $PowerShell.BeginInvoke()
            }
            
            [void]$EnumJobs.Add($JobObj)
        }
        
        $lastEnumUpdate = Get-Date
        $lastFileCount = 0
        
        while ($EnumJobs.Count -gt 0) {
            $finished = @()
            
            for ($i = 0; $i -lt $EnumJobs.Count; $i++) {
                if ($EnumJobs[$i].Result.IsCompleted) {
                    $result = $EnumJobs[$i].Pipe.EndInvoke($EnumJobs[$i].Result)
                    $EnumJobs[$i].Pipe.Dispose()
                    $finished += $i
                }
            }
            
            for ($i = $finished.Count - 1; $i -ge 0; $i--) {
                $EnumJobs.RemoveAt($finished[$i])
            }
            
            if (((Get-Date) - $lastEnumUpdate).TotalSeconds -gt 2) {
                $currentFileCount = $script:allFiles.Count
                $filesPerSec = ($currentFileCount - $lastFileCount) / 2
                
                $StatusLabel.Text = "Enumerating: $currentFileCount files | $($script:processedFolders.Count) folders | $([math]::Round($filesPerSec, 1)) files/sec"
                
                if ($currentFileCount % 500 -eq 0 -and $currentFileCount -gt 0) {
                    $LogBox.AppendText("Found $currentFileCount files...`n")
                    $LogBox.SelectionStart = $LogBox.Text.Length
                    $LogBox.ScrollToCaret()
                }
                
                [System.Windows.Forms.Application]::DoEvents()
                $lastFileCount = $currentFileCount
                $lastEnumUpdate = Get-Date
            }
            
            Start-Sleep -Milliseconds 200
        }
        
        $EnumRunspacePool.Close()
        $EnumRunspacePool.Dispose()
        
        $files = $script:allFiles
        
        $enumTime = (Get-Date) - $enumStartTime
        
        if ($files.Count -eq 0) {
            throw "No files found in selected folders."
        }
        
        $LogBox.AppendText("`nEnumeration complete!`n")
        $LogBox.AppendText("Found $($files.Count) files in $([math]::Round($enumTime.TotalMinutes, 1)) min`n")
        $LogBox.AppendText("Speed: $([math]::Round($files.Count / $enumTime.TotalSeconds, 1)) files/sec`n`n")
        $LogBox.AppendText("Comparing with local files...`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        if (!(Test-Path $LocalPath)) {
            New-Item -ItemType Directory -Path $LocalPath -Force | Out-Null
        }
        
        $filesToDownload = @()
        $skippedCount = 0
        $shortenedCount = 0
        
        foreach ($file in $files) {
            $fileServerRelativeUrl = $file.ServerRelativeUrl
            $fileName = $file.Name
            $modified = $file.TimeLastModified
            
            $relativePath = ""
            if ($fileServerRelativeUrl.StartsWith($libraryServerRelativeUrl + '/')) {
                $pathAfterLibrary = $fileServerRelativeUrl.Substring($libraryServerRelativeUrl.Length + 1)
                $lastSlash = $pathAfterLibrary.LastIndexOf('/')
                if ($lastSlash -gt 0) {
                    $relativePath = $pathAfterLibrary.Substring(0, $lastSlash)
                }
            }
            
            # Use safe path function for long filenames
            $localFilePath = Get-SafeLocalPath -LocalPath $LocalPath -RelativePath $relativePath -FileName $fileName
            
            if ($localFilePath -notlike "*$fileName") {
                $shortenedCount++
            }
            
            $shouldDownload = $false
            $reason = "SKIP"
            
            if (!(Test-Path $localFilePath)) {
                $shouldDownload = $true
                $reason = "NEW"
            } else {
                if ($modified) {
                    try {
                        $spModifiedDate = [DateTime]::Parse($modified)
                        $localFile = Get-Item $localFilePath
                        if ($spModifiedDate -gt $localFile.LastWriteTime.AddSeconds(2)) {
                            $shouldDownload = $true
                            $reason = "UPDATED"
                        } else {
                            $skippedCount++
                        }
                    } catch {
                        $skippedCount++
                    }
                } else {
                    $skippedCount++
                }
            }
            
            if ($shouldDownload) {
                $filesToDownload += @{
                    ServerRelativeUrl = $fileServerRelativeUrl
                    LocalPath = $localFilePath
                    FileName = $fileName
                    RelativePath = $relativePath
                    Reason = $reason
                }
            }
        }
        
        if ($shortenedCount -gt 0) {
            $LogBox.AppendText("NOTE: $shortenedCount files have long names and will be shortened`n")
        }
        
        if ($filesToDownload.Count -eq 0) {
            $LogBox.AppendText("`nAll files are up to date!`n")
            $StatusLabel.Text = "Nothing to download"
            
            [System.Windows.Forms.MessageBox]::Show(
                "All $($files.Count) files are already up to date!",
                "Smart Download",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
            return
        }
        
        $LogBox.AppendText("`n$($filesToDownload.Count) files need to be downloaded.`n")
        $LogBox.AppendText("Skipped $skippedCount up-to-date files.`n`n")
        
        $threadCount = 10
        
        if ($filesToDownload.Count -gt 100) {
            $threadForm = New-Object System.Windows.Forms.Form
            $threadForm.Text = "Download Settings"
            $threadForm.Size = New-Object System.Drawing.Size(400, 200)
            $threadForm.StartPosition = "CenterScreen"
            
            $lblThread = New-Object System.Windows.Forms.Label
            $lblThread.Location = New-Object System.Drawing.Point(20, 20)
            $lblThread.Size = New-Object System.Drawing.Size(350, 40)
            $lblThread.Text = "Number of parallel downloads (1-20):`nMore = faster but higher network load"
            $threadForm.Controls.Add($lblThread)
            
            $numThread = New-Object System.Windows.Forms.NumericUpDown
            $numThread.Location = New-Object System.Drawing.Point(20, 70)
            $numThread.Size = New-Object System.Drawing.Size(100, 25)
            $numThread.Minimum = 1
            $numThread.Maximum = 20
            $numThread.Value = 10
            $threadForm.Controls.Add($numThread)
            
            $lblInfo = New-Object System.Windows.Forms.Label
            $lblInfo.Location = New-Object System.Drawing.Point(20, 100)
            $lblInfo.Size = New-Object System.Drawing.Size(350, 20)
            $lblInfo.Text = "Recommended: 10 for office network, 5 for VPN"
            $lblInfo.ForeColor = [System.Drawing.Color]::Gray
            $lblInfo.Font = New-Object System.Drawing.Font("Segoe UI", 8, [System.Drawing.FontStyle]::Italic)
            $threadForm.Controls.Add($lblInfo)
            
            $btnThreadOK = New-Object System.Windows.Forms.Button
            $btnThreadOK.Location = New-Object System.Drawing.Point(150, 120)
            $btnThreadOK.Size = New-Object System.Drawing.Size(100, 30)
            $btnThreadOK.Text = "Start Download"
            $btnThreadOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $threadForm.Controls.Add($btnThreadOK)
            
            $btnThreadCancel = New-Object System.Windows.Forms.Button
            $btnThreadCancel.Location = New-Object System.Drawing.Point(260, 120)
            $btnThreadCancel.Size = New-Object System.Drawing.Size(100, 30)
            $btnThreadCancel.Text = "Cancel"
            $btnThreadCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $threadForm.Controls.Add($btnThreadCancel)
            
            $result = $threadForm.ShowDialog()
            
            if ($result -eq [System.Windows.Forms.DialogResult]::Cancel) {
                $LogBox.AppendText("Download cancelled by user.`n")
                return
            }
            
            $threadCount = $numThread.Value
        }
        
        $LogBox.AppendText("Using $threadCount parallel downloads`n")
        $LogBox.AppendText("Starting download...`n`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        # Clear previous failed files
        $script:FailedFiles = New-Object System.Collections.ArrayList
        
        $ProgressBar.Maximum = $filesToDownload.Count
        $ProgressBar.Value = 0
        
        $script:downloadedCount = 0
        $script:failedCount = 0
        $script:downloadedFiles = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
        $script:failedFiles = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
        
        $RunspacePool = [runspacefactory]::CreateRunspacePool(1, $threadCount)
        $RunspacePool.Open()
        $Jobs = New-Object System.Collections.ArrayList
        
        $downloadStartTime = Get-Date
        
        $downloadScript = {
            param($SiteUrl, $FileInfo, $Username, $Password)
            
            try {
                $securePass = ConvertTo-SecureString $Password -AsPlainText -Force
                $cred = New-Object System.Management.Automation.PSCredential($Username, $securePass)
                $networkCred = $cred.GetNetworkCredential()
                
                $folder = Split-Path $FileInfo.LocalPath -Parent
                if (!(Test-Path $folder)) {
                    New-Item -ItemType Directory -Path $folder -Force | Out-Null
                }
                
                $webClient = New-Object System.Net.WebClient
                $webClient.Credentials = $networkCred
                
                $downloaded = $false
                $methods = @(
                    "$SiteUrl$($FileInfo.ServerRelativeUrl)",
                    "$SiteUrl/_api/web/GetFileByServerRelativeUrl('$($FileInfo.ServerRelativeUrl)')/`$value",
                    "$SiteUrl$($FileInfo.ServerRelativeUrl.Replace(' ', '%20').Replace('#', '%23'))"
                )
                
                foreach ($url in $methods) {
                    try {
                        $webClient.DownloadFile($url, $FileInfo.LocalPath)
                        $downloaded = $true
                        break
                    } catch {
                        continue
                    }
                }
                
                $webClient.Dispose()
                
                return @{
                    Success = $downloaded
                    FileName = $FileInfo.FileName
                    SharePointPath = $FileInfo.ServerRelativeUrl
                    LocalPath = $FileInfo.LocalPath
                    Reason = $FileInfo.Reason
                    Error = if (-not $downloaded) { "All download methods failed" } else { "" }
                }
                
            } catch {
                return @{
                    Success = $false
                    FileName = $FileInfo.FileName
                    SharePointPath = $FileInfo.ServerRelativeUrl
                    LocalPath = $FileInfo.LocalPath
                    Error = $_.Exception.Message
                }
            }
        }
        
        foreach ($fileInfo in $filesToDownload) {
            $PowerShell = [powershell]::Create()
            $PowerShell.RunspacePool = $RunspacePool
            
            [void]$PowerShell.AddScript($downloadScript)
            [void]$PowerShell.AddArgument($SiteUrl)
            [void]$PowerShell.AddArgument($fileInfo)
            [void]$PowerShell.AddArgument($Username)
            [void]$PowerShell.AddArgument($Password)
            
            $JobObj = [PSCustomObject]@{
                Pipe = $PowerShell
                Result = $PowerShell.BeginInvoke()
            }
            
            [void]$Jobs.Add($JobObj)
        }
        
        $lastUpdate = Get-Date
        
        while ($Jobs.Count -gt 0) {
            $finished = @()
            
            for ($i = 0; $i -lt $Jobs.Count; $i++) {
                if ($Jobs[$i].Result.IsCompleted) {
                    $result = $Jobs[$i].Pipe.EndInvoke($Jobs[$i].Result)
                    $Jobs[$i].Pipe.Dispose()
                    
                    if ($result.Success) {
                        $script:downloadedCount++
                        try {
                            $script:downloadedFiles.Add($result.FileName) | Out-Null
                        } catch {}
                    } else {
                        $script:failedCount++
                        try {
                            $script:failedFiles.Add($result.FileName) | Out-Null
                        } catch {}
                        # Add to global FailedFiles list with full details
                        try {
                            $failedFileObj = [PSCustomObject]@{
                                FileName = $result.FileName
                                SharePointPath = $result.SharePointPath
                                LocalPath = $result.LocalPath
                                Error = $result.Error
                                Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                            }
                            $script:FailedFiles = $script:FailedFiles + @($failedFileObj)
                        } catch {
                            # Fallback - recreate as ArrayList if needed
                            if ($script:FailedFiles -isnot [System.Collections.ArrayList]) {
                                $temp = New-Object System.Collections.ArrayList
                                foreach ($item in $script:FailedFiles) {
                                    $temp.Add($item) | Out-Null
                                }
                                $script:FailedFiles = $temp
                            }
                            $script:FailedFiles.Add($failedFileObj) | Out-Null
                        }
                    }
                    
                    $finished += $i
                }
            }
            
            for ($i = $finished.Count - 1; $i -ge 0; $i--) {
                $Jobs.RemoveAt($finished[$i])
            }
            
            if (((Get-Date) - $lastUpdate).TotalSeconds -gt 1) {
                $completedJobs = $script:downloadedCount + $script:failedCount
                $ProgressBar.Value = $completedJobs
                
                $elapsed = (Get-Date) - $downloadStartTime
                if ($completedJobs -gt 0) {
                    $avgTimePerFile = $elapsed.TotalSeconds / $completedJobs
                    $remaining = ($filesToDownload.Count - $completedJobs) * $avgTimePerFile
                    
                    $speed = $completedJobs / $elapsed.TotalSeconds
                    
                    $StatusLabel.Text = "Downloaded: $($script:downloadedCount) | Failed: $($script:failedCount) | Speed: $([math]::Round($speed, 1)) files/sec | ~$([math]::Round($remaining/60)) min left"
                }
                
                if ($completedJobs % 50 -eq 0) {
                    $LogBox.AppendText("Progress: $completedJobs / $($filesToDownload.Count) files`n")
                    $LogBox.SelectionStart = $LogBox.Text.Length
                    $LogBox.ScrollToCaret()
                }
                
                [System.Windows.Forms.Application]::DoEvents()
                $lastUpdate = Get-Date
            }
            
            Start-Sleep -Milliseconds 100
        }
        
        $RunspacePool.Close()
        $RunspacePool.Dispose()
        
        $downloadTime = (Get-Date) - $downloadStartTime
        $totalTime = (Get-Date) - $enumStartTime
        $avgSpeed = if ($downloadTime.TotalSeconds -gt 0) { $filesToDownload.Count / $downloadTime.TotalSeconds } else { 0 }
        
        $LogBox.AppendText("`n========================================`n")
        $LogBox.AppendText("COMPLETE!`n")
        $LogBox.AppendText("Total Files: $($files.Count)`n")
        $LogBox.AppendText("Downloaded: $($script:downloadedCount)`n")
        $LogBox.AppendText("Failed: $($script:failedCount)`n")
        $LogBox.AppendText("Skipped: $skippedCount`n")
        if ($shortenedCount -gt 0) {
            $LogBox.AppendText("Long names shortened: $shortenedCount`n")
        }
        $LogBox.AppendText("`nEnumeration: $([math]::Round($enumTime.TotalMinutes, 1)) min`n")
        $LogBox.AppendText("Download: $([math]::Round($downloadTime.TotalMinutes, 1)) min`n")
        $LogBox.AppendText("Total: $([math]::Round($totalTime.TotalMinutes, 1)) min`n")
        $LogBox.AppendText("Speed: $([math]::Round($avgSpeed, 1)) files/sec`n")
        $LogBox.AppendText("========================================`n")
        
        $StatusLabel.Text = "Complete! $($script:downloadedCount) files in $([math]::Round($totalTime.TotalMinutes, 1)) min"
        
        [System.Windows.Forms.MessageBox]::Show(
            "Complete!`n`nEnumeration: $([math]::Round($enumTime.TotalMinutes, 1)) min`nDownload: $([math]::Round($downloadTime.TotalMinutes, 1)) min`nTotal: $([math]::Round($totalTime.TotalMinutes, 1)) min`n`nFiles: $($script:downloadedCount) downloaded, $skippedCount skipped, $($script:failedCount) failed",
            "Download Complete",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        
    } catch {
        $LogBox.AppendText("`n[ERROR] $($_.Exception.Message)`n")
        $StatusLabel.Text = "Error occurred"
        [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# Smart Upload function - WITH PARALLEL UPLOADS
function Start-SmartUpload {
    param(
        [string]$SiteUrl,
        [string]$LibraryName,
        [string]$LocalPath,
        [string]$Username,
        [string]$Password,
        [System.Windows.Forms.RichTextBox]$LogBox,
        [System.Windows.Forms.ProgressBar]$ProgressBar,
        [System.Windows.Forms.Label]$StatusLabel
    )
    
    try {
        if ([string]::IsNullOrWhiteSpace($Username) -or [string]::IsNullOrWhiteSpace($Password)) {
            throw "Username and Password are required!"
        }
        
        if (!(Test-Path $LocalPath)) {
            throw "Local folder does not exist: $LocalPath"
        }
        
        $SiteUrl = $SiteUrl.TrimEnd('/')
        
        $StatusLabel.Text = "Connecting to SharePoint..."
        $LogBox.AppendText("=== SMART UPLOAD MODE (Parallel) ===`n")
        $LogBox.AppendText("Site URL: $SiteUrl`n")
        $LogBox.AppendText("Library: $LibraryName`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $securePassword = ConvertTo-SecureString $Password -AsPlainText -Force
        $credential = New-Object System.Management.Automation.PSCredential($Username, $securePassword)
        $networkCred = $credential.GetNetworkCredential()
        
        $libraryServerRelativeUrl = Get-VerifiedLibraryPath -SiteUrl $SiteUrl -LibraryName $LibraryName -Credential $networkCred
        
        $LogBox.AppendText("Library Path: $libraryServerRelativeUrl`n")
        $LogBox.AppendText("Getting security token...`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $contextInfoUrl = "$SiteUrl/_api/contextinfo"
        $webRequest = [System.Net.WebRequest]::Create($contextInfoUrl)
        $webRequest.Credentials = $networkCred
        $webRequest.Method = "POST"
        $webRequest.Accept = "application/json;odata=verbose"
        $webRequest.ContentLength = 0
        
        $response = $webRequest.GetResponse()
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
        $responseText = $reader.ReadToEnd()
        $reader.Close()
        $response.Close()
        
        $contextData = ConvertFrom-Json $responseText
        $formDigestValue = $contextData.d.GetContextWebInformation.FormDigestValue
        
        $LogBox.AppendText("Scanning local files...`n")
        $localFiles = Get-ChildItem -Path $LocalPath -File -Recurse
        $LogBox.AppendText("Found $($localFiles.Count) local files.`n`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $filesToUpload = @()
        $skippedCount = 0
        
        foreach ($localFile in $localFiles) {
            $fileName = $localFile.Name
            $relativePath = $localFile.FullName.Replace($LocalPath, "").TrimStart('\').Replace('\', '/')
            $relativePath = $relativePath.Replace("/$fileName", "")
            
            $fileKey = if ($relativePath) { "$relativePath/$fileName" } else { $fileName }
            
            $filesToUpload += @{
                LocalFile = $localFile
                FileName = $fileName
                RelativePath = $relativePath
                Reason = "NEW"
            }
        }
        
        if ($filesToUpload.Count -eq 0) {
            $LogBox.AppendText("`nNo files to upload!`n")
            $StatusLabel.Text = "Nothing to upload"
            return
        }
        
        $LogBox.AppendText("$($filesToUpload.Count) files will be uploaded.`n`n")
        
        $threadCount = 5
        
        if ($filesToUpload.Count -gt 50) {
            $threadForm = New-Object System.Windows.Forms.Form
            $threadForm.Text = "Upload Settings"
            $threadForm.Size = New-Object System.Drawing.Size(400, 180)
            $threadForm.StartPosition = "CenterScreen"
            
            $lblThread = New-Object System.Windows.Forms.Label
            $lblThread.Location = New-Object System.Drawing.Point(20, 20)
            $lblThread.Size = New-Object System.Drawing.Size(350, 40)
            $lblThread.Text = "Number of parallel uploads (1-10):`nFewer threads recommended for uploads"
            $threadForm.Controls.Add($lblThread)
            
            $numThread = New-Object System.Windows.Forms.NumericUpDown
            $numThread.Location = New-Object System.Drawing.Point(20, 70)
            $numThread.Size = New-Object System.Drawing.Size(100, 25)
            $numThread.Minimum = 1
            $numThread.Maximum = 10
            $numThread.Value = 5
            $threadForm.Controls.Add($numThread)
            
            $btnThreadOK = New-Object System.Windows.Forms.Button
            $btnThreadOK.Location = New-Object System.Drawing.Point(150, 110)
            $btnThreadOK.Size = New-Object System.Drawing.Size(100, 30)
            $btnThreadOK.Text = "Start Upload"
            $btnThreadOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $threadForm.Controls.Add($btnThreadOK)
            
            $btnThreadCancel = New-Object System.Windows.Forms.Button
            $btnThreadCancel.Location = New-Object System.Drawing.Point(260, 110)
            $btnThreadCancel.Size = New-Object System.Drawing.Size(100, 30)
            $btnThreadCancel.Text = "Cancel"
            $btnThreadCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $threadForm.Controls.Add($btnThreadCancel)
            
            $result = $threadForm.ShowDialog()
            
            if ($result -eq [System.Windows.Forms.DialogResult]::Cancel) {
                $LogBox.AppendText("Upload cancelled by user.`n")
                return
            }
            
            $threadCount = $numThread.Value
        }
        
        # Create required folders first
        $allFolders = @()
        foreach ($fileInfo in $filesToUpload) {
            if (![string]::IsNullOrWhiteSpace($fileInfo.RelativePath)) {
                $parts = $fileInfo.RelativePath.Split('/')
                $currentPath = ""
                foreach ($part in $parts) {
                    if ($currentPath) {
                        $currentPath = "$currentPath/$part"
                    } else {
                        $currentPath = $part
                    }
                    if ($allFolders -notcontains $currentPath) {
                        $allFolders += $currentPath
                    }
                }
            }
        }
        
        $sortedFolders = $allFolders | Sort-Object { ($_ -split '/').Count }
        
        $LogBox.AppendText("Creating $($sortedFolders.Count) folders...`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        foreach ($folder in $sortedFolders) {
            $folderServerRelativeUrl = "$libraryServerRelativeUrl/$folder"
            
            try {
                $checkUrl = "$SiteUrl/_api/web/GetFolderByServerRelativeUrl('$folderServerRelativeUrl')"
                $checkRequest = [System.Net.WebRequest]::Create($checkUrl)
                $checkRequest.Credentials = $networkCred
                $checkRequest.Method = "GET"
                $checkRequest.Accept = "application/json;odata=verbose"
                $checkResponse = $checkRequest.GetResponse()
                $checkResponse.Close()
            } catch {
                try {
                    $createFolderUrl = "$SiteUrl/_api/web/folders"
                    $folderMetadata = @{
                        '__metadata' = @{ 'type' = 'SP.Folder' }
                        'ServerRelativeUrl' = $folderServerRelativeUrl
                    } | ConvertTo-Json
                    
                    $createRequest = [System.Net.WebRequest]::Create($createFolderUrl)
                    $createRequest.Credentials = $networkCred
                    $createRequest.Method = "POST"
                    $createRequest.Headers.Add("X-RequestDigest", $formDigestValue)
                    $createRequest.Accept = "application/json;odata=verbose"
                    $createRequest.ContentType = "application/json;odata=verbose"
                    
                    $bytes = [System.Text.Encoding]::UTF8.GetBytes($folderMetadata)
                    $createRequest.ContentLength = $bytes.Length
                    
                    $requestStream = $createRequest.GetRequestStream()
                    $requestStream.Write($bytes, 0, $bytes.Length)
                    $requestStream.Close()
                    
                    $createResponse = $createRequest.GetResponse()
                    $createResponse.Close()
                } catch {}
            }
        }
        
        $LogBox.AppendText("Using $threadCount parallel uploads`n")
        $LogBox.AppendText("Starting upload...`n`n")
        [System.Windows.Forms.Application]::DoEvents()
        
        $ProgressBar.Maximum = $filesToUpload.Count
        $ProgressBar.Value = 0
        
        $script:uploadedCount = 0
        $script:uploadFailedCount = 0
        
        $RunspacePool = [runspacefactory]::CreateRunspacePool(1, $threadCount)
        $RunspacePool.Open()
        $Jobs = New-Object System.Collections.ArrayList
        
        $uploadStartTime = Get-Date
        
        $uploadScript = {
            param($SiteUrl, $FileInfo, $Username, $Password, $FormDigest, $LibraryServerRelativeUrl)
            
            try {
                $securePass = ConvertTo-SecureString $Password -AsPlainText -Force
                $cred = New-Object System.Management.Automation.PSCredential($Username, $securePass)
                $networkCred = $cred.GetNetworkCredential()
                
                $fileName = $FileInfo.FileName
                $relativePath = $FileInfo.RelativePath
                
                if ($relativePath) {
                    $targetFolderUrl = "$LibraryServerRelativeUrl/$relativePath"
                } else {
                    $targetFolderUrl = $LibraryServerRelativeUrl
                }
                
                $safeFileName = $fileName.Replace("'", "''")
                $uploadUrl = "$SiteUrl/_api/web/GetFolderByServerRelativeUrl('$targetFolderUrl')/Files/add(url='$safeFileName',overwrite=true)"
                
                $fileContent = [System.IO.File]::ReadAllBytes($FileInfo.LocalFile.FullName)
                
                $uploadRequest = [System.Net.WebRequest]::Create($uploadUrl)
                $uploadRequest.Credentials = $networkCred
                $uploadRequest.Method = "POST"
                $uploadRequest.Headers.Add("X-RequestDigest", $FormDigest)
                $uploadRequest.Accept = "application/json;odata=verbose"
                $uploadRequest.ContentType = "application/octet-stream"
                $uploadRequest.ContentLength = $fileContent.Length
                $uploadRequest.Timeout = 300000
                
                $requestStream = $uploadRequest.GetRequestStream()
                $requestStream.Write($fileContent, 0, $fileContent.Length)
                $requestStream.Close()
                
                $uploadResponse = $uploadRequest.GetResponse()
                $uploadResponse.Close()
                
                return @{
                    Success = $true
                    FileName = $fileName
                }
                
            } catch {
                return @{
                    Success = $false
                    FileName = $FileInfo.FileName
                    Error = $_.Exception.Message
                }
            }
        }
        
        foreach ($fileInfo in $filesToUpload) {
            $PowerShell = [powershell]::Create()
            $PowerShell.RunspacePool = $RunspacePool
            
            [void]$PowerShell.AddScript($uploadScript)
            [void]$PowerShell.AddArgument($SiteUrl)
            [void]$PowerShell.AddArgument($fileInfo)
            [void]$PowerShell.AddArgument($Username)
            [void]$PowerShell.AddArgument($Password)
            [void]$PowerShell.AddArgument($formDigestValue)
            [void]$PowerShell.AddArgument($libraryServerRelativeUrl)
            
            $JobObj = [PSCustomObject]@{
                Pipe = $PowerShell
                Result = $PowerShell.BeginInvoke()
            }
            
            [void]$Jobs.Add($JobObj)
        }
        
        $lastUpdate = Get-Date
        
        while ($Jobs.Count -gt 0) {
            $finished = @()
            
            for ($i = 0; $i -lt $Jobs.Count; $i++) {
                if ($Jobs[$i].Result.IsCompleted) {
                    $result = $Jobs[$i].Pipe.EndInvoke($Jobs[$i].Result)
                    $Jobs[$i].Pipe.Dispose()
                    
                    if ($result.Success) {
                        $script:uploadedCount++
                    } else {
                        $script:uploadFailedCount++
                    }
                    
                    $finished += $i
                }
            }
            
            for ($i = $finished.Count - 1; $i -ge 0; $i--) {
                $Jobs.RemoveAt($finished[$i])
            }
            
            if (((Get-Date) - $lastUpdate).TotalSeconds -gt 1) {
                $completedJobs = $script:uploadedCount + $script:uploadFailedCount
                $ProgressBar.Value = $completedJobs
                
                $elapsed = (Get-Date) - $uploadStartTime
                if ($completedJobs -gt 0) {
                    $avgTimePerFile = $elapsed.TotalSeconds / $completedJobs
                    $remaining = ($filesToUpload.Count - $completedJobs) * $avgTimePerFile
                    
                    $speed = $completedJobs / $elapsed.TotalSeconds
                    
                    $StatusLabel.Text = "Uploaded: $($script:uploadedCount) | Failed: $($script:uploadFailedCount) | Speed: $([math]::Round($speed, 1)) files/sec | ~$([math]::Round($remaining/60)) min left"
                }
                
                if ($completedJobs % 25 -eq 0) {
                    $LogBox.AppendText("Progress: $completedJobs / $($filesToUpload.Count) files`n")
                    $LogBox.SelectionStart = $LogBox.Text.Length
                    $LogBox.ScrollToCaret()
                }
                
                [System.Windows.Forms.Application]::DoEvents()
                $lastUpdate = Get-Date
            }
            
            Start-Sleep -Milliseconds 100
        }
        
        $RunspacePool.Close()
        $RunspacePool.Dispose()
        
        $uploadTime = (Get-Date) - $uploadStartTime
        $avgSpeed = if ($uploadTime.TotalSeconds -gt 0) { $filesToUpload.Count / $uploadTime.TotalSeconds } else { 0 }
        
        $LogBox.AppendText("`n========================================`n")
        $LogBox.AppendText("Upload Complete!`n")
        $LogBox.AppendText("Uploaded: $($script:uploadedCount)`n")
        $LogBox.AppendText("Failed: $($script:uploadFailedCount)`n")
        $LogBox.AppendText("Time: $([math]::Round($uploadTime.TotalMinutes, 1)) min`n")
        $LogBox.AppendText("Speed: $([math]::Round($avgSpeed, 1)) files/sec`n")
        $LogBox.AppendText("========================================`n")
        
        $StatusLabel.Text = "Complete! $($script:uploadedCount) files uploaded"
        
        [System.Windows.Forms.MessageBox]::Show(
            "Upload completed!`n`nUploaded: $($script:uploadedCount)`nFailed: $($script:uploadFailedCount)`nTime: $([math]::Round($uploadTime.TotalMinutes, 1)) min",
            "Upload Complete",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
        
    } catch {
        $LogBox.AppendText("`n[ERROR] $($_.Exception.Message)`n")
        $StatusLabel.Text = "Error occurred"
        [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

# Two-way smart sync
# Validation function
function Validate-Inputs {
    if ([string]::IsNullOrWhiteSpace($txtSite.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Please enter SharePoint site URL", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    
    if ([string]::IsNullOrWhiteSpace($txtLibrary.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Please enter library name", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    
    if ([string]::IsNullOrWhiteSpace($txtLocal.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Please select local folder", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    
    if ([string]::IsNullOrWhiteSpace($txtUsername.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Please enter username", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    
    if ([string]::IsNullOrWhiteSpace($txtPassword.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Please enter password", "Validation", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    
    return $true
}

# Enable TLS 1.2
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# Create main form
$form = New-Object System.Windows.Forms.Form
$form.Text = "SharePoint Smart Sync Tool"
$form.Size = New-Object System.Drawing.Size(700, 720)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.MinimizeBox = $true

# Title Label
$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Location = New-Object System.Drawing.Point(20, 15)
$lblTitle.Size = New-Object System.Drawing.Size(660, 30)
$lblTitle.Text = "SharePoint Smart Sync Tool"
$lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$form.Controls.Add($lblTitle)

# Site URL Label
$lblSite = New-Object System.Windows.Forms.Label
$lblSite.Location = New-Object System.Drawing.Point(20, 55)
$lblSite.Size = New-Object System.Drawing.Size(400, 20)
$lblSite.Text = "SharePoint Site URL:"
$form.Controls.Add($lblSite)

# Site URL TextBox
$txtSite = New-Object System.Windows.Forms.TextBox
$txtSite.Location = New-Object System.Drawing.Point(20, 78)
$txtSite.Size = New-Object System.Drawing.Size(640, 25)
$txtSite.Text = "https://www.sharepoint.com"
$form.Controls.Add($txtSite)

# Library Name Label
$lblLibrary = New-Object System.Windows.Forms.Label
$lblLibrary.Location = New-Object System.Drawing.Point(20, 110)
$lblLibrary.Size = New-Object System.Drawing.Size(400, 20)
$lblLibrary.Text = "Library Name:"
$form.Controls.Add($lblLibrary)

# Library Name TextBox
$txtLibrary = New-Object System.Windows.Forms.TextBox
$txtLibrary.Location = New-Object System.Drawing.Point(20, 133)
$txtLibrary.Size = New-Object System.Drawing.Size(640, 25)
$txtLibrary.Text = "Shared Documents"
$form.Controls.Add($txtLibrary)

# Local Folder Label
$lblLocal = New-Object System.Windows.Forms.Label
$lblLocal.Location = New-Object System.Drawing.Point(20, 165)
$lblLocal.Size = New-Object System.Drawing.Size(200, 20)
$lblLocal.Text = "Local Folder:"
$form.Controls.Add($lblLocal)

# Local Folder TextBox
$txtLocal = New-Object System.Windows.Forms.TextBox
$txtLocal.Location = New-Object System.Drawing.Point(20, 188)
$txtLocal.Size = New-Object System.Drawing.Size(550, 25)
$txtLocal.Text = "C:\SharePointSync"
$form.Controls.Add($txtLocal)

# Browse Button
$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Location = New-Object System.Drawing.Point(580, 186)
$btnBrowse.Size = New-Object System.Drawing.Size(80, 27)
$btnBrowse.Text = "Browse..."
$btnBrowse.Add_Click({
    $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderBrowser.Description = "Select local folder"
    $folderBrowser.RootFolder = "MyComputer"
    
    if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtLocal.Text = $folderBrowser.SelectedPath
    }
})
$form.Controls.Add($btnBrowse)

# Select Folders Button
$btnSelectFolders = New-Object System.Windows.Forms.Button
$btnSelectFolders.Location = New-Object System.Drawing.Point(20, 223)
$btnSelectFolders.Size = New-Object System.Drawing.Size(640, 35)
$btnSelectFolders.Text = "Select Folders to Sync..."
$btnSelectFolders.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$btnSelectFolders.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
$btnSelectFolders.FlatStyle = "Flat"
$btnSelectFolders.Enabled = $false
$btnSelectFolders.Add_Click({
    if (-not (Validate-Inputs)) { return }
    
    $result = Show-FolderSelectionDialog -SiteUrl $txtSite.Text -LibraryName $txtLibrary.Text -Username $txtUsername.Text -Password $txtPassword.Text
    
    if ($result) {
        if ($script:SyncAllFolders) {
            $lblFolderInfo.Text = "Mode: Sync entire library"
            $lblFolderInfo.ForeColor = [System.Drawing.Color]::Green
        } else {
            $lblFolderInfo.Text = "Mode: Sync $($script:SelectedFolders.Count) selected folder(s)"
            $lblFolderInfo.ForeColor = [System.Drawing.Color]::Blue
        }
    }
})
$form.Controls.Add($btnSelectFolders)

# Folder selection info label
$lblFolderInfo = New-Object System.Windows.Forms.Label
$lblFolderInfo.Location = New-Object System.Drawing.Point(20, 263)
$lblFolderInfo.Size = New-Object System.Drawing.Size(640, 20)
$lblFolderInfo.Text = "Mode: Sync entire library (default)"
$lblFolderInfo.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
$lblFolderInfo.ForeColor = [System.Drawing.Color]::Gray
$form.Controls.Add($lblFolderInfo)

# Credentials GroupBox
$grpCredentials = New-Object System.Windows.Forms.GroupBox
$grpCredentials.Location = New-Object System.Drawing.Point(20, 290)
$grpCredentials.Size = New-Object System.Drawing.Size(640, 100)
$grpCredentials.Text = "SharePoint Credentials (Required)"
$form.Controls.Add($grpCredentials)

# Username Label
$lblUsername = New-Object System.Windows.Forms.Label
$lblUsername.Location = New-Object System.Drawing.Point(15, 30)
$lblUsername.Size = New-Object System.Drawing.Size(100, 20)
$lblUsername.Text = "Username:"
$grpCredentials.Controls.Add($lblUsername)

# Username TextBox
$txtUsername = New-Object System.Windows.Forms.TextBox
$txtUsername.Location = New-Object System.Drawing.Point(120, 27)
$txtUsername.Size = New-Object System.Drawing.Size(500, 25)
$grpCredentials.Controls.Add($txtUsername)

# Username hint
$lblUsernameHint = New-Object System.Windows.Forms.Label
$lblUsernameHint.Location = New-Object System.Drawing.Point(120, 52)
$lblUsernameHint.Size = New-Object System.Drawing.Size(500, 15)
$lblUsernameHint.Text = "Format: Domain\username or username@domain.com"
$lblUsernameHint.Font = New-Object System.Drawing.Font("Segoe UI", 7, [System.Drawing.FontStyle]::Italic)
$lblUsernameHint.ForeColor = [System.Drawing.Color]::Gray
$grpCredentials.Controls.Add($lblUsernameHint)

# Password Label
$lblPassword = New-Object System.Windows.Forms.Label
$lblPassword.Location = New-Object System.Drawing.Point(15, 70)
$lblPassword.Size = New-Object System.Drawing.Size(100, 20)
$lblPassword.Text = "Password:"
$grpCredentials.Controls.Add($lblPassword)

# Password TextBox
$txtPassword = New-Object System.Windows.Forms.TextBox
$txtPassword.Location = New-Object System.Drawing.Point(120, 67)
$txtPassword.Size = New-Object System.Drawing.Size(500, 25)
$txtPassword.PasswordChar = '*'
$txtPassword.UseSystemPasswordChar = $true
$txtPassword.Add_TextChanged({
    # Enable buttons only if both username and password are filled
    $hasCredentials = ![string]::IsNullOrWhiteSpace($txtUsername.Text) -and ![string]::IsNullOrWhiteSpace($txtPassword.Text)
    $btnDownload.Enabled = $hasCredentials
    $btnUpload.Enabled = $hasCredentials
    $btnSelectFolders.Enabled = $hasCredentials
})
$grpCredentials.Controls.Add($txtPassword)

# Also add to username textbox
$txtUsername.Add_TextChanged({
    $hasCredentials = ![string]::IsNullOrWhiteSpace($txtUsername.Text) -and ![string]::IsNullOrWhiteSpace($txtPassword.Text)
    $btnDownload.Enabled = $hasCredentials
    $btnUpload.Enabled = $hasCredentials
    $btnSelectFolders.Enabled = $hasCredentials
})

# Action Buttons Panel
$panelButtons = New-Object System.Windows.Forms.Panel
$panelButtons.Location = New-Object System.Drawing.Point(20, 405)
$panelButtons.Size = New-Object System.Drawing.Size(640, 45)
$form.Controls.Add($panelButtons)

# Download Button
$btnDownload = New-Object System.Windows.Forms.Button
$btnDownload.Location = New-Object System.Drawing.Point(0, 0)
$btnDownload.Size = New-Object System.Drawing.Size(200, 40)
$btnDownload.Text = "Sync SP to PC"
$btnDownload.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnDownload.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btnDownload.ForeColor = [System.Drawing.Color]::White
$btnDownload.FlatStyle = "Flat"
$btnDownload.Enabled = $false
$btnDownload.Add_Click({
    if (-not (Validate-Inputs)) { return }
    
    $btnDownload.Enabled = $false
    $btnUpload.Enabled = $false
    $logBox.Clear()
    $progressBar.Value = 0
    
    Start-SmartDownload -SiteUrl $txtSite.Text -LibraryName $txtLibrary.Text -LocalPath $txtLocal.Text -Username $txtUsername.Text -Password $txtPassword.Text -LogBox $logBox -ProgressBar $progressBar -StatusLabel $lblStatus
    
    $btnDownload.Enabled = $true
    $btnUpload.Enabled = $true
})
$panelButtons.Controls.Add($btnDownload)

# Upload Button
$btnUpload = New-Object System.Windows.Forms.Button
$btnUpload.Location = New-Object System.Drawing.Point(220, 0)
$btnUpload.Size = New-Object System.Drawing.Size(200, 40)
$btnUpload.Text = "Sync PC to SP"
$btnUpload.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnUpload.BackColor = [System.Drawing.Color]::FromArgb(16, 124, 16)
$btnUpload.ForeColor = [System.Drawing.Color]::White
$btnUpload.FlatStyle = "Flat"
$btnUpload.Enabled = $false
$btnUpload.Add_Click({
    if (-not (Validate-Inputs)) { return }
    
    $btnDownload.Enabled = $false
    $btnUpload.Enabled = $false
    $logBox.Clear()
    $progressBar.Value = 0
    
    Start-SmartUpload -SiteUrl $txtSite.Text -LibraryName $txtLibrary.Text -LocalPath $txtLocal.Text -Username $txtUsername.Text -Password $txtPassword.Text -LogBox $logBox -ProgressBar $progressBar -StatusLabel $lblStatus
    
    $btnDownload.Enabled = $true
    $btnUpload.Enabled = $true
})
$panelButtons.Controls.Add($btnUpload)


# Progress Bar
$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(20, 460)
$progressBar.Size = New-Object System.Drawing.Size(640, 25)
$progressBar.Style = "Continuous"
$form.Controls.Add($progressBar)

# Status Label
$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Location = New-Object System.Drawing.Point(20, 490)
$lblStatus.Size = New-Object System.Drawing.Size(640, 20)
$lblStatus.Text = "Ready"
$lblStatus.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)
$form.Controls.Add($lblStatus)

# Log Box
$logBox = New-Object System.Windows.Forms.RichTextBox
$logBox.Location = New-Object System.Drawing.Point(20, 515)
$logBox.Size = New-Object System.Drawing.Size(640, 150)
$logBox.Font = New-Object System.Drawing.Font("Consolas", 9)
$logBox.ReadOnly = $true
$logBox.BackColor = [System.Drawing.Color]::Black
$logBox.ForeColor = [System.Drawing.Color]::Lime
$form.Controls.Add($logBox)

# Show form
$form.Add_Shown({
    $form.Activate()
    $txtUsername.Focus()
})

[void]$form.ShowDialog()