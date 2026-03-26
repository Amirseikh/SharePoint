# SharePoint Smart Sync Tool

# This PowerShell script allows for downloading and uploading files to and from SharePoint

# Function to download a file from SharePoint
function Download-FileFromSharePoint {
    param (
        [string]$siteUrl,
        [string]$fileUrl,
        [string]$localPath
    )
    # Connect to SharePoint
    Connect-PnPOnline -Url $siteUrl -UseWebLogin
    # Download the file
    Get-PnPFile -Url $fileUrl -Path $localPath -FileName (Split-Path -Leaf $fileUrl) -AsFile
}

# Function to upload a file to SharePoint
function Upload-FileToSharePoint {
    param (
        [string]$siteUrl,
        [string]$localPath,
        [string]$libraryName
    )
    # Connect to SharePoint
    Connect-PnPOnline -Url $siteUrl -UseWebLogin
    # Upload the file
    Add-PnPFile -Path $localPath -Folder $libraryName
}

# Example usage:
# Download-FileFromSharePoint -siteUrl "https://example.sharepoint.com/sites/yoursite" -fileUrl "/sites/yoursite/Shared Documents/example.txt" -localPath "C:\DownloadedFiles"
# Upload-FileToSharePoint -siteUrl "https://example.sharepoint.com/sites/yoursite" -localPath "C:\FilesToUpload\example.txt" -libraryName "Shared Documents"
