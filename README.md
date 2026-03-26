# DownloadLibrary.ps1

## Description
`DownloadLibrary.ps1` is a PowerShell script designed to facilitate the download of libraries from SharePoint. This utility simplifies the process of retrieving files and folders from a designated SharePoint library.

## Features
- Download entire libraries or specific files.
- Supports authentication with SharePoint Online.
- Configurable download path for storing files.
- Logs progress and errors during the download process.

## Requirements
- PowerShell 5.1 or later.
- SharePoint Online Management Shell installed.
- The following permissions in SharePoint:
  - Read and Write access to the target library.

## Usage Instructions
1. Ensure that you have the necessary permissions and the SharePoint Online Management Shell installed.
2. Open PowerShell and navigate to the directory containing the `DownloadLibrary.ps1` script.
3. Execute the script with the appropriate parameters.

```powershell
.\DownloadLibrary.ps1 -SiteUrl "<Your SharePoint Site URL>" -LibraryName "<Your Library Name>" -DestinationPath "<Local Path>"
```

## Examples
### Download an Entire Library
```powershell
.\