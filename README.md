# DownloadLibrary.ps1 Documentation

## Overview
The `DownloadLibrary.ps1` PowerShell script is designed to facilitate the download of libraries and resources from specified sources easily and efficiently.

## Features
- **Download Multiple Libraries**: Allows downloading of various libraries in one go.
- **Custom Download Locations**: Users can specify where to store the downloaded libraries.
- **Logging**: Maintains a log of all downloads for tracking purposes.
- **Error Handling**: Robust error handling to manage download failures gracefully.

## Installation
1. **Prerequisites**: Ensure you have PowerShell 5.1 or later installed on your system.
2. **Download the Script**: You can clone the repository or download the `DownloadLibrary.ps1` file directly.
3. **Run the Script**: Open PowerShell and navigate to the directory where the script is located, then run:
   ```powershell
   .\DownloadLibrary.ps1
   ```

## Usage
To use the script, invoke it with the following syntax:
```powershell
.
DownloadLibrary.ps1 -Libraries "Library1,Library2" -Destination "C:\Libraries"
```

## Examples
1. **Download Specific Libraries**:
   ```powershell
   .\DownloadLibrary.ps1 -Libraries "LibraryA,LibraryB" -Destination "C:\MyLibraries"
   ```

2. **Set Custom Log File**:
   ```powershell
   .\DownloadLibrary.ps1 -Libraries "LibraryC" -Destination "C:\MyLibraries" -LogFile "C:\MyLibraries\download.log"
   ```

## Troubleshooting
- If you encounter issues, check the log file specified in the parameters. Look for error messages and stack traces that can provide hints on what went wrong.
- Ensure that your internet connection is stable and try again.

## Security Information
- Always review scripts before running them, especially those downloaded from the internet.
- Ensure your PowerShell execution policy allows running scripts:  
   ```powershell
   Set-ExecutionPolicy RemoteSigned
   ```
- It is recommended to run scripts in a controlled environment, especially on production servers.

## Contributing
We welcome contributions to improve this documentation or the script itself. Please feel free to submit issues or pull requests!