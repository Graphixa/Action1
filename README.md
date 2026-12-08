# Action1 Scripts Library

A library of PowerShell scripts for deploying and configuring Windows endpoints with [Action1](https://www.action1.com/). Each folder under `Scripts/` groups scripts by the job they do. Upload a script to the Action1 Script Library, then add any parameters that script expects before you run it.

## Action1 parameters

Some scripts read values from the Action1 web console instead of hard-coding them. In the script it might look something like this:

```powershell
$AppName = ${App Name}
```

That line is from `Install-AppViaChocolatey-Single.ps1`.

> [!NOTE]
> `${App Name}` is not a normal PowerShell variable. Action1 replaces it with the value from the Script Library before the script runs. The text inside the braces is the parameter name, including spaces, and it has to match the name you create in the Action1 Script library console.

**Add those parameters when you create or edit the script:**

1. Open **Configuration | Script Library** and add or edit the script.
2. On the **Script** step, open **Parameters** and choose **Add parameter**.
3. Set the name to the exact text inside `${ }`, then set a default value and a type (`String`, `Int`, `Float`, or `DateTimeString`).
4. You can keep the default or override it later when you run the script or attach it to an automation.

Parameter names, types, and the `${param name}` syntax are covered in Action1’s guide to [adding and editing scripts](https://www.action1.com/documentation/add-edit-delete-scripts/). Scripts that list no parameters below can be uploaded as they are.

> [!WARNING]
> Scripts run as Local System on Windows. They should not expect a signed-in user, a GUI prompt, or domain-user access to network shares. See [Using Scripts](https://www.action1.com/documentation/using-scripts/) for what that account can and cannot do.

## Application Management

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Activate-MSOffice.ps1](Scripts/Application%20Management/Activate-MSOffice.ps1) | Activates an installed copy of Microsoft Office with OSPP.VBS. | `${Office Product Key}` |
| [Install-AppViaChocolatey-Single.ps1](Scripts/Application%20Management/Install-AppViaChocolatey-Single.ps1) | Installs one Chocolatey package, and installs Chocolatey first if it is missing. | `${App Name}` |
| [Install-AppsViaChocolatey-Manifest.ps1](Scripts/Application%20Management/Install-AppsViaChocolatey-Manifest.ps1) | Installs every package listed in a Chocolatey manifest file. | `${App Manifest}` |
| [Install-ChocolateyPackageManager.ps1](Scripts/Application%20Management/Install-ChocolateyPackageManager.ps1) | Installs the Chocolatey package manager. | None |
| [Install-GoogleFonts.ps1](Scripts/Application%20Management/Install-GoogleFonts.ps1) | Downloads and installs a comma-separated list of Google Fonts. | `${Font List}`, `${API Key}` |
| [Install-GoogleMDM.ps1](Scripts/Application%20Management/Install-GoogleMDM.ps1) | Installs Chrome Remote Desktop Host, Google Credential Provider for Windows, and Google Drive. | `${Enrollment Token}`, `${Domains Allowed To Login}` |
| [Install-IdleLogoff.ps1](Scripts/Application%20Management/Install-IdleLogoff.ps1) | Installs Lithnet Idle Logoff and sets a 9-hour idle timeout with a warning. | None |
| [Install-Missive.ps1](Scripts/Application%20Management/Install-Missive.ps1) | Installs Missive if it is missing, creates shortcuts for all users, and removes the installer. | None |
| [Install-MSOffice.ps1](Scripts/Application%20Management/Install-MSOffice.ps1) | Installs Microsoft Office with the Office Deployment Tool. Setup continues in the background after the script exits so Action1 does not time out. Leave Excluded Apps empty to install the full suite. | `${Product Key}`, `${Product ID}`, `${Company Name}`, `${Excluded Apps}` |
| [Install-VMWareTools.ps1](Scripts/Application%20Management/Install-VMWareTools.ps1) | Downloads and installs the latest VMware Tools for Windows. | None |
| [Install-WingetApp.ps1](Scripts/Application%20Management/Install-WingetApp.ps1) | Installs one application by Winget package ID. Leave Version blank to install the latest. | `${App ID}`, `${Version}` |

## Printer Management

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Get-PrinterInventoryReport.ps1](Scripts/Printer%20Management/Get-PrinterInventoryReport.ps1) | Prints a report of installed printers, including IP address, port, driver, and status. | `${Include Offline}` |
| [Install-PrinterDriver.ps1](Scripts/Printer%20Management/Install-PrinterDriver.ps1) | Installs a printer on a TCP/IP port using a driver package downloaded from a URL. Driver Files Hash is an optional SHA256 check. | `${IP Address}`, `${Printer Name}`, `${Driver Files URL}`, `${Driver Files Hash}` |
| [Remove-Printer.ps1](Scripts/Printer%20Management/Remove-Printer.ps1) | Removes a printer and its port. Set Remove Driver to `true` to delete the driver when no other printer uses it. | `${Printer Name}`, `${Remove Driver}` |

## System Configuration

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Import-Tasks.ps1](Scripts/System%20Configuration/Import-Tasks.ps1) | Imports one or more scheduled-task XML files from a comma-separated list of URLs or local paths. | `${Import Task Path}` |
| [Set-ComputerName.ps1](Scripts/System%20Configuration/Set-ComputerName.ps1) | Names the computer from a prefix, the hardware type (`WS`, `NB`, or `VM`), and the serial number. The name is kept within 15 characters for NetBIOS. | `${Computer Name Prefix}` |
| [Set-DeploymentRegistrySettings.ps1](Scripts/System%20Configuration/Set-DeploymentRegistrySettings.ps1) | Turns off OneDrive, Copilot, Meet Now, taskbar widgets, News and Interests, personalized ads, and Start menu suggestions, then restarts Explorer. | None |
| [Set-RegistrySettings.ps1](Scripts/System%20Configuration/Set-RegistrySettings.ps1) | Creates, updates, or deletes one registry value. Registry Action is `add` or `remove`. | `${Registry Action}`, `${Registry Path}`, `${Registry Key}`, `${Type}`, `${Value}` |

## User and Group Management

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Add-TaskToElevateUsersOnLogon.ps1](Scripts/User%20and%20Group%20Management/Add-TaskToElevateUsersOnLogon.ps1) | Creates or removes a logon task that adds the listed users to the local Administrators group. Task Action is `Add` or `Remove`. | `${User List}`, `${Task Action}` |
| [Invoke-CommandAsLocalUser.ps1](Scripts/User%20and%20Group%20Management/Invoke-CommandAsLocalUser.ps1) | Creates or repairs a local admin that cannot sign in, then runs Command as that user. Leave Command empty to only repair the account. The command is passed to cmd.exe. | `${User Name}`, `${Password}`, `${Command}` |
| [Remove-InactiveUserProfilesDeleteFiles.ps1](Scripts/User%20and%20Group%20Management/Remove-InactiveUserProfilesDeleteFiles.ps1) | Removes local profiles that have been inactive for the given number of days (7–365). Can also delete the profile folders. | `${Days of inactivity}`, `${Remove stale profiles without sign in date}`, `${Exclude usernames or SIDs}`, `${Delete User Folders and Files}` |
| [Set-LocalGroupsForUsers.ps1](Scripts/User%20and%20Group%20Management/Set-LocalGroupsForUsers.ps1) | Sets each listed user's local group membership to the groups you name. Users are added to those groups and removed from any other local group. | `${User List}`, `${Group Memberships}` |
| [Set-PasswordsNeverExpire.ps1](Scripts/User%20and%20Group%20Management/Set-PasswordsNeverExpire.ps1) | Sets **Password never expires** on local accounts, and skips Administrator, DefaultAccount, and Guest. | None |

## Utilities

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Get-Action1Log.ps1](Scripts/Utilities/Get-Action1Log.ps1) | Reads the Action1 log on the endpoint and prints it in the console. Leave Log File Path empty to use `$env:SystemDrive\LST\Action1.log`. | `${Log File Path}` |
| [Play-Notification.ps1](Scripts/Utilities/Play-Notification.ps1) | Downloads a WAV file and plays it. Meant to be called from other scripts when a job finishes. | None |

## Windows Customization

| Script | Description | Action1 parameters |
| --- | --- | --- |
| [Block-MSEdge.ps1](Scripts/Windows%20Customization/Block-MSEdge.ps1) | Adds or replaces inbound and outbound firewall rules for Microsoft Edge. Action is `Allow` or `Block`. | `${Action}` |
| [Pin-FoldersToQuickAccess.ps1](Scripts/Windows%20Customization/Pin-FoldersToQuickAccess.ps1) | Pins user folders, Google Drive, and shared drives to Quick Access for existing and new profiles. Pin My Drive is `1` or `0`. | `${Pin My Drive}`, `${Shared Drives To Pin}`, `${User Folders To Pin}` |
| [Remove-Bloatware.ps1](Scripts/Windows%20Customization/Remove-Bloatware.ps1) | Removes built-in AppX packages, including provisioned copies, on Windows 10 and 11. | None |
| [Set-Branding.ps1](Scripts/Windows%20Customization/Set-Branding.ps1) | Sets the desktop wallpaper and lock screen from a local path, a share, or a URL. | `${Wallpaper Path}`, `${Lockscreen Path}` |
| [Set-DefaultAppAssociations.ps1](Scripts/Windows%20Customization/Set-DefaultAppAssociations.ps1) | Applies a default app associations XML file with DISM. | `${XML File Path}` |
| [Set-StartMenuLayout.ps1](Scripts/Windows%20Customization/Set-StartMenuLayout.ps1) | Copies a `Start2.bin` layout into the default Start menu experience folder. | `${Start Menu BIN File}` |
| [Set-TaskbarLayout.ps1](Scripts/Windows%20Customization/Set-TaskbarLayout.ps1) | Downloads and applies the taskbar layout in `Configurations/TaskbarLayout.xml`. | None |

## Other files

`Configurations/` holds examples you can copy and adapt, such as a taskbar layout, a Start menu layout, default app associations, and package manifests. Point the matching script at your own copy.

`Tasks/` holds example scheduled-task XML. Host a file like these (on GitHub, a file share, or another direct link) and pass that path to the script that applies it, such as `Import-Tasks.ps1`.
