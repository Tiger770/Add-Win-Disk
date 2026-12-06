# Add-Win-Disk

A Windows PowerShell GUI utility for remotely provisioning newly attached disks.

Add-Win-Disk simplifies the process of bringing a new disk online, initializing it, creating a partition, assigning a drive letter, and formatting it with NTFS on a remote Windows server.

Originally developed for TechOps Server Operations at Jack Henry & Associates.

---

## ⚠ Warning

This utility performs potentially destructive disk operations, including:

- Bringing disks online
- Initializing disks
- Creating partitions
- Formatting volumes

Only use this tool against newly attached or otherwise expendable disks. Always verify the selected disk before proceeding. Improper use may result in permanent data loss.

---

## Features

- Windows Forms GUI
- Remote disk provisioning via PowerShell Remoting
- Discovery of offline disks
- Detection of RAW disks
- GPT and MBR partition style support
- Automatic partition creation using maximum available disk space
- Automatic drive letter assignment
- NTFS volume formatting
- Configurable allocation unit sizes:
  - 1K
  - 2K
  - 4K
  - 8K
  - 16K
  - 32K
  - 64K
- Credential prompt for remote administration
- Real-time progress and status updates
- Validation of:
  - Disk selection
  - Drive letter availability
  - Required user inputs

---

## Requirements

### Operating System

Supported on systems that provide the Microsoft Storage PowerShell cmdlets, including:

- Windows Server 2012 R2 or newer
- Windows 10
- Windows 11

### PowerShell

- Windows PowerShell 5.1

### Remote Host Requirements

The target system must:

- Be reachable by DNS name
- Allow PowerShell Remoting (WinRM)
- Permit administrative access using supplied credentials
- Have the Storage module available

### Required Cmdlets

The script utilizes the following built-in PowerShell cmdlets:

```powershell
Get-Disk
Set-Disk
Initialize-Disk
New-Partition
Get-Volume
Format-Volume
```

No additional PowerShell modules are required.

---

## How It Works

The provisioning workflow follows these steps:

1. Connect to a remote server
2. Enumerate available disks
3. Identify:
   - Offline disks
   - RAW disks
4. Validate user selections
5. Online the selected disk (if necessary)
6. Initialize the disk using GPT or MBR
7. Create a partition using all available space
8. Assign the specified drive letter
9. Format the volume as NTFS
10. Restore services temporarily modified during provisioning

---

## Usage

### Launch the Script

```powershell
.\Add-Win-Disk.ps1
```

The Add-Win-Disk GUI will open.

---

### Step 1: Enter a Server Name

Enter the fully qualified domain name (FQDN) of the target server.

Example:

```text
server01.contoso.com
```

Click:

```text
Get Offline Disks
```

---

### Step 2: Authenticate

When prompted, provide credentials with local administrative privileges on the target server.

---

### Step 3: Review Available Disks

The script will display detected disks similar to:

```text
Number Details               Status   SizeGB PartitionStyle
------ -------               ------   ------ --------------
2      Virtual Disk          Offline  100    RAW
3      Virtual Disk          Offline  500    RAW
```

---

### Step 4: Select Provisioning Options

Provide:

| Field | Example |
|---------|---------|
| Disk Number | 2 |
| Drive Letter | F |
| Partition Style | GPT |
| Allocation Unit | 64K |

---

### Step 5: Provision the Disk

Click:

```text
Provision Disk
```

The script will automatically:

- Online the disk
- Initialize it
- Create a partition
- Assign the drive letter
- Format it as NTFS

Progress is displayed in the output pane.

---

## Example

A new 500 GB virtual disk is attached to:

```text
sql01.contoso.com
```

The disk appears as:

```text
Disk 3
Offline
RAW
```

Provisioning parameters:

```text
Disk Number:      3
Drive Letter:     G
Partition Style:  GPT
Allocation Unit:  64K
```

Result:

```text
Disk Online
GPT Initialized
Partition Created
G: Assigned
Formatted NTFS (64K)
```

---

## Safety Checks

The script performs several validations before storage operations begin.

### Required Field Validation

The following values must be supplied:

- Disk Number
- Drive Letter
- Partition Style
- Allocation Unit Size

### Disk Verification

The specified disk number must exist within the discovered list of eligible disks.

### Drive Letter Validation

The selected drive letter cannot already exist on the target server.

### Remote Connectivity Verification

Errors related to:

- WinRM
- Authentication
- Disk discovery
- Volume enumeration

are reported through the GUI.

---

## Known Limitations

Current limitations include:

- NTFS only
- Single partition per disk
- Uses maximum available disk space
- No ReFS support
- No command-line interface
- No PowerShell module implementation
- No `-WhatIf` support
- No confirmation dialog before formatting
- Requires PowerShell Remoting
- Windows-only GUI implementation

---

## Security Considerations

Before provisioning a disk:

1. Verify the server name.
2. Verify the disk number.
3. Verify the desired drive letter.
4. Confirm the selected disk contains no required data.
5. Use least-privilege administrative credentials whenever possible.

Storage operations are inherently destructive and should be performed carefully.

---

## Version History

### a1.0

- Initial development
- Local execution only
- No validation checks

### a2.0

- GUI implementation
- Offline disk discovery
- Error handling functions added
- Disk provisioning functionality added

### a3.0

- Input validation checks added
- Assignment validation added
- Improved error messages

### a4.0

- RAW disk detection added
- Online-disk conditional logic implemented

---

## Author

**James May**

TechOps Server Operations  
Jack Henry & Associates

---

## License

Licensed under the GNU General Public License v3.0 (GPL-3.0).

See the LICENSE file for details.
