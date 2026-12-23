# Windows RDP Activity Auditor & Automated Excel Reporting Tool

**A PowerShell-based Windows Remote Desktop Protocol (RDP) monitoring and auditing tool that collects Windows Event Logs, identifies remote connection sources, tracks authentication activity, and generates a detailed Excel security report automatically.**

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue?logo=powershell)
![Platform](https://img.shields.io/badge/Platform-Windows-blue?logo=windows)
![Security](https://img.shields.io/badge/Focus-RDP%20Security-red)
![Reporting](https://img.shields.io/badge/Reporting-Excel-green?logo=microsoftexcel)
![Automation](https://img.shields.io/badge/Automation-PowerShell-purple)

---

## 📌 Overview

Remote Desktop Protocol (RDP) is one of the most commonly used technologies for remotely accessing and administering Windows computers and servers.

System administrators rely on RDP for routine maintenance, troubleshooting, infrastructure management, and remote support.

However, RDP is also a common target for unauthorized access attempts, credential attacks, suspicious login activity, and potential lateral movement within enterprise networks.

When investigating unusual activity on a Windows server, simply checking whether someone logged in is not always sufficient.

Administrators may need to understand:

- Who accessed the server?
- When did the connection occur?
- Which computer initiated the connection?
- What was the source IP address?
- Was the authentication successful or unsuccessful?
- Was the RDP session disconnected or reconnected?
- When did the user log off?
- Which account was involved?
- What authentication details were recorded?
- How many connection events originated from a particular source?

Windows already records much of this information in its Event Logs. However, manually reviewing multiple event channels and correlating individual events can be time-consuming.

**Windows RDP Activity Auditor** automates this investigation process using PowerShell.

The script collects relevant Windows Event Logs, extracts detailed event information, correlates available source computer and network information, organizes the results, and exports everything into a professionally formatted Excel workbook.

The generated report is automatically saved to the current user's Desktop and opened after completion.

The objective is simple:

**Turn raw Windows RDP Event Logs into an organized, readable, and investigation-friendly security report.**

---

## 🎯 Project Objectives

This project was developed to simplify RDP monitoring and Windows server access investigations.

Its primary objectives are:

1. Automate the collection of RDP-related Windows Event Logs.
2. Track successful and unsuccessful authentication activity.
3. Identify remote connection source IP addresses.
4. Resolve source IP addresses into computer names using reverse DNS where possible.
5. Retrieve available MAC addresses from the local ARP/neighbor cache.
6. Extract detailed Windows Security Event XML fields.
7. Track RDP session connection, disconnection, reconnection, and logoff activity.
8. Collect server hostname, operating system, domain, and network information.
9. Generate an organized Excel workbook with multiple worksheets.
10. Reduce the time required for manual RDP event-log investigations.

---

## ⚙️ Key Features

### 1. Automatic Administrator Privilege Elevation

The script checks whether PowerShell is running with Administrator privileges.

If it is not running as an administrator, it automatically requests elevated privileges through Windows UAC.

This makes execution easier because administrators can simply:

- Right-click the PowerShell script.
- Select **Run with PowerShell**.
- Approve the Administrator permission prompt.

The script then restarts itself with elevated privileges.

### 2. Automated RDP Event Log Collection

The script retrieves events from multiple Windows Event Log channels.

Instead of relying on a single event ID, it collects information from different stages of the RDP connection lifecycle.

This helps administrators understand the sequence of events associated with remote access.

### 3. Detailed Authentication Monitoring

The script collects important authentication-related information, including:

- Account name
- Account domain
- Logon type
- Authentication package
- Authentication failure status
- Failure reason
- Source IP address
- Source port
- Workstation name
- Process information
- Security identifiers (SIDs)
- Logon identifiers
- Restricted Admin Mode
- Elevated token information
- Impersonation level

It also extracts additional event fields directly from the original Windows Event XML.

### 4. Remote Source Identification

One of the important features is the identification of the computer initiating the RDP connection.

The script attempts to collect:

| Information | Collection Method |
|---|---|
| Source IP address | Windows Event Log |
| Source computer name | Event Log workstation/client name |
| Source FQDN | Reverse DNS lookup |
| Source MAC address | Local ARP/neighbor cache |
| Source origin | IPv4, IPv6, loopback, or local console |

The source identification function uses the following approach:

1. Reads the source IP address from the event.
2. Identifies whether the address is IPv4, IPv6, loopback, or unavailable.
3. Checks the local ARP/neighbor cache for a matching MAC address.
4. Attempts reverse DNS resolution for remote addresses.
5. Uses an explicitly recorded client/workstation name when available.
6. Falls back to the resolved hostname or IP address.

**Important:** Source MAC address identification is dependent on the local ARP/neighbor cache. MAC addresses may not be available for remote devices across routed networks. Reverse DNS also depends on DNS configuration and availability.

### 5. Multiple Event Log Sources

The script collects events from the following Windows Event Log channels:

- Security
- Microsoft-Windows-TerminalServices-RemoteConnectionManager/Operational
- Microsoft-Windows-TerminalServices-LocalSessionManager/Operational
- System

Each source provides different information about authentication and session activity.

---

## 🔍 Windows Event IDs Monitored

The script monitors the following Event IDs.

### RemoteConnectionManager – Operational

| Event ID | Description | Purpose |
|---|---|---|
| 1149 | User authentication succeeded | Identifies successful RDP network connection authentication |

### Windows Security Log

| Event ID | Description | Purpose |
|---|---|---|
| 4624 | An account was successfully logged on | Identifies successful logon activity |
| 4625 | An account failed to log on | Identifies unsuccessful authentication attempts |
| 4634 | An account was logged off | Tracks account logoff activity |
| 4647 | User initiated logoff | Identifies user-initiated logoff |
| 4778 | A session was reconnected to a Window Station | Tracks session reconnections |
| 4779 | A session was disconnected from a Window Station | Tracks session disconnections |

For Events 4624, 4625, and 4634, the script filters for Logon Types 10 and 7.

- **Logon Type 10:** RemoteInteractive logon, commonly associated with RDP.
- **Logon Type 7:** Workstation unlock.

The inclusion of Logon Type 7 provides additional context for session activity, but it does not independently establish that a new RDP connection occurred.

### LocalSessionManager – Operational

| Event ID | Description | Purpose |
|---|---|---|
| 21 | Session logon succeeded | Tracks successful session logon |
| 22 | Shell start notification received | Tracks session shell initialization |
| 23 | Session logoff succeeded | Tracks session logoff |
| 24 | Session disconnected | Tracks session disconnection |
| 25 | Session reconnection succeeded | Tracks session reconnection |
| 39 | Session disconnected by another session | Provides additional disconnection context |
| 40 | Session disconnected with a reason code | Captures disconnection reason information |

### Windows System Log

| Event ID | Description | Purpose |
|---|---|---|
| 9009 | Desktop Window Manager has exited | Provides additional session lifecycle context |

**Note:** Event IDs are collected from their respective log channels. The presence of an event does not always mean that a complete RDP login session occurred. For accurate investigations, correlate timestamps, accounts, source addresses, and session events.

---

## 📊 Excel Report Structure

After collecting the events, the script generates a formatted Excel workbook containing three worksheets.

### Worksheet 1: RDP_Logs

This is the main investigation worksheet.

It contains detailed information about individual RDP-related events.

The report includes:

**Event Information**
- Time Created
- Lifecycle Stage
- Event ID
- Log Source
- Description

**Account and Authentication Information**
- Account Name
- Logon Type
- Restricted Admin Mode
- Virtual Account
- Elevated Token
- Impersonation Level
- Authentication and Status Details

**Security Information**
- Subject Security ID
- Subject Account Name
- Subject Account Domain
- Subject Logon ID
- New Logon Security ID
- New Logon Account Name
- New Logon Account Domain
- New Logon ID
- Linked Logon ID
- Network Account Name
- Network Account Domain
- Logon GUID

**Process and Network Information**
- Process ID
- Process Name
- Workstation Name
- Source Network Address
- Source Port
- Source PC Name
- Source FQDN
- Source MAC Address
- Source Origin

**Server and Session Information**
- Server Hostname
- Server FQDN
- Server IPv4
- Session Information
- Record ID
- Exported By
- Raw XML Fields
- Full Event Message

The records are sorted by event creation time, with the newest events appearing first.

### Worksheet 2: Source_Origins_Summary

This worksheet provides a summarized view of the remote systems identified in the collected events.

Instead of manually reviewing every event, administrators can use this worksheet to identify frequently appearing connection sources.

It includes:

| Column | Description |
|---|---|
| Source PC Name | Identified remote computer name |
| Source IP | Remote source IP address |
| Source FQDN | Resolved fully qualified domain name |
| Source MAC | Available MAC address from neighbor cache |
| Source Origin | IPv4, IPv6, loopback, or other source classification |
| Total Events | Number of collected events for that source |
| Accounts Seen | Accounts associated with the source |
| First Seen | Earliest event timestamp in the collected records |
| Last Seen | Latest event timestamp in the collected records |

This summary is particularly useful for identifying systems that repeatedly appear in RDP-related activity.

### Worksheet 3: Host_Network_Summary

This worksheet contains information about the Windows server or computer where the script is executed.

It collects:

- Target server hostname
- Fully Qualified Domain Name (FQDN)
- Domain or workgroup
- Operating system name
- Operating system version
- Windows build number
- Manufacturer
- Hardware model
- Local IPv4 addresses
- Local IPv6 addresses
- MAC addresses
- Default gateways
- DNS servers
- Current console user
- Exported by
- Report generation timestamp

This provides useful infrastructure context alongside the RDP activity report.

---

## 🔄 How the Script Works

The script follows an automated execution workflow.

### Step 1: Administrator Privilege Check

PowerShell checks the current execution context.

If Administrator privileges are missing, it requests UAC elevation and restarts the script.

### Step 2: Export User Identification

The script asks the administrator to enter an export username.

This value is used to identify who generated the report.

It is also included in the output filename.

### Step 3: Generate Output Filename

The script automatically generates a timestamp and identifies the current user's Desktop directory.

Example:

`RDP_Automation_Report_2026-12-23_13-30-00_by_Admin.xlsx`

Invalid filename characters and spaces in the entered username are replaced with underscores.

### Step 4: Collect Host and Network Information

Using Windows CIM and networking commands, the script collects:

- Computer system details
- Operating system information
- Network adapter details
- IP addresses
- MAC addresses
- DNS servers
- Default gateways

### Step 5: Build Source Identification Information

The script retrieves the local IPv4 neighbor information and prepares an ARP lookup table.

It also creates a DNS cache to avoid repeatedly resolving the same source IP address.

### Step 6: Collect Windows Event Logs

The script queries the configured Event IDs from the four relevant Windows Event Log channels.

It extracts event information using the event's XML representation.

### Step 7: Parse and Organize Event Data

The script converts the XML event fields into structured PowerShell objects.

It identifies account names, logon types, session information, authentication details, and source network information.

Each collected event is assigned a lifecycle stage, such as:

- Authentication
- Successful Logon
- Unsuccessful Logon
- Session Disconnect
- Session Reconnect
- Session Logoff

### Step 8: Generate Source Summary

Collected events are grouped according to their source computer name, IP address, FQDN, MAC address, and source classification.

The script calculates event totals and identifies associated accounts and timestamps.

### Step 9: Generate Excel Workbook

Using Microsoft Excel COM automation, the script creates a workbook with three worksheets.

It applies:

- Formatted Excel tables
- Table styling
- Cell borders
- Automatic column sizing
- Custom column widths
- Frozen header rows
- Disabled gridlines

### Step 10: Save and Open the Report

The workbook is saved automatically to the current user's Desktop.

Once the export is completed, Excel opens the generated report automatically.

---

## 🛠️ Requirements and Prerequisites

Before executing the script, ensure the following requirements are met.

| Requirement | Details |
|---|---|
| Operating System | Windows 10, Windows 11, Windows Server |
| PowerShell | Windows PowerShell 5.1 or later |
| Permissions | Administrator privileges |
| Microsoft Excel | Installed desktop version required |
| Event Log Access | Permission to read the relevant Windows Event Logs |
| Network Access | DNS availability improves hostname resolution |
| Network Information | Neighbor/ARP cache information improves MAC identification |

### Important Dependencies

This script uses built-in Windows PowerShell functionality and Microsoft Excel COM automation.

It does not require external PowerShell modules such as:

- ImportExcel
- PSWriteExcel
- EPPlus

However, Microsoft Excel must be installed because the script uses:

`New-Object -ComObject Excel.Application`

**Important:** Excel COM automation requires a compatible installed desktop version of Microsoft Excel. This implementation is not intended for Windows Server Core or unattended non-interactive execution.

---

## 🚀 Installation and Usage

### 1. Clone the Repository

Open PowerShell or Command Prompt.

```powershell
git clone https://github.com/YOUR-USERNAME/Windows-RDP-Activity-Auditor-Powershell-Code.git
```

Navigate to the repository:

```powershell
cd Windows-RDP-Activity-Auditor
```

### 2. Locate the PowerShell Script

The main script is:

```text
RDP_Activity_Auditor.ps1
```

### 3. Execute the Script

You have two options.

**Option A: Run using the context menu**

1. Locate `RDP_Activity_Auditor.ps1`.
2. Right-click the file.
3. Select **Run with PowerShell**.
4. Approve the Administrator UAC prompt.
5. Enter the export username when prompted.

**Option B: Run from PowerShell**

Open PowerShell and execute:

```powershell
.\RDP_Activity_Auditor.ps1
```

If execution is blocked by your local PowerShell execution policy, you can launch it with a process-scoped bypass:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\RDP_Activity_Auditor.ps1"
```

Use this only after reviewing the script and confirming that your organization's security policy permits it.

### 4. Enter the Export Username

The script prompts:

```text
Enter the Export User Name:
```

Enter the administrator or operator name.

For example:

```text
Admin
```

### 5. Wait for Data Collection and Export

The script automatically:

- Collects host information.
- Reads RDP-related Event Logs.
- Resolves available source information.
- Processes authentication and session records.
- Creates the Excel workbook.
- Saves the report to the Desktop.

### 6. Open the Generated Report

The Excel report opens automatically after successful export.

You can now filter, sort, search, and investigate the collected RDP activity.

---

## 📁 Expected Output

The report is generated directly inside the logged-in Windows user's Desktop folder.

Example:

```text
Desktop/
│
└── RDP_Automation_Report_2026-12-23_13-30-00_by_Admin.xlsx
```

The filename includes:

- Report type
- Generation date
- Generation time
- Export username

Each execution creates a new timestamped report rather than overwriting the previous report.

---

## 🔐 Practical Security and Investigation Use Cases

This tool can assist system administrators and IT security teams with several common investigation scenarios.

### 1. Investigating Unusual RDP Login Activity

Review Event ID 4624 and identify successful RemoteInteractive logons (Type 10).

Examine:

- Account name
- Source IP
- Source workstation
- Timestamp
- Authentication details

### 2. Identifying Failed Authentication Attempts

Review Event ID 4625 to investigate unsuccessful authentication attempts.

Check:

- Target account
- Source IP address
- Failure reason
- Status and substatus
- Authentication package

Repeated failures may warrant further investigation.

### 3. Identifying Remote Connection Sources

Use the `Source_Origins_Summary` worksheet to identify computers and IP addresses associated with collected RDP events.

This can help identify unexpected or unfamiliar connection sources.

### 4. Tracking RDP Session Activity

Correlate LocalSessionManager events to understand session activity.

For example:

- Event 21: Successful session logon
- Event 22: Shell initialization
- Event 24: Session disconnection
- Event 25: Session reconnection
- Event 23: Session logoff

### 5. Supporting Security Audits

The generated Excel report can be used as supporting documentation for:

- Windows server access reviews
- RDP activity investigations
- Internal IT security audits
- Administrative access reviews
- Incident response investigations
- Infrastructure troubleshooting

---

## ⚠️ Important Notes and Limitations

This tool is designed to simplify Windows Event Log analysis. It does not replace a centralized SIEM platform, a dedicated endpoint detection solution, or a complete forensic investigation.

Please consider the following:

**1. Event Log Availability**

The script can only retrieve events that exist in the local Windows Event Logs.

If logs have been cleared, overwritten, disabled, or were never generated, the corresponding information will not be available.

**2. Windows Audit Policies**

Some Security events depend on Windows auditing configuration.

Ensure that the appropriate audit policies are enabled if you want reliable authentication monitoring.

**3. RDP Event Correlation**

An individual event does not necessarily represent a complete RDP session.

Correlate multiple event IDs, timestamps, accounts, and session identifiers when investigating activity.

Event ID 1149 indicates successful RDP network connection authentication, but it does not independently prove that the user reached a fully established interactive desktop session.

**4. Source MAC Address Availability**

MAC address information is obtained from the local neighbor/ARP cache.

For remote clients communicating through routers, the server generally cannot obtain the client's original MAC address from its local ARP table.

**5. Reverse DNS Resolution**

Source hostname resolution depends on DNS availability and properly configured reverse DNS records.

If resolution fails, the script falls back to the available source IP address or client information.

**6. Report Time Range**

The script does not implement a configurable date-range filter.

It collects matching events currently available in the selected Windows Event Log channels, subject to the existing log retention period.

**7. Excel Requirement**

Microsoft Excel desktop must be installed for workbook generation.

**8. Sensitive Information**

The generated workbook can contain usernames, IP addresses, hostnames, security identifiers, and authentication-related information.

Store and share the report according to your organization's security and data-handling policies.

---

## 🧪 Troubleshooting

| Problem | Possible Solution |
|---|---|
| Administrator permission error | Run the script with Administrator privileges |
| UAC prompt does not appear | Check Windows UAC settings and local security policy |
| Cannot read Security logs | Verify account permissions and Event Log access |
| No RDP events found | Check Event Viewer and Windows audit configuration |
| Source hostname is missing | Verify DNS and reverse DNS configuration |
| Source MAC is unavailable | Check the local ARP/neighbor cache and network topology |
| Excel COM error | Ensure Microsoft Excel desktop is installed and accessible |
| Report is not opening | Verify the generated file exists on the Desktop and Excel is available |
| Some event fields are blank | The corresponding fields may not be populated in that particular event |

### Manually Verify RDP Events

You can also inspect the Windows Event Logs using Event Viewer.

Open:

```powershell
eventvwr.msc
```

Navigate to:

```text
Windows Logs
    └── Security
```

For RDP-related operational events, navigate to:

```text
Applications and Services Logs
    └── Microsoft
        └── Windows
            ├── TerminalServices-RemoteConnectionManager
            │   └── Operational
            │
            └── TerminalServices-LocalSessionManager
                └── Operational
```

Compare the recorded events with the generated Excel report.

---

## 📂 Suggested Repository Structure

```text
Windows-RDP-Activity-Auditor/
│
├── RDP_Activity_Auditor.ps1
│
├── README.md
│
├── LICENSE
│
└── Screenshots/
    ├── RDP_Logs.png
    ├── Source_Origins_Summary.png
    └── Host_Network_Summary.png
```

The screenshots folder is optional, but adding screenshots of the generated Excel workbook will help other administrators understand the output before downloading and executing the script.

---

## 💡 Future Improvements

There are several opportunities to expand this project in future versions:

- Configurable date and time filters.
- Custom Event ID selection.
- Export to CSV and HTML formats.
- Automated detection of repeated failed logins.
- Identification of unusual login patterns.
- IP address geolocation enrichment.
- Integration with Microsoft Sentinel.
- Integration with SIEM platforms.
- Scheduled report generation.
- Email notifications for suspicious RDP activity.
- Historical report comparison.
- Interactive PowerShell menu for selecting reporting options.

These are potential enhancements and are not currently implemented in this version.

---

## 🤝 Contributions

Contributions, suggestions, bug reports, and improvements are welcome.

If you find an issue or have an idea to improve the project:

1. Fork this repository.
2. Create a new feature branch.
3. Make your changes.
4. Submit a Pull Request.

Please include a clear explanation of any changes.

---

## 👨‍💻 Author

**Xitiz Basnet**

IT Infrastructure | Windows Server Administration | PowerShell Automation | Network & Security

This project was developed to make Windows RDP activity monitoring and event-log investigation easier, more organized, and more accessible for system administrators.

---

## ⭐ Support the Project

If you find this PowerShell automation useful, consider giving the repository a ⭐ Star on GitHub.

Feel free to fork the repository, test it in your environment, and suggest improvements.

**Automate the collection. Understand the activity. Improve visibility into remote access.**

---

## ⚖️ Disclaimer

This project is provided for educational, administrative, auditing, and authorized security-monitoring purposes.

Use this script only on Windows systems that you own or are explicitly authorized to administer.

The author is not responsible for misuse, unauthorized monitoring, data exposure, or any damage resulting from the use of this script.
