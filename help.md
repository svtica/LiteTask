# LiteTask Help

This document provides detailed information on how to use LiteTask, a lightweight task scheduling application for Windows.

## Table of Contents

1. [Task Types](#task-types)
2. [Creating Tasks](#creating-tasks)
3. [Task Chaining](#task-chaining)
4. [Scheduling Options](#scheduling-options)
5. [Monthly Scheduling](#monthly-scheduling)
6. [Credential Management](#credential-management)
7. [Remote Execution](#remote-execution)
8. [Command-line Interface](#command-line-interface)
9. [Tool Management](#tool-management)
10. [PowerShell Module Management](#powershell-module-management)
11. [Language and Display](#language-and-display)
12. [Troubleshooting](#troubleshooting)

## Task Types

LiteTask supports the following task types:

1. **PowerShell**: Execute PowerShell scripts with support for parameter filtering and CredSSP authentication.
2. **Batch**: Run batch files or command scripts.
3. **SQL**: Execute SQL scripts using OSQL with support for Windows and SQL authentication.
4. **Remote Execution**: Run tasks on remote machines using various methods.
5. **Executable**: Run any executable file with specified arguments.

## Scheduling Options

LiteTask supports the following scheduling types:

- **One-time**: Run the task once at a specified date and time
- **Interval**: Repeat the task at a fixed interval (in minutes) from a start time
- **Daily**: Run the task at one or more specific times every day
- **Monthly**: Run the task on a specific day of the month at a given time

Select "Recurring" in the Schedule tab to enable interval, daily, or monthly scheduling.

## Monthly Scheduling

Monthly scheduling allows you to run a task on a specific day each month at a chosen time.

### Configuration
1. Open the Create or Edit Task form
2. Go to the **Schedule** tab
3. Check **Recurring**
4. Select **Monthly** from the recurrence type dropdown
5. Set the **Day of month** (1-31) and the execution **Time**

### Day-of-month handling
If the selected day exceeds the number of days in a given month (e.g., day 31 in February), the task will run on the last day of that month instead. This ensures the task always executes once per month.

## Service Installation

### Requirements
- .NET 10 Desktop Runtime (x64) installed on the machine
- Administrative privileges for installation

### Installation Steps
Either:
- Run LiteTask as administrator and use the menu *Service > Install Service*, or
- Open a command prompt as Administrator, go to the LiteTask folder and run `LiteTask.exe -register`

Both do the same thing: `LiteTaskService` is created with `sc.exe` to run `"<folder>\LiteTask.exe" -service`,
automatic start, LocalSystem account. Equivalent manual command (adapt the path):

```cmd
sc create LiteTaskService binPath= "\"C:\Program Files\LiteTask\LiteTask.exe\" -service" start= auto
```

The built-in updater finds the service from this command line (`ImagePath`) and stops/restarts it during an
update. InstallUtil is not used: it does not exist for .NET 10. A service registered by an older version with
`-register` (pointing to `LiteTask.dll`) does not work: uninstall it and install it again as above.

### Service Operation
- Start / Stop: menu *Service > Start Service* / *Stop Service*, or `sc start LiteTaskService` / `sc stop LiteTaskService`
- Uninstall: menu *Service > Uninstall Service* or `LiteTask.exe -unregister` (as Administrator)

## Actions System

LiteTask uses a powerful Action system that allows complex task execution flows:

### Action Properties
- **Name**: Unique identifier for the action
- **Type**: The type of action (PowerShell, Batch, SQL, etc.)
- **Target**: Path or target of the action
- **Parameters**: Additional parameters for execution
- **Requires Elevation**: Whether the action needs administrative privileges

### Action Dependencies
Actions can be configured with dependencies:
- **Depends On**: Specify other tasks that must complete before this action
- **Wait for Completion**: Whether to wait for dependent tasks to finish
- **Timeout**: Maximum time to wait for completion (in minutes)
- **Retry Count**: Number of retry attempts if action fails
- **Retry Delay**: Time to wait between retries (in minutes)
- **Continue on Error**: Whether to continue with next action if this one fails

### Timeouts and long runs
- Each action has its own **Timeout** (60 minutes by default), shown in the *Timeout (min)* column of
  the task's action list. The timeout of the task is the sum of the timeouts of its actions.
- A trigger that comes while the previous run is still in progress is skipped (one run at a time).
  While that run is alive and within its timeout, the skips are only written to the log.
- An alert is sent when the run exceeds its timeout, when the process holding the lock has ended,
  or when the holder cannot be identified. It gives the running time, the configured timeout, the
  time it is reached and when LiteTask forces recovery (timeout + 10 minutes: the processes of the
  task are killed and the lock released).
- The process holding a task lock writes a small record in `LiteTaskData\locks` (process, run start,
  timeout) and removes it when the run ends.

### Log Management
- Automatic log rotation based on size
- Compression of old logs
- Configurable retention period
- Structured logging with levels

### Notification System
- Smart batching of related notifications
- Run report in task notifications: real start, end and duration of the run and of each action, with the error of the failed action
- Optional task log in notifications (Options > Email > Include the task log in notifications; last 200 lines by default, `EmailSettings/TaskLogMaxLines`)
- Configurable thresholds
- Email notifications
- Priority levels
- Error tracking and reporting

## Tool Management

Optional tools are no longer shipped in the package; they are downloaded from their GitHub releases into `LiteTaskData\tools`:

1. Open **Tools > Manage Tools...**
2. Check the tools to keep on this computer (saved in `ToolSettings/SelectedTools`)
3. Click **Download / Update checked tools**; select a tool and click **Remove** to delete it
4. **Tools > Check Tools** shows which tools are present

Available tools:
- **sqlcmd** (`microsoft/go-sqlcmd`, pinned release): required by SQL tasks. Downloaded automatically the first time a SQL task needs it.
- **LitePM** (`svtica/LitePM`): process manager used by **Tools > Monitor LiteTask Processes**.
- **LiteDeploy** (`svtica/LiteDeploy`): standalone remote deployment utility.
- **PsExec64**: embedded in LiteTask.exe, extracted on first use.

Downloads must come from `https://github.com/.../releases/download/`. A file whose Authenticode signature does not match its content is refused; an unsigned file is installed with a warning in the log.

Offline computers: copy `sqlcmd.exe` (and the `LitePM` folder) into `LiteTaskData\tools` by hand.

## PowerShell Module Management

LiteTask now includes PowerShell module management capabilities:

1. Access Tools > Install PowerShell Modules
2. Choose from available modules:
   - Az: Azure PowerShell
   - AzureAD
   - MSOnline
   - PSWindowsUpdate
   - PSBlueTeam
   - Pester
   - ImportExcel
   - VMware.PowerCLI
   - SqlServer
   - AWS.Tools.Common

## Language and Display

*Options > Interface*:

- **Language**: *Automatic (Windows display language)*, *English* or *Français*. Automatic uses French
  when the Windows display language is French, English otherwise.
- **Display**: *Automatic (Windows light or dark mode)*, *Light* or *Dark*. The dark mode darkens every
  window, the Run and SQL tabs and the menus; the task states keep a dark tint of their color. Message
  boxes and date pickers are drawn by Windows and stay light.

Both choices are saved in `settings.xml` (`Interface/Language`, `Interface/Theme`) and apply the next time
LiteTask starts.

## Troubleshooting

Common issues and solutions:

### Service Issues
1. Check that the service runs LiteTask.exe: `sc qc LiteTaskService` must show
   `BINARY_PATH_NAME : "<folder>\LiteTask.exe" -service`. Otherwise uninstall and install it again
   (menu *Service* or `-unregister` then `-register`)
2. Check Windows Event Log for service errors
3. Check `LiteTaskData\logs\service.log` (output of the sc.exe commands)
4. Check service account permissions

### Task Execution Issues
1. Review task-specific logs
2. Check credential configuration
3. Verify file permissions
4. Monitor action dependencies
5. Review timeout settings

### Remote Execution Issues
1. Check network connectivity
2. Verify remote credentials
3. Test remote PowerShell access
4. Confirm firewall settings

### Logging Issues
1. Check disk space for logs
2. Verify log rotation settings
3. Review compression settings
4. Monitor log retention
