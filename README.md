# On-Call Rotation Manager

A Windows desktop utility for maintaining a Microsoft Outlook public-folder technician on-call rotation. It lets an authorized user select a calendar, add or remove technicians, reorder the rotation, review a preview, and apply a recurring Monday-to-Monday schedule.

## Requirements

- Windows with classic Outlook desktop installed and open
- Access to the target public-folder calendar
- Permission to create, edit, and delete appointments on that calendar
- Windows PowerShell 5.1

## Quick start

1. Extract **On-Call Rotation Manager.zip**.
2. Double-click **Launch On-Call Rotation Manager.cmd**.
3. If needed, run **Install Start Menu Shortcut.vbs** once to add the app to the current user's Start menu.
4. In the app, choose the calendar, select the effective Monday, and click **Load Rotation**.
5. Edit the order, review the preview, then choose **Apply Rotation** and confirm.

The app follows the Windows light, dark, and high-contrast color mode. It hides the PowerShell console while it runs and displays an in-app status and progress indicator.

## Included files

- `OnCallRotationManager.ps1` — application source
- `Launch On-Call Rotation Manager.cmd` — launcher
- `Install Start Menu Shortcut.vbs` — Start-menu shortcut installer
- `README - On-Call Rotation Manager.txt` — full user instructions
- `On-Call Rotation Manager.zip` — complete ready-to-extract package

## Calendar update behavior

- Only seven-day appointments containing “On Call” are considered by the rotation update.
- Other appointments, PTO, time-off, and ordinary calendar entries are ignored.
- Entries before the selected effective Monday remain as calendar history.
- The new rotation repeats indefinitely, with its interval determined by the number of technicians.
- Before changes, the app saves a JSON backup in `Documents\OnCallRotationBackups`.
- New recurring series are validated before old future entries are ended or removed.

Use **Call and Time Off Schedule - Testing** to review changes before updating a production calendar.
