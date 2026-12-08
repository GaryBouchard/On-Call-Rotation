ON-CALL ROTATION MANAGER

Purpose
-------
This tool lets an Outlook user add, remove, or reorder technicians in a
Monday-to-Monday On Call rotation without understanding Outlook recurrence.
The interface follows the Windows light, dark, and high-contrast color mode.

Requirements
------------
1. Windows with classic Outlook desktop installed and open.
2. The Microsoft 365 public-folder calendar must be visible to that user.
3. The user must have permission to create, edit, and delete its appointments.

How to use it
-------------
1. Open "On-Call Rotation Manager" from the Windows Start menu, or double-click
   "Launch On-Call Rotation Manager.cmd". The manager hides its background
   PowerShell window automatically.
2. Select an available calendar from the dropdown. The Testing calendar is
   selected automatically when it is available. Click Refresh list if a newly
   added Outlook calendar does not appear.
3. Choose the Monday when the new rotation should begin.
   Assignments before that Monday remain visible as calendar history.
4. Click "Load Rotation".
5. Add, remove, or reorder technicians. The selected technician is the
   insertion point when adding a new person.
6. Review the two-cycle preview.
7. Click "Apply Rotation" and confirm the final summary.

Safety behavior
---------------
- Only seven-day appointments containing "On Call" are considered.
- Other appointments, PTO, time-off, and ordinary calendar items are ignored.
- History before the effective Monday is preserved.
- Removing a technician stops that person beginning on the effective Monday;
  it does not erase assignments that occur before that cutoff.
- Existing future On Call series are ended or removed at the cutoff.
- The replacement rotation repeats indefinitely at an interval equal to the
  number of technicians.
- A JSON backup is written to Documents\OnCallRotationBackups before changes.
- New recurring series are validated before old future entries are changed.

Recommendation
--------------
Test every change first with "Call and Time Off Schedule - Testing". After
reviewing the result in Outlook, select the production calendar and repeat the
same approved change.

Start menu shortcut
-------------------
The shortcut is installed for the current Windows user. If this folder is
moved, or another user receives a copy, double-click
"Install Start Menu Shortcut.vbs" once to create or refresh the Start shortcut.
