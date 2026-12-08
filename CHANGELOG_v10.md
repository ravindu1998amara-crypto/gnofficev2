# GN Office Offline v10 – Initial Modern Dashboard & Modules

- Added modern colorful dashboard with blue/purple/orange/green cards and responsive module shortcuts.
- Added Light/Dark theme toggle (saved in the browser).
- Added certificate/document register, welfare case register, field inspection register and disaster register.
- Added Excel export and browser Print / Save as PDF for the new registers.
- Added audit-log entries for new-register creation, deletion and exports.
- Added additive SQLite tables `office_records`, `app_users`, and `role_permissions`; existing family/person/document/residence/task tables and IDs are not dropped or recreated.
- Welfare and disaster register screens require the existing sensitive-access re-authentication gate.

## Upgrade safety
1. Close the running application.
2. Copy the complete old application folder and its `instance/`, `uploads/`, and `backups/` folders to a safe backup location.
3. Extract this version to a NEW folder; do not overwrite the old folder.
4. Copy the old `instance/` and `uploads/` folders into the new folder before first launch.
5. Start the app and verify counts and records. Keep the old folder unchanged until the new version is fully verified.

This is an offline application upgrade, not a certified government information system. Validate security, retention, backup/restore and office policy before production use. The current login remains the existing single-password gate; app_users/role_permissions are reserved for the next security implementation and do not yet provide multi-user authentication.


## v10 update – Reports, dates and dropdowns
- Added restricted PDF export actions for the under-18 children report and disability report. Both exports reuse the report page's current resident records, include an export audit entry, and retain the sensitive-access check.
- All HTML date fields now display Year → Month → Date dropdowns; the form still submits the existing ISO `YYYY-MM-DD` value so the database format and prior records remain unchanged.
- Standardized dropdown presentation and changed the child grade field to a predefined grade dropdown.
- No existing database tables or stored records are deleted or rewritten by these changes.

## Login & User Registration update
- Replaced the shared-password-only login screen with a Government Professional username/password login page.
- Added open self-registration with name, NIC, designation, office, phone, optional email, username and password confirmation.
- Every newly registered account is assigned the Administrator role with full system access, as requested.
- Added per-user password hashes, per-user password changes, current-user re-authentication for sensitive reports, and audit events for registration/login.
- Added additive app_users profile columns; existing office/person/family data and IDs are not changed.
- Existing installations using the legacy shared password can migrate it once into an individual account on first login when no user accounts exist.
