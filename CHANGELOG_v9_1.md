# GN Office Offline – v9.1

## Person Register and Reports corrections
- Person Register now displays calculated age from date of birth.
- Person Register shows disability status only while restricted/sensitive access is active; otherwise it displays “රහස්‍ය”.
- The Person Register CSV export now includes age and a privacy-aware disability status column.
- The Office Excel workbook person sheet now includes age and a privacy-aware disability status column.
- Generic Person Register PDF/Excel exports now include a calculated age column. Disability status is included only after sensitive access re-authentication.
- Reports now provide separate restricted reports for residents under 18 and residents marked as disabled.
- The under-18 calculation excludes future dates of birth and correctly excludes people who have reached their 18th birthday.
- The combined child/disability summary remains available for compatibility.

## Important
Back up the existing database before replacing the application. Full Flask runtime and browser testing should be completed on the target Windows computer before entering live official records.
