# Smart Lost and Found Management System (MySQL Schema)

This workspace contains a MySQL schema for a college mini project.

## Files
- `smart_lost_found_schema.sql` - DDL for all required tables, indexes, and sample seed data.
- `run-smart-lost-found.bat` - One-click launcher for the React frontend website.

## Run Frontend Website (One Click)
- Double-click `run-smart-lost-found.bat` from this folder.
- It will install dependencies (first time only), start Vite dev server, and open:
	- `http://127.0.0.1:5173`

## Quick Run
```sql
SOURCE smart_lost_found_schema.sql;
```

Or from terminal:
```powershell
mysql -u root -p -e "source smart_lost_found_schema.sql"
```

Alternative (works in PowerShell using pipeline):
```powershell
Get-Content .\smart_lost_found_schema.sql | mysql -u root -p
```

## Seed Data Included
- Categories
- Users (student, staff, admin)
- Sample lost and found items
- Sample claim requests
