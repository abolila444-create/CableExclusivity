# Changelog

## Version 1.0 (2026-06-05)

### Initial Release

#### Features Added:
- ✅ User login system with role-based access control
- ✅ Cable record management (Add, Edit, Delete)
- ✅ SQLite database with automatic initialization
- ✅ Automatic Excel import on first run
- ✅ Excel export functionality with formatted output
- ✅ Search and filter capabilities
- ✅ Automatic cable length calculation
- ✅ Database backup and restore functionality
- ✅ Activity audit logging
- ✅ User management interface
- ✅ Dashboard with statistics (Total Records, Length, Drums)
- ✅ Arabic/English language support
- ✅ Professional UI with Heisenda branding
- ✅ Splash screen loader
- ✅ Permission-based feature access

#### Components:
- **Database:**
  - DatabaseHelper.cs
  - Tables: Users, RoadLengths, ActivityLog, Roles

- **Forms:**
  - LoginForm.cs - User authentication
  - MainForm.cs - Main application interface
  - UsersForm.cs - User management
  - SplashForm.cs - Loading screen

- **Models:**
  - RoadLength.cs
  - User.cs, ActivityLog.cs, Role.cs

- **Services:**
  - AuditLogService.cs
  - BackupService.cs
  - ExcelExportService.cs
  - FirstRunService.cs
  - SecurityService.cs
  - UserService.cs

#### Default Credentials:
- Username: `admin`
- Password: `Heisenda@2026`

#### Technology Stack:
- Framework: .NET 8 (Windows Forms)
- Database: SQLite
- Excel: ClosedXML
- Security: SHA256 hashing support

---

**Company:** Heisenda  
**Version:** 1.0  
**Release Date:** June 5, 2026
