# 🐜 Antbox — Employee Onboarding, QR Attendance & Document Generation Platform

> **Build. Collaborate. Grow.**

Antbox is a full-featured HR platform built entirely on **Google Apps Script**, using Google Sheets as the database, Google Drive for file storage, and Gmail for automated emails. It provides employee onboarding, QR-based attendance tracking, document generation, and an admin-facing web UI — all deployed as a single Google Apps Script Web App.

---

## Features

### 🏠 Splash / Index
- Session-aware router that automatically redirects users to the dashboard if logged in, or to login if not.

### 🔐 Authentication
- Hardcoded allow-list of admin users (email + password) stored in `Code.gs`.
- Session tokens stored in Google Apps Script `PropertiesService`.
- Login/logout with redirect flow.

### 📋 Employee Onboarding (Dashboard)
- Add new employees via a form: name, email, phone, department, designation, joining date, employment type, and shift.
- Auto-generates a unique **Employee ID** (`EMP-YYYY-NNNN` format).
- Auto-generates a unique **QR Token** and a QR code image (via `api.qrserver.com`), saved to Google Drive.
- Supports **employee photo upload** (stored in Drive).
- Sends a branded **welcome email** to the new employee with their ID card details and QR code.

### 👥 Members Directory
- View all onboarded employees in a searchable, filterable table.
- Shows employee photo, department badge, employment type, and joining date.
- Actions: **download QR code**, **delete employee** (also trashes their Drive files).

### 📅 Attendance
- QR-based check-in / check-out system.
- Manually enter Employee ID and QR Token, or use QR scanning.
- Automatically toggles **IN / OUT** punch based on the employee's last punch for the day.
- Displays today's attendance log in real time.
- Records stored in a dedicated **Attendance** sheet.

### 📄 Document Automation Center
- Generate professional HR documents as PDFs, saved to Google Drive.
- Supports 10 document types:
  - Offer Letter
  - Appointment Letter
  - Internship Letter
  - Experience Letter
  - Joining Confirmation
  - Salary Slip
  - Invoice
  - Notice
  - Warning Letter
  - General Company Announcement
- **Preview** document before generating.
- **Send via email** to one employee or broadcast to all employees.
- Document log tracked in a **Documents** sheet.
- Delete documents (also trashes the PDF from Drive).

---

## Tech Stack

| Layer | Technology |
|---|---|
| Runtime | Google Apps Script (V8) |
| Frontend | HTML/CSS/JS served via `HtmlService` |
| Database | Google Sheets |
| File Storage | Google Drive |
| Email | Gmail via `GmailApp` |
| QR Generation | [api.qrserver.com](https://api.qrserver.com) |
| Fonts | Sora, JetBrains Mono (Google Fonts) |

---

## Project Structure

```
├── Code.gs           # Backend: routing, auth, CRUD, email, QR, document generation
├── Index.html        # Splash/redirect screen
├── Login.html        # Login page (standalone, no shared styles)
├── Dashboard.html    # Onboarding form
├── Members.html      # Employee directory
├── Attendance.html   # Attendance tracking
├── Documents.html    # Document Automation Center
├── Styles.html       # Shared CSS variables and component styles (included via <?!= include() ?>)
└── Scripts.html      # Shared JS utilities (toast, navigation, session, etc.)
```

---

## Setup & Deployment

### 1. Create the Apps Script Project

1. Go to [script.google.com](https://script.google.com) and create a new project.
2. Copy each file into the project:
   - `Code.gs` → rename to `Code.gs`
   - All `.html` files → add as HTML files with their respective names.

### 2. Run Initial Setup

In the Apps Script editor, run the `setupAntbox()` function once. This will:
- Create the **Antbox - Employee Database** Google Spreadsheet.
- Create the **Employees** sheet with headers.
- Create the **Employee_Photos** and **Employee_QRs** folders in Google Drive.

### 3. Configure Login Assets

The login page and dashboard load a background image and logo from Google Drive. Update the file IDs in `getLoginAssets()` and `getDashboardAssets()` in `Code.gs`:

```javascript
function getLoginAssets() {
  return {
    bgImage: getBase64Image('YOUR_BG_IMAGE_FILE_ID'),
    logo:    getBase64Image('YOUR_LOGO_FILE_ID')
  };
}
```

Upload your images to Drive and replace the placeholder IDs.

### 4. Configure Admin Users

Edit the `ALLOWED_USERS` array in `Code.gs` to set your admin credentials:

```javascript
const ALLOWED_USERS = [
  { email: 'admin@yourcompany.com', password: 'YourPassword', name: 'Admin User', role: 'Admin' },
  // add more users as needed
];
```

> ⚠️ Passwords are stored in plain text in the script. For production use, consider hashing or using a more secure auth mechanism.

### 5. Deploy as Web App

1. In the Apps Script editor, click **Deploy → New Deployment**.
2. Choose **Web App**.
3. Set **Execute as**: Me (or the account owning the spreadsheet).
4. Set **Who has access**: Anyone with the link (or your organization).
5. Click **Deploy** and copy the Web App URL.

---

## Pages & Routes

Navigation is handled via a `?page=` query parameter on the Web App URL.

| Route | Page |
|---|---|
| `?page=login` | Login screen |
| `?page=dashboard` | Onboard a new employee |
| `?page=members` | View all employees |
| `?page=attendance` | Mark / view attendance |
| `?page=documents` | Document Automation Center |
| *(default)* | Login screen |

---

## Key Backend Functions

| Function | Description |
|---|---|
| `doGet(e)` | Web App entry point — routes to the correct HTML page |
| `loginUser(email, password)` | Authenticates a user and stores session |
| `logoutUser()` | Clears the session |
| `getSessionUser()` | Returns the currently logged-in user |
| `onboardEmployee(formData)` | Creates employee record, QR code, photo, and sends welcome email |
| `getAllEmployees()` | Returns all employee records from the sheet |
| `deleteEmployee(employeeId)` | Deletes an employee record and their Drive files |
| `markAttendance(employeeId, qrToken)` | Logs an IN or OUT punch for today |
| `getTodayAttendance()` | Returns today's attendance log |
| `generateDocument(docType, fields)` | Renders a document template and saves as PDF to Drive |
| `sendDocumentEmail(...)` | Emails a generated PDF to an employee or all employees |
| `deleteDocument(documentId)` | Removes a document record and trashes the Drive PDF |

---

## Google Services Used

The script requires the following Google services to be enabled (they are enabled automatically when first used):

- **SpreadsheetApp** — employee and document data storage
- **DriveApp** — photo, QR, and PDF file storage
- **GmailApp** — welcome emails and document delivery
- **UrlFetchApp** — QR code image generation
- **PropertiesService** — session and configuration storage
- **HtmlService** — serving the web UI
- **Utilities / Session** — encoding, date formatting, timezone

---

## Branding

Antbox uses a consistent purple (`#8B5CF6`) and dark navy (`#1A1A2E`) color scheme across all pages, with glassmorphism-style cards on a background image. The ant emoji 🐜 and the tagline *"Build. Collaborate. Grow."* are used throughout the UI and emails.

---

## Limitations & Notes

- **Session storage** uses `PropertiesService` (script-level), which means all concurrent users share the same "logged-in user". This is suitable for single-admin or small internal tools, not multi-user production environments.
- **QR code generation** requires internet access from the Apps Script runtime (via `UrlFetchApp`).
- **PDF generation** uses Apps Script's built-in HTML-to-PDF conversion, which may have minor rendering differences from browser-rendered HTML.
- The platform is designed for use within a **Google Workspace** or personal Google account environment.



## License

This project is proprietary. All rights reserved © 2024 Antbox.
