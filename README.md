# 📊 Sobat UMKM Pro

A web-based Project Management System built using **Google Apps Script (GAS)** with **Google Sheets** as the database and **Google Calendar** integration. This application helps small teams manage projects, monitor task progress, and organize schedules in a centralized dashboard.

---

## ✨ Features

### 📋 Task Management
- CRUD task management
- Search, filter, and sorting
- Filter by:
  - Project
  - Division
  - Person in Charge (PIC)
  - Date Range

### 📌 Kanban Board
- Drag & Drop task movement
- Bulk move tasks
- Five task statuses:
  - Not Started
  - In Progress
  - Pending
  - Overdue
  - Complete

### 📅 Calendar
- Monthly calendar view
- Previous / Next / Today navigation
- Color-coded events by status
- Click event to view task details

### 📊 Dashboard
- KPI Summary
- Completion Rate
- Status Distribution
- Priority Distribution
- Progress per PIC
- Top Project Goals

### ⚙️ Administration
Super Admin can manage:
- Users (Person)
- Divisions
- Projects
- User Roles

---

## 👥 User Roles

| Role | Permissions |
|------|-------------|
| Super Admin | Full Access |
| Admin | Full Access except Settings |
| PIC | View & edit assigned tasks only |

---

## 🔄 Integrations

### Google Sheets
Used as the main database.

- Project Management
- Master Person
- Master Division
- Master Project

### Google Calendar
Automatically:
- Create calendar events
- Update events
- Delete events when tasks are removed

---

## 🛠 Tech Stack

| Layer | Technology |
|--------|------------|
| Frontend | HTML, CSS, Tailwind CSS, JavaScript |
| Backend | Google Apps Script |
| Database | Google Sheets |
| Calendar | Google Calendar API |
| Charts | Chart.js |

---

## 📈 Main Modules

- Data Table
- Kanban Board
- Calendar
- Dashboard
- Authentication
- User Management
- Master Data Management

---

## 🚀 Benefits

- Centralized task management
- Real-time project tracking
- Calendar synchronization
- Team collaboration
- Productivity analytics
- Lightweight and cloud-based

---

## 📸 Screenshots

> Add screenshots here.

Example:

- Login
- Dashboard
- Kanban Board
- Calendar
- Data Table
- Settings

---

## 📂 Project Structure

```text
/
├── Code.gs
├── Auth.gs
├── Calendar.gs
├── Dashboard.gs
├── Data.gs
├── Kanban.gs
├── Settings.gs
├── Index.html
├── CSS.html
├── JS.html
└── README.md
```

---

## 🎯 Learning Outcomes

This project demonstrates the implementation of:

- Google Apps Script Web Apps
- Google Sheets as a NoSQL-like database
- Google Calendar API Integration
- Role-Based Access Control (RBAC)
- Drag & Drop Kanban Interface
- Dashboard & Data Visualization
- CRUD Operations
- Responsive UI with Tailwind CSS

---

## 📄 License

This project is created for educational and portfolio purposes.
