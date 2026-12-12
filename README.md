# MS-EXCEL-PROJECT
Hospital Patient & Billing Management System Excel Dashboard with AI chatbox.

An interactive, macro-enabled Microsoft Excel (.xlsm) application for *Metro General Hospital* that manages patient admissions, doctor directories, appointment registration, and patient billing from a single unified dashboard. Built with Pivot Tables, Charts, Slicers, Excel formulas, and VBA macros, it also features a built-in *offline AI Assistant* capable of answering natural-language queries in both *English and Hinglish*.

> *Disclaimer:* All patient, doctor, and billing records included in this workbook are fictional sample datasets created strictly for learning and demonstration purposes.

---

## 📋 Table of Contents

- [Project Objective](#-project-objective)
- [Key Features](#-key-features)
- [Built-in AI Assistant](#-built-in-ai-assistant)
- [Workbook Architecture](#-workbook-architecture)
- [Excel & VBA Concepts Used](#-excel--vba-concepts-used)
- [Getting Started & How to Use](#-getting-started--how-to-use)
- [System Requirements](#-system-requirements)
- [Future Enhancements](#-future-enhancements)

---

## 🎯 Project Objective

Replace fragmented paper-based hospital workflows with a centralized, interactive Excel system that enables hospital staff to:

- Monitor live hospital KPIs and patient demographics at a glance.
- Search doctors, departments, and consultation fees instantly.
- Register new patients and schedule appointments with automated logging.
- Generate, calculate, and print itemized patient invoices.
- Query hospital records in plain English or Hinglish without writing formulas.

---

## ✨ Key Features

| Module | Description |
| :--- | :--- |
| *📊 Dashboard* | Displays real-time KPI cards (Total Patients, Total Doctors, Admitted Patients, Discharged Patients, Average Age, Average Length of Stay, Average Consultation Fee, and Appointment Count) alongside interactive charts (Gender, Department, Age Group, Blood Group, City) controlled via *Department* and *Blood Group* slicers. |
| *👨‍⚕️ Doctor* | Dynamic "Our Doctors" profile cards showing doctor photos, names, departments, consultation fees, and contact numbers pulled automatically via VLOOKUP and filtered using a Department slicer. |
| *📝 Register* | Structured patient and appointment registration form (Name, Gender, Age, Blood Group, Contact, Address, Department, Doctor, Date, and Time) powered by a *SUBMIT* macro that appends entries directly into the New_appointment table. |
| *🧾 Billing* | Automated invoice generator: select a *Patient ID* to populate patient details, admission/discharge dates, Length of Stay (LOS), room type, and attending doctor. Itemized services calculate Qty × Rate, Subtotal, 5% Discount, and Payable Amount, with a *PRINT* macro opening Print Preview. |
| *🤖 AI Assistant* | Interactive chat panel with *SEND, **CLEAR, and **HOME* controls that parses questions in English and Hinglish (e.g., "how many doctors", "kitne patient admitted hain") directly from workbook tables. |

---

## 🤖 Built-in AI Assistant

Engineered entirely in *VBA, the assistant queries Patient_data, Doctor_sheet_data, New_appointment, and BILLING **100% offline*—requiring no internet connection or external API keys.

### Capabilities
- *Filtering & Counting:* Count and list patients by department, doctor, city, blood group, room type, gender, stay status (Admitted / Discharged), age range, length of stay, and date range.
- *Grouping & Comparisons:* Compare metrics across categories (e.g., patients per department, busiest doctor, most common blood group).
- *Statistical Aggregations:* Compute average, minimum, and maximum patient age and length of stay.
- *Entity Lookups:* Retrieve complete patient cards (demographics, assigned doctor, room type, admission/discharge dates) by Patient ID or name, plus doctor profiles and appointment summaries.
- *Billing Summaries:* Summarize the active invoice loaded on the BILLING sheet.
- *Conversation UX:* Maintains short-term chat history and displays lengthy responses cleanly in a pop-up dialog.

---

## 🗂️ Workbook Architecture

| Sheet Name | Purpose |
| :--- | :--- |
| DASHBOARD | Primary analytics hub with KPI cards, charts, slicers, and navigation bar |
| DOCTOR | Interactive doctor profile cards with image lookup |
| REGISTER | New patient and appointment registration form |
| BILLING | Printable itemized patient invoice |
| AI Assistant | Conversational query interface (SEND, CLEAR, HOME) |
| Patient_data | Master table of *100 patients* (ID, Name, Age, Gender, Phone, City, Blood Group, Doctor, Department, Room Type, Admission/Discharge Dates, Days Stayed, Stay Status) |
| Doctor_sheet_data | Master directory of *24 doctors* across *6 departments* (ID, Name, Department, Consultation Fee, Phone) |
| New_appointment | Database log storing appointments submitted via the REGISTER form |
| Other_details | Reference lists powering dropdown validations (departments, blood groups, genders, department-wise doctors) |
| Doctor_images | Lookup table mapping doctor IDs/names to profile images |
| Patient_pivot, Doctor_pivot, Sheet1, Sheet2, Sheet6 | Backend Pivot Tables driving dashboard KPIs and visualizations |

*Reference Categories:*
- *Departments:* Cardiology, Orthopedics, General Medicine, Pediatrics, Gynecology, Neurology
- *Room Types:* General Ward, Semi-Private, Private Room, ICU

---

## 🛠️ Excel & VBA Concepts Used

- *Data Analysis:* Pivot Tables, Pivot Charts, and interactive Slicers.
- *Formulas:* GETPIVOTDATA, VLOOKUP, IF, SUM, AVERAGE, TODAY, and date arithmetic.
- *Named Ranges:* Doctor_datas, Doctor_images_data, total_patients, total_doctors, total_bill.
- *Data Integrity & Styling:* Data Validation dropdowns, Conditional Formatting, custom shape-based UI cards, icons, and a unified navigation bar.
- *VBA & Controls:* Navigation macros, automated appointment submission, Print Preview automation, ActiveX text input box, and a rule-based NLP/query engine supporting English and Hinglish.

---

## 🚀 Getting Started & How to Use

1. *Open the Workbook:* Launch the .xlsm file in *Microsoft Excel for Windows* and click *Enable Content* on the security warning bar to activate macros.
2. *Navigate Modules:* Use the top navigation bar (DASHBOARD, DOCTOR, REGISTER, BILLING) to switch views.
3. *Explore the Dashboard:* Click any *Department* or *Blood Group* slicer button to dynamically filter all KPI cards and charts.
4. *Register an Appointment:* Open REGISTER, complete the patient/appointment fields, and click *SUBMIT* to save the record to New_appointment.
5. *Generate an Invoice:* Open BILLING, select a *Patient ID* from the dropdown, verify line items, and click *PRINT*.
6. *Chat with the AI Assistant:* Type your question into the input box and click *SEND* (use *CLEAR* to reset history or *HOME* to return to the dashboard).

### 💬 Example Questions
```text
How many patients are admitted?
How many doctors are in Cardiology?
Patients from Kolkata with blood group O+
Average length of stay
Tell me about patient P1001
Kitne patient discharged hain?
