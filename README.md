# 🏫 School Management System

A faculty-only web application built to **digitize school administrative workflows** — reducing manual paperwork significantly. Designed and developed independently during a **Rural Internship (Mar – Aug 2025)** in Pune, Maharashtra.

---

## ✨ Features

- 📋 **Add & Store Student Records** — Save student data persistently in JSON
- 🔍 **Smart Student Search** — Search by name or registration number instantly
- 📄 **Leaving Certificate Generator** — Auto-generate formatted `.docx` leaving certificates
- 🏅 **Bonafide Certificate Generator** — Auto-generate bonafide certificates with Marathi school header
- 📊 **Export to Excel** — Download all student data as a `.xlsx` file in one click

---

## 🛠️ Tech Stack

![Node.js](https://img.shields.io/badge/node.js-6DA55F?style=for-the-badge&logo=node.js&logoColor=white)
![Express.js](https://img.shields.io/badge/express.js-%23404d59.svg?style=for-the-badge&logo=express&logoColor=%2361DAFB)
![JavaScript](https://img.shields.io/badge/javascript-%23323330.svg?style=for-the-badge&logo=javascript&logoColor=%23F7DF1E)
![HTML5](https://img.shields.io/badge/html5-%23E34F26.svg?style=for-the-badge&logo=html5&logoColor=white)
![CSS3](https://img.shields.io/badge/css3-%231572B6.svg?style=for-the-badge&logo=css3&logoColor=white)

| Layer | Technology |
|---|---|
| Runtime | Node.js |
| Framework | Express.js |
| Certificate Generation | `docx` library |
| Excel Export | `xlsx` library |
| Data Storage | JSON file system |
| Frontend | HTML, CSS, JavaScript |

---

## 📁 Project Structure

```
school-management-system/
├── server.js           # Main backend — all API routes
├── index.js            # Basic server entry point
├── hello.js            # Test server
├── package.json        # Dependencies & scripts
├── public/             # Frontend HTML/CSS/JS files
└── data/
    └── students.json   # Student records (auto-created)
```

---

## 🚀 Getting Started

### Prerequisites
- [Node.js](https://nodejs.org/) installed on your machine

### Installation

```bash
# 1. Clone the repository
git clone https://github.com/Hex01Void/school-management-system.git

# 2. Navigate into the project folder
cd school-management-system

# 3. Install dependencies
npm install

# 4. Start the server
npm start
```

### Open in browser
```
http://localhost:3000
```

---

## 🔌 API Endpoints

| Method | Endpoint | Description |
|---|---|---|
| `POST` | `/api/students` | Add a new student |
| `GET` | `/api/students/search?query=` | Search by name or reg. no. |
| `GET` | `/api/students/export` | Export all students to Excel |
| `GET` | `/api/students/:regNo` | Get student by registration number |
| `GET` | `/api/leaving-certificate/:regNo` | Download Leaving Certificate (.docx) |
| `GET` | `/api/bonafide-certificate/:regNo` | Download Bonafide Certificate (.docx) |

---

## 📄 Certificate Details

### Leaving Certificate
- School name, address, and U-DISE number
- Full student details: name, DOB, caste, admission date, reason for leaving, etc.
- Signature and date fields

### Bonafide Certificate
- **Marathi school header** using the Mangal font
- Student's current standard, DOB, caste, and registration number
- Academic year, place, date, and principal's stamp section

---

## 📦 Dependencies

```json
{
  "express": "^4.18.2",
  "docx": "^9.5.1",
  "xlsx": "^0.18.5"
}
```
## 📜 License

This project is licensed under the **ISC License**.
