const express = require('express');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  AlignmentType,
  WidthType
} = require('docx');

const app = express();
const PORT = 3000;

app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static('public'));

const DATA_PATH = path.join(__dirname, 'data', 'students.json');
const UPLOADS_DIR = path.join(__dirname, 'uploads');

if (!fs.existsSync(DATA_PATH)) fs.writeFileSync(DATA_PATH, JSON.stringify([]));
if (!fs.existsSync(UPLOADS_DIR)) fs.mkdirSync(UPLOADS_DIR, { recursive: true });

const getStudents = () => JSON.parse(fs.readFileSync(DATA_PATH));
const saveStudents = (students) => fs.writeFileSync(DATA_PATH, JSON.stringify(students, null, 2));

const run = (text, size = 22, bold = false, font = 'Times New Roman') =>
  new TextRun({ text, size, bold, font });

const makeRow = (label, value = "") => new TableRow({
  children: [
    new TableCell({
      width: { size: 50, type: WidthType.PERCENTAGE },
      children: [new Paragraph({ children: [run(label)] })]
    }),
    new TableCell({
      width: { size: 50, type: WidthType.PERCENTAGE },
      children: [new Paragraph({ children: [run(value)] })]
    })
  ]
});

// ✅ Add student
app.post('/api/students', (req, res) => {
  const students = getStudents();
  students.push(req.body);
  saveStudents(students);
  res.status(201).json({ message: 'Student added successfully' });
});

// ✅ Export to Excel
app.get('/api/students/export', (req, res) => {
  const students = getStudents();
  if (!Array.isArray(students) || students.length === 0) {
    return res.status(404).json({ message: 'No students to export.' });
  }
  const ws = XLSX.utils.json_to_sheet(students);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Students');
  const filePath = path.join(UPLOADS_DIR, 'student_data.xlsx');
  XLSX.writeFile(wb, filePath);
  res.download(filePath);
});

// ✅ Search student
app.get('/api/students/search', (req, res) => {
  const { query } = req.query;
  const students = getStudents();
  const student = students.find(s =>
    s.name?.toLowerCase() === query.toLowerCase() ||
    s.number?.toLowerCase() === query.toLowerCase()
  );
  if (student) return res.json(student);
  res.status(404).json({ message: 'Student not found' });
});

// ✅ Get student by reg no
app.get('/api/students/:regNo', (req, res) => {
  const students = getStudents();
  const student = students.find(s => s.number === req.params.regNo);
  if (!student) return res.status(404).json({ message: 'Student not found' });
  res.json(student);
});

// ✅ Leaving Certificate
app.get('/api/leaving-certificate/:regNo', async (req, res) => {
  const students = getStudents();
  const student = students.find(s => s.number === req.params.regNo);
  if (!student) return res.status(404).json({ message: 'Student not found' });

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 8268, height: 11693 },
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 }
        }
      },
      children: [
        new Paragraph({
          children: [run("LEAVING CERTIFICATE", 28, true)],
          alignment: AlignmentType.CENTER
        }),
        new Paragraph({
          children: [run("EDUCATION MALGUND SOCIETY'S\nBALIRAM PARKAR VIDYALAY\nMalgund, Ratnagiri\nEmail: bpvmalgund2020@gmail.com | U-DISE No.: 27320805302\nMob: 9422392376")],
          alignment: AlignmentType.CENTER
        }),
        new Paragraph(""),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            makeRow("Register Number", student.number || ""),
            makeRow("Student ID", student.ID || ""),
            makeRow("UID No. (Aadhar)", student.aadharNo || ""),
            makeRow("1. Full Name", student.name || ""),
            makeRow("Mother's Name", student.motherName || ""),
            makeRow("2. Nationality", student.nationality || "Indian"),
            makeRow("Mother Tongue", student.motherTongue || "Marathi"),
            makeRow("3. Religion", student.religion || ""),
            makeRow("Caste", student.cast || ""),
            makeRow("4. Place of Birth", student.POB || ""),
            makeRow("5. Date of Birth", student.DOB || ""),
            makeRow("6. Last School & Std", student.lastSchool || ""),
            makeRow("7. Date of Admission", student.date || ""),
            makeRow("8. Progress", "Good"),
            makeRow("Conduct", "Good"),
            makeRow("10. Date of Leaving", student.dateofleaving || ""),
            makeRow("11. Std Currently Studying", student.std || ""),
            makeRow("12. Reason for Leaving", student.reason || ""),
            makeRow("13. Remarks", student.status || "")
          ]
        }),
        new Paragraph(""),
        new Paragraph({
          children: [run("Certified that the above information is in accordance with the School Register.")]
        }),
        new Paragraph(""),
        new Paragraph({
          children: [run("Date: _____________        Signature: ______________")]
        })
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  res.setHeader("Content-Disposition", "attachment; filename=Leaving_Certificate.docx");
  res.send(buffer);
});

// ✅ Bonafide Certificate with Marathi Header
app.get('/api/bonafide-certificate/:regNo', async (req, res) => {
  const students = getStudents();
  const student = students.find(s => s.number === req.params.regNo);

  if (!student) return res.status(404).json({ message: 'Student not found' });

  const today = new Date();
  const formattedDate = `${today.getDate()}/${today.getMonth() + 1}/${today.getFullYear()}`;

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 8268, height: 11693 },
          margin: { top: 720, bottom: 720, left: 720, right: 720 }
        }
      },
      children: [
        // Marathi Header Box
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders: {
                    top: { style: "single", size: 2, color: "000000" },
                    bottom: { style: "single", size: 2, color: "000000" },
                    left: { style: "single", size: 2, color: "000000" },
                    right: { style: "single", size: 2, color: "000000" }
                  },
                  children: [
                    new Paragraph({
                      children: [new TextRun({ text: "मालगुंड एज्युकेशन सोसायटीचे", font: "Mangal", size: 28, bold: true })],
                      alignment: AlignmentType.CENTER
                    }),
                    new Paragraph({
                      children: [new TextRun({ text: "बळीराम पारकर विद्यालय मालगुंड", font: "Mangal", size: 28, bold: true })],
                      alignment: AlignmentType.CENTER
                    }),
                    new Paragraph({
                      children: [new TextRun({ text: "मु. पो. मालगुंड, ता. जि. रत्नागिरी", font: "Mangal", size: 24 })],
                      alignment: AlignmentType.CENTER
                    }),
                    new Paragraph({
                      children: [new TextRun({ text: "शाळा संकेतांक: २५.०८.००५    शाळा यु-डायस क्र - 27320805302", font: "Mangal", size: 22 })],
                      alignment: AlignmentType.CENTER
                    }),
                    new Paragraph({
                      children: [new TextRun({ text: "ई-मेल: bpvmalgund2020@gmail.com    मो. नं.: ९४२२३९२३७६", font: "Mangal", size: 22 })],
                      alignment: AlignmentType.CENTER
                    })
                  ]
                })
              ]
            })
          ]
        }),
        new Paragraph({
          children: [new TextRun({ text: "BONAFIDE CERTIFICATE", bold: true, size: 28 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 300 }
        }),
        new Paragraph({
          children: [new TextRun({
            text: `Certified that Kumari/Kumar ${student.name || "________"} is studying in std ${student.std || "___"} in our school during the academic year 2025-26.`,
            size: 24
          })],
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({
            text: `As per our School General Register, his/her birth date is ${student.DOB || "________"}.`,
            size: 24
          })],
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({
            text: `And his/her Caste is ${student.cast || "__________"}.`,
            size: 24
          })],
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({
            text: `(Gr. Reg No.: ${student.number || "_____"})`,
            size: 24
          })],
          spacing: { after: 300 }
        }),
        new Paragraph({ children: [new TextRun({ text: "Place: Malgund", size: 24 })] }),
        new Paragraph({
          children: [new TextRun({ text: `Date: ${formattedDate}`, size: 24 })],
          spacing: { after: 300 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "Sign & Stamp", bold: true, size: 24 })],
          alignment: AlignmentType.RIGHT
        })
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  res.setHeader("Content-Disposition", "attachment; filename=Bonafide_Certificate.docx");
  res.send(buffer);
});
// ✅ Start the server
app.listen(PORT, () => console.log(`✅ Server running at http://localhost:${PORT}`));
