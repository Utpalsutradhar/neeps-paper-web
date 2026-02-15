const express = require("express");
const multer = require("multer");
const mammoth = require("mammoth");
const fs = require("fs");
const path = require("path");

const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  TabStopType,
  TabStopPosition,
} = require("docx");

const app = express();

// ================= FILE UPLOAD =================
const upload = multer({
  dest: "uploads/",
  limits: { fileSize: 2 * 1024 * 1024 },
});

app.use(express.static("public"));
app.use(express.urlencoded({ extended: true }));

// ================= NORMALIZE =================
function normalizeText(text) {
  return text
    .replace(/\r/g, "")
    .split("\n")
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
}

// ================= ROUTE =================
app.post("/generate", upload.single("file"), async (req, res) => {

  try {

    const className = req.body.class;
    const subject = req.body.subject;

    if (!req.file) return res.send("No file uploaded.");

    if (path.extname(req.file.originalname).toLowerCase() !== ".docx") {
      fs.unlinkSync(req.file.path);
      return res.send("Only .docx files allowed.");
    }

    const result = await mammoth.extractRawText({
      path: req.file.path,
    });

    const lines = normalizeText(result.value);
    const paragraphs = [];

    // ================= HEADER =================

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "NEEPS",
            size: 48,
            font: "Times New Roman",
          }),
        ],
      })
    );

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "NORTHEAST ENGLISH PUBLIC SCHOOL",
            size: 36,
            font: "Times New Roman",
          }),
        ],
      })
    );

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "Annual Examination 2025-26",
            size: 28,
            font: "Times New Roman",
          }),
        ],
      })
    );

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: `Subject: ${subject}`,
            size: 28,
            font: "Times New Roman",
          }),
        ],
      })
    );

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: `Class: ${className}`,
            size: 28,
            font: "Times New Roman",
          }),
        ],
      })
    );

    paragraphs.push(new Paragraph(""));

    // ================= TIME & MARKS =================

    paragraphs.push(
      new Paragraph({
        children: [
          new TextRun({
            text: "Time: 3 Hrs",
            size: 28,
            font: "Times New Roman",
          }),
          new TextRun("\t"),
          new TextRun({
            text: "Full Marks: 80 Marks",
            size: 28,
            font: "Times New Roman",
          }),
        ],
        tabStops: [
          {
            type: TabStopType.RIGHT,
            position: TabStopPosition.MAX,
          },
        ],
      })
    );

    paragraphs.push(
      new Paragraph({
        children: [new TextRun(" ")],
        border: {
          bottom: {
            style: "single",
            size: 8,
            color: "000000",
          },
        },
        spacing: { after: 200 },
      })
    );

    // ================= BODY =================

    lines.forEach((line) => {

      let text = line;
      let marks = null;

      const marksMatch = text.match(/\(([^)]+)\)\s*$/);

      if (marksMatch) {
        marks = marksMatch[1];
        text = text.replace(/\(([^)]+)\)\s*$/, "").trim();
      }

      // indentation rules (simple & predictable)

      let indent = 0;

      if (/^\(?[a-z]\)?[.)]/.test(text)) indent = 400;
      if (/^\(?[ivx]+\)?[.)]/i.test(text)) indent = 800;

      if (marks) {
        paragraphs.push(
          new Paragraph({
            indent: { left: indent },
            children: [
              new TextRun({
                text: text,
                size: 28,
                font: "Times New Roman",
              }),
              new TextRun("\t"),
              new TextRun({
                text: `(${marks})`,
                size: 28,
                font: "Times New Roman",
              }),
            ],
            tabStops: [
              {
                type: TabStopType.RIGHT,
                position: TabStopPosition.MAX,
              },
            ],
          })
        );
      } else {
        paragraphs.push(
          new Paragraph({
            indent: { left: indent },
            children: [
              new TextRun({
                text: text,
                size: 28,
                font: "Times New Roman",
              }),
            ],
          })
        );
      }
    });

    paragraphs.push(new Paragraph(""));

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "***************",
            size: 28,
            font: "Times New Roman",
          }),
        ],
      })
    );

    const doc = new Document({
      sections: [{ children: paragraphs }],
    });

    const buffer = await Packer.toBuffer(doc);

    fs.unlinkSync(req.file.path);

    res.setHeader(
      "Content-Disposition",
      `attachment; filename=Formatted_${className}_${subject}.docx`
    );

    res.send(buffer);

  } catch (err) {
    console.error(err);
    res.status(500).send("Error: " + err.message);
  }
});

// ================= SERVER =================

const PORT = process.env.PORT || 3000;

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
