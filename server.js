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

// ===== File Upload Setup =====
const upload = multer({
  dest: "uploads/",
  limits: { fileSize: 2 * 1024 * 1024 }, // 2MB limit
});

app.use(express.static("public"));
app.use(express.urlencoded({ extended: true }));

// ================= PARSER =================
function parseQuestions(text) {
  const lines = text.split("\n");
  const structured = [];
  let currentQuestion = null;

  lines.forEach((rawLine) => {
    let line = rawLine.trim();
    if (!line) return;

    const marksMatch = line.match(/\(([\d×xX=+\-\s]+)\)$/);
    const marks = marksMatch ? marksMatch[1] : null;

    if (marksMatch) {
      line = line.replace(/\(([\d×xX=+\-\s]+)\)$/, "").trim();
    }

    const isMain =
      /^(\(?\d+\)?[\.\)]|\(?[A-Z]\)?[\.\)])/.test(line);

    const isSub =
      /^(\(?[a-z]\)?[\.\)])/.test(line);

    const isRoman =
      /^(\(?[ivx]+\)?[\.\)])/i.test(line);

    if (isMain) {
      currentQuestion = {
        title: line,
        marks,
        content: [],
      };
      structured.push(currentQuestion);
    } else if (currentQuestion) {
      if (isSub) {
        currentQuestion.content.push({ type: "sub", text: line });
      } else if (isRoman) {
        currentQuestion.content.push({ type: "roman", text: line });
      } else {
        currentQuestion.content.push({ type: "text", text: line });
      }
    }
  });

  return structured;
}

// ================= ROUTE =================
app.post("/generate", upload.single("file"), async (req, res) => {
  try {
    const className = req.body.class;
    const subject = req.body.subject;

    if (!req.file) {
      return res.send("No file uploaded.");
    }

    if (path.extname(req.file.originalname) !== ".docx") {
      fs.unlinkSync(req.file.path);
      return res.send("Only .docx files allowed.");
    }

    const result = await mammoth.extractRawText({
      path: req.file.path,
    });

    const structured = parseQuestions(result.value);

    const paragraphs = [];

    // ===== HEADER =====

    paragraphs.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "NEEPS",
            bold: true,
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
            bold: true,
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

    // ===== TIME & FULL MARKS =====
    paragraphs.push(
      new Paragraph({
        spacing: { after: 50 },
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

    // ===== HORIZONTAL LINE =====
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

    // ===== BODY =====
    structured.forEach((q) => {
      if (q.marks) {
        paragraphs.push(
          new Paragraph({
            children: [
              new TextRun({
                text: q.title,
                size: 28,
                font: "Times New Roman",
              }),
              new TextRun("\t"),
              new TextRun({
                text: `(${q.marks})`,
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
            children: [
              new TextRun({
                text: q.title,
                size: 28,
                font: "Times New Roman",
              }),
            ],
          })
        );
      }

      q.content.forEach((item) => {
        let indent = 0;
        if (item.type === "sub") indent = 400;
        if (item.type === "roman") indent = 800;

        paragraphs.push(
          new Paragraph({
            indent: { left: indent },
            children: [
              new TextRun({
                text: item.text,
                size: 28,
                font: "Times New Roman",
              }),
            ],
          })
        );
      });

      paragraphs.push(new Paragraph(""));
    });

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
    res.send("Error: " + err.message);
  }
});

// ===== SERVER START =====
const PORT = process.env.PORT || 3000;

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
