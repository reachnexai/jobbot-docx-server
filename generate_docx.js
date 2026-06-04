// DOCX Generator — called by Make.com webhook
// Input: tailored resume JSON from Claude API
// Output: base64 DOCX

const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, BorderStyle, LevelFormat, TabStopType
} = require('docx');

const COLORS = {
  darkGray: "1A1A1A", midGray: "444444",
  lightGray: "666666", ruleLine: "BBBBBB", accent: "1A1A2E"
};

function rule(before = 80, after = 50) {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.ruleLine } },
    spacing: { before, after }, children: []
  });
}

function secHead(text) {
  return new Paragraph({
    spacing: { before: 110, after: 45 },
    children: [new TextRun({ text: text.toUpperCase(), bold: true, size: 18, font: "Arial", color: COLORS.accent, characterSpacing: 40 })]
  });
}

function job(title, company, date) {
  return new Paragraph({
    tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
    spacing: { before: 110, after: 18 },
    children: [
      new TextRun({ text: title, bold: true, size: 19, font: "Arial", color: COLORS.darkGray }),
      new TextRun({ text: "  " + company, size: 18, font: "Arial", color: COLORS.midGray }),
      new TextRun({ text: "\t", size: 18 }),
      new TextRun({ text: date, size: 17, font: "Arial", color: COLORS.lightGray, italics: true }),
    ]
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 16, after: 16 },
    children: [new TextRun({ text, size: 18, font: "Arial", color: COLORS.darkGray })]
  });
}

function skillLine(label, items) {
  return new Paragraph({
    spacing: { before: 26, after: 26 },
    children: [
      new TextRun({ text: label + ": ", bold: true, size: 18, font: "Arial", color: COLORS.darkGray }),
      new TextRun({ text: items, size: 18, font: "Arial", color: COLORS.midGray }),
    ]
  });
}

async function generateDocx(data) {
  // data = { jobTitle, company, tailoredSummary, tailoredBullets: {roleIndex: [bullets]}, emphasizedSkills, coverLetter }
  const base = require('./resume_base');

  const expChildren = [];
  base.experience.forEach((exp, i) => {
    expChildren.push(job(exp.title, exp.company, exp.date));
    const bullets = (data.tailoredBullets && data.tailoredBullets[i]) ? data.tailoredBullets[i] : exp.bullets;
    bullets.forEach(b => expChildren.push(bullet(b)));
  });

  const skillChildren = [];
  const skills = data.emphasizedSkills || base.skills;
  Object.entries(skills).forEach(([k, v]) => skillChildren.push(skillLine(k, v)));

  const doc = new Document({
    numbering: {
      config: [{
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 380, hanging: 240 } } } }]
      }]
    },
    styles: { default: { document: { run: { font: "Arial", size: 18, color: COLORS.darkGray } } } },
    sections: [{
      properties: {
        page: { size: { width: 12240, height: 15840 }, margin: { top: 720, right: 1080, bottom: 720, left: 1080 } }
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { before: 0, after: 28 },
          children: [new TextRun({ text: base.name, bold: true, size: 36, font: "Arial", color: COLORS.accent })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { before: 0, after: 22 },
          children: [new TextRun({ text: data.jobTitle || base.title, bold: true, size: 19, font: "Arial", color: COLORS.midGray })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER, spacing: { before: 0, after: 28 },
          children: [new TextRun({ text: `${base.contact.location}  |  ${base.contact.phone}  |  ${base.contact.email}  |  ${base.contact.linkedin}`, size: 17, font: "Arial", color: COLORS.lightGray })]
        }),
        rule(50, 50),
        secHead("Professional Summary"),
        rule(35, 45),
        new Paragraph({
          spacing: { before: 45, after: 45 },
          children: [new TextRun({ text: data.tailoredSummary || base.summary, size: 18, font: "Arial", color: COLORS.darkGray })]
        }),
        rule(45, 45),
        secHead("Core Competencies"),
        rule(35, 35),
        ...skillChildren,
        rule(45, 45),
        secHead("Professional Experience"),
        rule(35, 35),
        ...expChildren,
        rule(45, 45),
        secHead("Education and Certifications"),
        rule(35, 35),
        ...base.education.map(e => new Paragraph({
          spacing: { before: 26, after: 24 },
          children: [
            new TextRun({ text: e.degree + "  |  ", bold: true, size: 18, font: "Arial", color: COLORS.darkGray }),
            new TextRun({ text: e.school + (e.year ? "  |  " + e.year : ""), size: 17, font: "Arial", color: COLORS.lightGray }),
          ]
        }))
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  return buffer.toString('base64');
}

module.exports = { generateDocx };

// Post-process fix: add fontTable relationship reference
async function fixAndFinalize(buffer) {
  const fs = require('fs');
  const path = require('path');
  const os = require('os');
  const { execSync } = require('child_process');
  
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'docx-'));
  const rawPath = path.join(tmpDir, 'raw.docx');
  const unpackDir = path.join(tmpDir, 'unpacked');
  const outPath = path.join(tmpDir, 'final.docx');
  
  fs.writeFileSync(rawPath, buffer);
  execSync(`python3 /mnt/skills/public/docx/scripts/office/unpack.py ${rawPath} ${unpackDir}/`);
  
  const relsPath = path.join(unpackDir, 'word/_rels/document.xml.rels');
  let rels = fs.readFileSync(relsPath, 'utf8');
  if (!rels.includes('fontTable')) {
    rels = rels.replace('</Relationships>', '  <Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>\n</Relationships>');
    fs.writeFileSync(relsPath, rels);
  }
  
  execSync(`python3 /mnt/skills/public/docx/scripts/office/pack.py ${unpackDir}/ ${outPath} --original ${rawPath}`);
  const finalBuffer = fs.readFileSync(outPath);
  
  // cleanup
  fs.rmSync(tmpDir, { recursive: true });
  return finalBuffer.toString('base64');
}

// Override generateDocx to include fix
const _originalGenerate = generateDocx;
module.exports = { 
  generateDocx: async (data) => {
    const base64 = await _originalGenerate(data);
    const buf = Buffer.from(base64, 'base64');
    return await fixAndFinalize(buf);
  }
};
