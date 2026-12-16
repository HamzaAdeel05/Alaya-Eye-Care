import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";

export const DOCX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const EXAMINATIONS = ["VISION", "MG", "EOM", "ORTHO", "TENSION", "ANT SEGMENT", "DISC", "MACULA", "PERIPHERY"];

// XML 1.0 excludes most C0 controls, unpaired UTF-16 surrogates, and U+FFFE/U+FFFF.
export function sanitizeDocxText(value) {
  return String(value ?? "")
    .replace(/\r\n?/g, "\n")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu, "");
}

function textLines(value, fallback = "—") {
  const safeText = sanitizeDocxText(value).trim();
  return (safeText || fallback).split("\n");
}

function lineParagraphs(value, options = {}, fallback = "—") {
  const { run, ...paragraphOptions } = options;
  return textLines(value, fallback).map((line) => new Paragraph({
    ...paragraphOptions,
    children: [new TextRun({ text: line || " ", ...run })],
  }));
}

function wordCell(value, { header = false } = {}) {
  return new TableCell({
    width: { size: 3120, type: WidthType.DXA },
    shading: header ? { fill: "EEF3F7" } : undefined,
    margins: { top: 90, bottom: 90, left: 110, right: 110 },
    borders: Object.fromEntries(["top", "bottom", "left", "right"].map((side) => [side, { style: BorderStyle.SINGLE, size: 4, color: "D9E1E7" }])),
    children: lineParagraphs(value, {
      alignment: header ? AlignmentType.CENTER : AlignmentType.LEFT,
      run: { bold: header, size: header ? 20 : 19, color: header ? "20374A" : "283642" },
    }),
  });
}

export function createPatientReportDocument(data, logoData = null) {
  const patientName = sanitizeDocxText(data.patientName).trim();
  const age = sanitizeDocxText(data.age).trim();
  const date = sanitizeDocxText(data.date).trim();
  const exam = Object.fromEntries(EXAMINATIONS.map((heading) => [heading, {
    left: sanitizeDocxText(data.exam?.[heading]?.left),
    right: sanitizeDocxText(data.exam?.[heading]?.right),
  }]));
  const rows = [new TableRow({ children: [
    wordCell("Left Eye", { header: true }),
    wordCell("Examination", { header: true }),
    wordCell("Right Eye", { header: true }),
  ] })];

  EXAMINATIONS.forEach((heading) => rows.push(new TableRow({ children: [
    wordCell(exam[heading].left),
    wordCell(heading, { header: true }),
    wordCell(exam[heading].right),
  ] })));

  const section = (title, value) => [
    new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 220, after: 70 }, children: [new TextRun(title)] }),
    ...lineParagraphs(value, { spacing: { after: 35 } }),
  ];
  const medicines = Array.isArray(data.medicines) ? data.medicines : [];
  const medicationParagraphs = medicines.length
    ? medicines.flatMap((medicine) => lineParagraphs(medicine?.name, {
      bullet: { level: 0 },
      indent: { left: 360, hanging: 180 },
      spacing: { after: 35 },
    }))
    : [new Paragraph("—")];

  return new Document({
    creator: "Dr. Arslan · Alaya Eye Care",
    title: `Patient Examination Report - ${patientName || "Patient"}`,
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 900, left: 1000, right: 1000 } } },
      children: [
        new Paragraph({ alignment: AlignmentType.LEFT, spacing: { after: 100 }, children: [logoData
          ? new ImageRun({ data: logoData, transformation: { width: 108, height: 104 } })
          : new TextRun({ text: "CLINIC LOGO", bold: true, color: "42667E", size: 18 })] }),
        new Paragraph({ style: "Subtitle", spacing: { after: 80 }, children: [new TextRun({ text: "PATIENT EXAMINATION REPORT", bold: true, color: "42667E", size: 18 })] }),
        new Paragraph({ heading: HeadingLevel.TITLE, spacing: { after: 40 }, children: [new TextRun("Dr. Arslan")] }),
        new Paragraph({ spacing: { after: 240 }, children: [new TextRun("Alaya Eye Care · Ophthalmology")] }),
        new Paragraph({ children: [
          new TextRun({ text: "Patient Name: ", bold: true }), new TextRun(patientName || "—"),
          new TextRun({ text: "     Age: ", bold: true }), new TextRun(age ? `${age} years` : "—"),
        ] }),
        new Paragraph({ spacing: { after: 220 }, children: [new TextRun({ text: "Date: ", bold: true }), new TextRun(date || "—")] }),
        new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { after: 90 }, children: [new TextRun("Eye Examination")] }),
        new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [3120, 3120, 3120], rows }),
        ...section("Complaint Of", data.complaint),
        ...section("Diagnosis", data.diagnosis),
        ...section("Plan", data.plan),
        new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 220, after: 70 }, children: [new TextRun("Medication")] }),
        ...medicationParagraphs,
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 420 }, children: [new TextRun({ text: "Dr. Arslan · Alaya Eye Care  |  Confidential patient record", size: 16, color: "667784" })] }),
      ],
    }],
  });
}

export async function createPatientReportBlob(data, providedLogoData = null) {
  let logoData = providedLogoData;
  if (logoData === null && typeof window !== "undefined") {
    try {
      const response = await window.fetch("/alaya-eye-care-logo.png");
      if (response.ok) logoData = new Uint8Array(await response.arrayBuffer());
    } catch {
      // Keep document generation available when an optional logo asset cannot be loaded.
    }
  }
  const blob = await Packer.toBlob(createPatientReportDocument(data, logoData));
  if (blob.type !== DOCX_MIME_TYPE) {
    return new Blob([await blob.arrayBuffer()], { type: DOCX_MIME_TYPE });
  }
  return blob;
}
