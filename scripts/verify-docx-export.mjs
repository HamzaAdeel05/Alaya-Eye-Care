import { rm, writeFile } from "node:fs/promises";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { Packer } from "docx";
import {
  createPatientReportBlob,
  createPatientReportDocument,
  DOCX_MIME_TYPE,
  sanitizeDocxText,
} from "../src/app/report-docx.mjs";

const output = fileURLToPath(new URL("../.docx-export-verification.docx", import.meta.url));
const headings = ["VISION", "MG", "EOM", "ORTHO", "TENSION", "ANT SEGMENT", "DISC", "MACULA", "PERIPHERY"];
const exam = Object.fromEntries(headings.map((heading) => [heading, { left: "20/20 & clear", right: "20/40 < corrected" }]));
const data = {
  patientName: "Amina O’Neil & Sons <Clinic>\u0001",
  age: "42",
  date: "2026-12-17",
  exam,
  complaint: "Blurred vision\nHeadache after reading\u0007",
  diagnosis: "Refractive error — bilateral\nRule out dry eye",
  plan: "Use prescribed drops & return in 2 weeks\nAvoid driving if vision is blurred",
  medicines: [
    { name: "Artificial tears 0.5% — 1 drop OU, four times daily" },
    { name: "Lubricant gel & warm compresses at bedtime" },
    { name: "Vitamin B₂ (riboflavin)" },
  ],
};

try {
  data.glassesPrescription = {
    right: { distant: { SPHERE: "-1.25", CYLINDER: "-0.50", AXIS: "180", VISION: "20/20" }, near: { SPHERE: "+1.00", CYLINDER: "-0.25", AXIS: "090", VISION: "N6" } },
    left: { distant: { SPHERE: "-0.75", CYLINDER: "-0.25", AXIS: "170", VISION: "20/25" }, near: { SPHERE: "+1.25", CYLINDER: "-0.50", AXIS: "080", VISION: "N5" } },
  };
  const generatedBlob = await createPatientReportBlob(data);
  if (generatedBlob.type !== DOCX_MIME_TYPE) throw new Error(`Unexpected download MIME type: ${generatedBlob.type}`);

  const bytes = await Packer.toBuffer(createPatientReportDocument(data));
  await writeFile(output, bytes);

  const python = String.raw`
import sys, zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile(sys.argv[1]) as package:
    assert package.testzip() is None, "ZIP CRC validation failed"
    package_names = package.namelist()
    parts = [name for name in package_names if name.endswith(".xml") or name.endswith(".rels")]
    for name in parts:
        ET.fromstring(package.read(name))
    document = ET.fromstring(package.read("word/document.xml"))
ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
text = "\n".join(node.text or "" for node in document.findall(".//w:t", ns))
required = ["Amina O’Neil & Sons <Clinic>", "42 years", "2026-12-17", "Left Eye", "Examination", "Right Eye", "VISION", "MG", "EOM", "ORTHO", "TENSION", "ANT SEGMENT", "DISC", "MACULA", "PERIPHERY", "Blurred vision", "Headache after reading", "Refractive error — bilateral", "Rule out dry eye", "Use prescribed drops & return in 2 weeks", "Avoid driving if vision is blurred", "Artificial tears 0.5% — 1 drop OU, four times daily", "Lubricant gel & warm compresses at bedtime", "Vitamin B₂ (riboflavin)", "Glasses Prescription", "RIGHT", "LEFT", "Distance / Near", "SPHERE", "CYLINDER", "AXIS", "DISTANT", "NEAR", "-1.25", "-0.50", "180", "20/20", "+1.00", "N6", "-0.75", "-0.25", "170", "20/25", "+1.25", "-0.50", "080", "N5"]
for value in required:
    assert value in text, "Missing generated content: " + value
tables = document.findall(".//w:tbl", ns)
assert len(tables) == 3, "Expected exam plus separate right and left prescription tables"
assert len(document.findall(".//w:tbl/w:tr", ns)) == 16, "Expected the exam rows plus three rows per prescription table"
for prescription_table in tables[1:]:
    prescription_rows = prescription_table.findall("w:tr", ns)
    assert len(prescription_rows) == 3, "Each prescription table must have a header and distant/near rows"
    assert all(len(row.findall("w:tc", ns)) == 5 for row in prescription_rows), "Each prescription table must have five columns"
assert len(document.findall(".//w:numPr", ns)) == 3, "Expected three medication bullet paragraphs"
assert len(document.findall(".//w:drawing", ns)) == 0, "The DOCX report must not insert duplicate letterhead branding"
assert "Dr. Arslan" not in text and "Alaya Eye Care" not in text, "Duplicate clinic heading must be absent"
section = document.find(".//w:sectPr", ns)
page_margin = section.find("w:pgMar", ns)
assert page_margin is not None
assert page_margin.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}top") == "3850"
assert page_margin.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bottom") == "1815"
for column in document.findall(".//w:tblGrid/w:gridCol", ns):
    assert column.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w").isdigit(), "Table grid widths must be integer DXA values"
for cell_width in document.findall(".//w:tcPr/w:tcW", ns):
    assert cell_width.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w").isdigit(), "Table cell widths must be integer DXA values"
    assert cell_width.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type") == "dxa", "Table cell width type must be DXA"
print("Valid DOCX ZIP; parsed", len(parts), "XML/relationship parts; all fields, multiline notes, table rows, bullet medicines, and integer table widths present.")
`;
  execFileSync("python", ["-c", python, output], { stdio: "inherit" });

  if (sanitizeDocxText("ok\u0001bad") !== "okbad") throw new Error("XML control-character sanitization failed");
  console.log(`Blob MIME and size verified: ${generatedBlob.type}, ${generatedBlob.size} bytes.`);
} finally {
  if (process.env.KEEP_DOCX_VERIFICATION !== "1") await rm(output, { force: true });
}
