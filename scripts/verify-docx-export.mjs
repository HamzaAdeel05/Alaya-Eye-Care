import { readFile, rm, writeFile } from "node:fs/promises";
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
  const logoData = new Uint8Array(await readFile(new URL("../public/alaya-eye-care-logo.png", import.meta.url)));
  const generatedBlob = await createPatientReportBlob(data, logoData);
  if (generatedBlob.type !== DOCX_MIME_TYPE) throw new Error(`Unexpected download MIME type: ${generatedBlob.type}`);

  const bytes = await Packer.toBuffer(createPatientReportDocument(data, logoData));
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
required = ["Amina O’Neil & Sons <Clinic>", "42 years", "2026-12-17", "Dr. Arslan", "Alaya Eye Care", "Left Eye", "Examination", "Right Eye", "VISION", "MG", "EOM", "ORTHO", "TENSION", "ANT SEGMENT", "DISC", "MACULA", "PERIPHERY", "Blurred vision", "Headache after reading", "Refractive error — bilateral", "Rule out dry eye", "Use prescribed drops & return in 2 weeks", "Avoid driving if vision is blurred", "Artificial tears 0.5% — 1 drop OU, four times daily", "Lubricant gel & warm compresses at bedtime", "Vitamin B₂ (riboflavin)"]
for value in required:
    assert value in text, "Missing generated content: " + value
assert len(document.findall(".//w:tbl", ns)) == 1, "Expected one eye examination table"
assert len(document.findall(".//w:tbl/w:tr", ns)) == 10, "Expected a header and all nine examination rows"
assert len(document.findall(".//w:numPr", ns)) == 3, "Expected three medication bullet paragraphs"
assert len(document.findall(".//w:drawing", ns)) == 1, "Expected the supplied clinic logo image in the Word document"
assert "word/media/image1.png" in package_names, "Expected the clinic logo image asset in the DOCX package"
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
