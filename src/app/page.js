"use client";

import { useEffect, useMemo, useState } from "react";
import Image from "next/image";
import { createPatientReportBlob } from "./report-docx.mjs";

const EXAMINATIONS = [
  "VISION",
  "MG",
  "EOM",
  "ORTHO",
  "TENSION",
  "ANT SEGMENT",
  "DISC",
  "MACULA",
  "PERIPHERY",
];
const PRESCRIPTION_FIELDS = ["SPHERE", "CYLINDER", "AXIS", "VISION"];
const PRESCRIPTION_RANGES = ["distant", "near"];
// Keep the clinic logo in /public so the same replaceable asset works in the
// website header and the print-only report.
const CLINIC_LOGO_SRC = "/alaya-eye-care-logo.png";

const emptyExam = () => Object.fromEntries(EXAMINATIONS.map((item) => [item, { left: "", right: "" }]));
const emptyPrescriptionEye = () => Object.fromEntries(PRESCRIPTION_RANGES.map((range) => [range, Object.fromEntries(PRESCRIPTION_FIELDS.map((field) => [field, ""]))]));
const todayLocal = () => {
  const date = new Date();
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
};
const initialData = () => ({
  patientName: "",
  age: "",
  date: "",
  exam: emptyExam(),
  complaint: "",
  diagnosis: "",
  plan: "",
  medicines: [],
  glassesPrescription: { right: emptyPrescriptionEye(), left: emptyPrescriptionEye() },
});

function formatDate(value) {
  if (!value) return "—";
  const [year, month, day] = value.split("-").map(Number);
  return new Intl.DateTimeFormat("en", { day: "numeric", month: "long", year: "numeric" }).format(new Date(year, month - 1, day));
}

function ReportSection({ title, children }) {
  return (
    <section className="report-section">
      <h3>{title}</h3>
      <div className="report-copy">{children || <span className="report-empty">—</span>}</div>
    </section>
  );
}

function ClinicLogo({ variant = "header" }) {
  return (
    <span className={`clinic-logo-slot ${variant === "report" ? "report-logo" : "header-logo"}`} aria-label={CLINIC_LOGO_SRC ? "Alaya Eye Care logo" : "Clinic logo placeholder"}>
      {CLINIC_LOGO_SRC ? <Image src={CLINIC_LOGO_SRC} alt="Alaya Eye Care" width={450} height={400} unoptimized /> : <span className="clinic-logo-fallback">CLINIC<br />LOGO</span>}
    </span>
  );
}

function PrescriptionTable({ side, value, editable = false, onChange }) {
  const eye = side.toLowerCase();
  return (
    <div className="prescription-block">
      <h4>{side}</h4>
      <div className={editable ? "prescription-table-scroll" : "prescription-report-table-wrap"}>
        <table className={`prescription-table${editable ? " prescription-input-table" : ""}`}>
          <thead><tr><th scope="col">Distance / Near</th>{PRESCRIPTION_FIELDS.map((field) => <th scope="col" key={field}>{field}</th>)}</tr></thead>
          <tbody>{PRESCRIPTION_RANGES.map((range) => (
            <tr key={range}>
              <th scope="row">{range.toUpperCase()}</th>
              {PRESCRIPTION_FIELDS.map((field) => (
                <td key={field}>{editable
                  ? <input aria-label={`${side} ${range} ${field.toLowerCase()}`} value={value?.[range]?.[field] ?? ""} onChange={(event) => onChange(eye, range, field, event.target.value)} />
                  : value?.[range]?.[field] || "—"}</td>
              ))}
            </tr>
          ))}</tbody>
        </table>
      </div>
    </div>
  );
}

function Report({ data }) {
  return (
    <article className="report-sheet" id="print-report" aria-label="Patient examination report">
      <section className="patient-summary" aria-label="Patient details">
        <div><span>PATIENT NAME</span><strong>{data.patientName.trim() || "—"}</strong></div>
        <div><span>AGE</span><strong>{data.age ? `${data.age} years` : "—"}</strong></div>
        <div><span>DATE</span><strong>{formatDate(data.date)}</strong></div>
      </section>

      <section className="report-examination">
        <div className="report-section-heading"><h3>Eye Examination</h3><span>CLINICAL FINDINGS</span></div>
        <table className="report-table">
          <thead><tr><th>Left Eye</th><th>Examination</th><th>Right Eye</th></tr></thead>
          <tbody>{EXAMINATIONS.map((item) => (
            <tr key={item}><td>{data.exam[item].left || "—"}</td><th scope="row">{item}</th><td>{data.exam[item].right || "—"}</td></tr>
          ))}</tbody>
        </table>
      </section>

      <ReportSection title="Complaint Of">{data.complaint}</ReportSection>
      <ReportSection title="Diagnosis">{data.diagnosis}</ReportSection>
      <ReportSection title="Plan">{data.plan}</ReportSection>
      <section className="report-section medication-report">
        <h3>Medication</h3>
        {data.medicines.length ? <ul>{data.medicines.map((medicine) => <li key={medicine.id}>{medicine.name || "—"}</li>)}</ul> : <div className="report-copy"><span className="report-empty">—</span></div>}
      </section>
      <section className="report-section glasses-report">
        <h3>Glasses Prescription</h3>
        <PrescriptionTable side="RIGHT" value={data.glassesPrescription?.right} />
        <PrescriptionTable side="LEFT" value={data.glassesPrescription?.left} />
      </section>
    </article>
  );
}

export default function Home() {
  const [data, setData] = useState(initialData);
  const [medicineDraft, setMedicineDraft] = useState("");
  const [notice, setNotice] = useState("");
  const patientProgress = useMemo(() => [data.patientName.trim(), data.age, data.complaint.trim() || data.diagnosis.trim() || data.plan.trim()].filter(Boolean).length, [data]);

  useEffect(() => {
    try {
      const savedTheme = window.localStorage.getItem("alaya-eye-care-theme");
      if (savedTheme === "light" || savedTheme === "dark") document.documentElement.dataset.theme = savedTheme;
    } catch {
      // The theme toggle still works for this session when browser storage is unavailable.
    }
  }, []);

  function updateField(field, value) { setData((current) => ({ ...current, date: current.date || todayLocal(), [field]: value })); }
  function updateExam(item, side, value) {
    setData((current) => ({ ...current, exam: { ...current.exam, [item]: { ...current.exam[item], [side]: value } } }));
  }
  function updatePrescription(side, range, field, value) {
    setData((current) => ({
      ...current,
      glassesPrescription: {
        ...current.glassesPrescription,
        [side]: {
          ...current.glassesPrescription[side],
          [range]: { ...current.glassesPrescription[side][range], [field]: value },
        },
      },
    }));
  }
  function addMedicine(event) {
    event?.preventDefault();
    const name = medicineDraft.trim();
    if (!name) return;
    setData((current) => ({ ...current, date: current.date || todayLocal(), medicines: [...current.medicines, { id: `${Date.now()}-${Math.random()}`, name }] }));
    setMedicineDraft("");
  }
  function editMedicine(id, name) { setData((current) => ({ ...current, medicines: current.medicines.map((medicine) => medicine.id === id ? { ...medicine, name } : medicine) })); }
  function removeMedicine(id) { setData((current) => ({ ...current, medicines: current.medicines.filter((medicine) => medicine.id !== id) })); }
  function resetForm() {
    if (!window.confirm("Clear this report and start a new one?")) return;
    setData({ ...initialData(), date: todayLocal() }); setMedicineDraft(""); setNotice("A new report is ready.");
  }
  async function handleDownload() {
    try {
      const reportData = { ...data, date: data.date || todayLocal() };
      setData(reportData);
      const blob = await createPatientReportBlob(reportData);
      const safeName = (reportData.patientName.trim() || "patient").replace(/[^a-z0-9-_]+/gi, "-").replace(/^-|-$/g, "");
      const url = URL.createObjectURL(blob);
      const link = window.document.createElement("a");
      link.href = url;
      link.download = `Dr-Arslan-Report-${safeName || "patient"}.docx`;
      link.style.display = "none";
      window.document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
      setNotice("Word document downloaded.");
    } catch {
      setNotice("The document could not be created. Please try again.");
    }
  }
  function handlePrint() {
    if (!data.date) {
      setData((current) => ({ ...current, date: todayLocal() }));
      window.setTimeout(() => window.print(), 100);
      return;
    }
    window.print();
  }

  function toggleTheme() {
    const nextTheme = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
    document.documentElement.dataset.theme = nextTheme;
    try { window.localStorage.setItem("alaya-eye-care-theme", nextTheme); } catch { /* Session-only theme is still applied. */ }
  }

  return (
    <main className="app-shell">
      <header className="topbar screen-only">
        <a className="brand-lockup" href="#top" aria-label="Dr. Arslan at Alaya Eye Care report generator home">
          <ClinicLogo />
          <span><strong>ALAYA</strong><small>EYE CARE</small></span>
        </a>
        <div className="topbar-center"><span>CLINICAL DOCUMENTATION</span><i />Patient report</div>
        <div className="topbar-actions">
          <button className="theme-toggle" type="button" onClick={toggleTheme} aria-label="Toggle light and dark mode" title="Toggle light and dark mode">
            <svg className="theme-moon" viewBox="0 0 24 24" aria-hidden="true"><path d="M20.1 15.4A8.6 8.6 0 0 1 8.6 3.9 8.7 8.7 0 1 0 20.1 15.4Z" /></svg>
            <svg className="theme-sun" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="4" /><path d="M12 2v2m0 16v2M4.93 4.93l1.42 1.42m11.3 11.3 1.42 1.42M2 12h2m16 0h2M4.93 19.07l1.42-1.42m11.3-11.3 1.42-1.42" /></svg>
          </button>
          <button className="text-button" type="button" onClick={resetForm}>New report <span aria-hidden="true">↗</span></button>
        </div>
      </header>

      <section className="workspace screen-only" id="top">
        <div className="form-column">
          <div className="page-intro">
            <div className="eyebrow">OPHTHALMOLOGY · PATIENT RECORD</div>
            <h1>Examination report</h1>
            <p>Enter the patient and examination details for a printable, downloadable report.</p>
          </div>

          <section className="form-section patient-section">
            <div className="section-title"><span className="section-index">01</span><div><h2>Patient information</h2><p>Basic details for this visit</p></div></div>
            <div className="patient-fields">
              <label className="field patient-name-field"><span>Patient name</span><input autoComplete="off" placeholder="Enter full name" value={data.patientName} onChange={(event) => updateField("patientName", event.target.value)} /></label>
              <label className="field age-field"><span>Age</span><div className="input-with-unit"><input type="number" min="0" max="130" placeholder="—" value={data.age} onChange={(event) => updateField("age", event.target.value)} /><span>years</span></div></label>
              <div className="field date-field"><span>Date</span><div className="date-value"><span className="calendar-icon" aria-hidden="true">▦</span>{formatDate(data.date)}</div><small>Automatically set to today</small></div>
            </div>
          </section>

          <section className="form-section exam-section">
            <div className="section-title"><span className="section-index">02</span><div><h2>Eye examination</h2><p>Record findings for each eye</p></div><span className="section-side-note">TAB THROUGH TO ENTER FINDINGS</span></div>
            <div className="exam-table-wrap"><table className="exam-table"><thead><tr><th scope="col">Left eye</th><th scope="col">Examination</th><th scope="col">Right eye</th></tr></thead>
              <tbody>{EXAMINATIONS.map((item) => <tr key={item}><td><input aria-label={`${item}, left eye`} placeholder="—" value={data.exam[item].left} onChange={(event) => updateExam(item, "left", event.target.value)} /></td><th scope="row">{item}</th><td><input aria-label={`${item}, right eye`} placeholder="—" value={data.exam[item].right} onChange={(event) => updateExam(item, "right", event.target.value)} /></td></tr>)}</tbody>
            </table></div>
          </section>

          <section className="form-section clinical-section">
            <div className="section-title"><span className="section-index">03</span><div><h2>Clinical notes</h2><p>Document the visit and next steps</p></div></div>
            <div className="clinical-fields">
              <label className="field"><span>Complaint of</span><textarea rows="3" placeholder="Describe the patient's symptoms or reason for visit…" value={data.complaint} onChange={(event) => updateField("complaint", event.target.value)} /></label>
              <label className="field"><span>Diagnosis</span><textarea rows="3" placeholder="Enter the clinical diagnosis…" value={data.diagnosis} onChange={(event) => updateField("diagnosis", event.target.value)} /></label>
              <label className="field"><span>Plan</span><textarea rows="3" placeholder="Treatment, follow-up, or management plan…" value={data.plan} onChange={(event) => updateField("plan", event.target.value)} /></label>
            </div>
          </section>

          <section className="form-section medication-section">
            <div className="section-title"><span className="section-index">04</span><div><h2>Medication</h2><p>Add prescriptions in the order they were written</p></div></div>
            <form className="medicine-entry" onSubmit={addMedicine}><label className="field"><span className="sr-only">Medicine</span><input placeholder="Medicine name, dosage, instructions" value={medicineDraft} onChange={(event) => setMedicineDraft(event.target.value)} /></label><button className="add-button" type="submit"><span aria-hidden="true">+</span> Add medicine</button></form>
            {data.medicines.length > 0 ? <ol className="medicine-list">{data.medicines.map((medicine, index) => <li key={medicine.id}><span className="medicine-bullet">{String(index + 1).padStart(2, "0")}</span><input aria-label={`Medicine ${index + 1}`} value={medicine.name} onChange={(event) => editMedicine(medicine.id, event.target.value)} /><button className="remove-button" type="button" aria-label={`Remove ${medicine.name || `medicine ${index + 1}`}`} onClick={() => removeMedicine(medicine.id)}>Remove</button></li>)}</ol> : <div className="medicine-empty">Medicines you add will appear here in order.</div>}
          </section>

          <section className="form-section glasses-section">
            <div className="section-title"><span className="section-index">05</span><div><h2>Glasses Prescription</h2><p>Enter prescription values for each eye</p></div></div>
            <div className="prescription-input-stack">
              <PrescriptionTable side="RIGHT" value={data.glassesPrescription.right} editable onChange={updatePrescription} />
              <PrescriptionTable side="LEFT" value={data.glassesPrescription.left} editable onChange={updatePrescription} />
            </div>
          </section>

          <div className="action-dock screen-only"><div className="dock-status"><span>{patientProgress === 3 ? "READY TO GENERATE" : "DRAFT REPORT"}</span><p>Patient details and clinical notes update as you work</p></div><div className="dock-buttons"><button className="print-button" type="button" onClick={handlePrint}><span aria-hidden="true">▧</span> Print report</button><button className="download-button" type="button" onClick={handleDownload}>Download Word document <span aria-hidden="true">↓</span></button></div>{notice && <div className="dock-notice" role="status">{notice}</div>}</div>
          <div className="form-footer screen-only"><span><span className="privacy-dot" /> Information stays in this browser session</span><button className="text-button reset-link" type="button" onClick={resetForm}>Clear form</button></div>
        </div>
      </section>
      <div className="print-only"><Report data={data} /></div>
    </main>
  );
}
