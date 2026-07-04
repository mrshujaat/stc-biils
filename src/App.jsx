import { useState, useCallback } from "react";
import * as XLSX from "xlsx";
import * as pdfjsLib from "pdfjs-dist";

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  "pdfjs-dist/build/pdf.worker.min.mjs",
  import.meta.url
).toString();

const SITE_RULES = [
  { key: "AIIC",      keywords: ["AIIC"] },
  { key: "ARA",       keywords: ["ABETONG", "AL RASHID", "AL RASHED", "RASHED"] },
  { key: "DEYAR",     keywords: ["DIYAR", "DEYAR"] },
  { key: "ARAN",      keywords: ["ARAN"] },
  { key: "CALO",      keywords: ["CALO"] },
  { key: "NSH",       keywords: ["NSH"] },
  { key: "QABANI",    keywords: ["QABANI", "QABBANI"] },
  { key: "STAFF SIM", keywords: ["MOBILE", "SIM CARD", "SIM"] },
];

function classifyBill(name) {
  const upper = name.toUpperCase();
  for (const rule of SITE_RULES) {
    if (rule.keywords.some((kw) => upper.includes(kw))) return rule.key;
  }
  return "OTHER";
}

function isArabic(str) {
  return /[\u0600-\u06FF]/.test(str);
}

async function extractBillsFromPdf(file) {
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

  // Build ordered lines across ALL pages
  const allLines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();

    const lineMap = {};
    for (const item of content.items) {
      const text = item.str.trim();
      if (!text || isArabic(text)) continue;
      const x = item.transform[4];
      const y = Math.round(item.transform[5]);
      if (x > 400) continue; // skip right-side Arabic column
      const key = y;
      if (!lineMap[key]) lineMap[key] = [];
      lineMap[key].push({ x, text });
    }

    // Sort lines top-to-bottom (PDF y increases upward, so descending y = top-to-bottom)
    const sortedYs = Object.keys(lineMap).map(Number).sort((a, b) => b - a);
    for (const y of sortedYs) {
      const lineText = lineMap[y]
        .sort((a, b) => a.x - b.x)
        .map(t => t.text)
        .join(" ")
        .replace(/\s+/g, " ")
        .trim();
      if (lineText) allLines.push(lineText);
    }
  }

  // Parse bills — key insight: amount/date can be on the NEXT line after the label
  const bills = [];
  let current = {};
  let i = 0;

  const skipLabels = /^(Due|Original|Payment|VAT|Current|STC|Summary|Time|Level|almu|800)/i;

  while (i < allLines.length) {
    const line = allLines[i];

    // "Name VALUE" on same line
    const nameInline = line.match(/^Name\s+(.+)/);
    if (nameInline) {
      if (current.name && current.amount !== undefined) bills.push({ ...current });
      current = { name: nameInline[1].trim() };
      i++; continue;
    }

    // "Name" alone — value is next line
    if (line.trim() === "Name") {
      const next = allLines[i + 1] || "";
      if (next && !skipLabels.test(next) && !/^\d/.test(next)) {
        if (current.name && current.amount !== undefined) bills.push({ ...current });
        current = { name: next.trim() };
        i += 2; continue;
      }
    }

    // "Due Date 2026-xx-xx" on same line
    const dateInline = line.match(/^Due\s+Date\s+(\d{4}-\d{2}-\d{2})/);
    if (dateInline && current.name) {
      current.date = dateInline[1];
      i++; continue;
    }

    // "Due Date" alone — date is next line
    if (/^Due\s+Date$/.test(line)) {
      const next = allLines[i + 1] || "";
      const dm = next.match(/(\d{4}-\d{2}-\d{2})/);
      if (dm && current.name) { current.date = dm[1]; i += 2; continue; }
    }

    // "Original Amount 123.45" on same line
    const amtInline = line.match(/^Original\s+Amount\s+([\d,]+\.?\d*)/);
    if (amtInline && current.name && current.amount === undefined) {
      current.amount = parseFloat(amtInline[1].replace(/,/g, ""));
      i++; continue;
    }

    // "Original Amount" alone — number is next line
    if (/^Original\s+Amount$/.test(line) && current.name && current.amount === undefined) {
      const next = allLines[i + 1] || "";
      const nm = next.match(/^([\d,]+\.?\d*)/);
      if (nm) { current.amount = parseFloat(nm[1].replace(/,/g, "")); i += 2; continue; }
    }

    i++;
  }
  if (current.name && current.amount !== undefined) bills.push({ ...current });

  return bills.map(b => ({ ...b, site: classifyBill(b.name), sourceFile: file.name }));
}

function generateExcel(allBills) {
  const wb = XLSX.utils.book_new();
  const groups = {};
  for (const b of allBills) {
    if (!groups[b.site]) groups[b.site] = [];
    groups[b.site].push(b);
  }

  const allRows = [["#", "Date", "Camp / Line Name", "Amount (SR)", "Site"]];
  allBills.forEach((b, i) => allRows.push([i + 1, b.date || "", b.name, b.amount, b.site]));
  const wsAll = XLSX.utils.aoa_to_sheet(allRows);
  wsAll["!cols"] = [{ wch: 5 }, { wch: 12 }, { wch: 34 }, { wch: 14 }, { wch: 12 }];
  allRows[0].forEach((_, ci) => {
    const cell = wsAll[XLSX.utils.encode_cell({ r: 0, c: ci })];
    if (cell) cell.s = { font: { bold: true }, fill: { fgColor: { rgb: "1F4E79" } } };
  });
  XLSX.utils.book_append_sheet(wb, wsAll, "ALL");

  const siteOrder = ["ARA", "AIIC", "DEYAR", "ARAN", "CALO", "NSH", "QABANI", "STAFF SIM", "OTHER"];
  const sitesToWrite = [
    ...siteOrder.filter(s => groups[s]),
    ...Object.keys(groups).filter(s => !siteOrder.includes(s)),
  ];

  for (const site of sitesToWrite) {
    const bills = groups[site];
    if (!bills) continue;
    const rows = [["#", "Date", "Camp / Line Name", "Amount (SR)"]];
    bills.forEach((b, i) => rows.push([i + 1, b.date || "", b.name, b.amount]));
    rows.push(["", "", "TOTAL", { f: `SUM(D2:D${bills.length + 1})` }]);
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws["!cols"] = [{ wch: 5 }, { wch: 12 }, { wch: 34 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, ws, site);
  }

  return wb;
}

export default function App() {
  const [bills, setBills] = useState([]);
  const [files, setFiles] = useState([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [done, setDone] = useState(false);
  const [dragging, setDragging] = useState(false);

  const processPdfs = useCallback(async (pdfFiles) => {
    setLoading(true); setError(""); setDone(false); setBills([]);
    try {
      const allBills = [];
      for (const file of pdfFiles) {
        const extracted = await extractBillsFromPdf(file);
        allBills.push(...extracted);
      }
      if (allBills.length === 0) throw new Error("No bills found. Make sure the PDF has selectable text.");
      setBills(allBills);
      setDone(true);
    } catch (e) { setError(e.message); }
    setLoading(false);
  }, []);

  const handleFiles = (newFiles) => {
    const pdfs = Array.from(newFiles).filter(f => f.type === "application/pdf");
    if (!pdfs.length) { setError("Please upload PDF files only."); return; }
    setError(""); setFiles(pdfs); processPdfs(pdfs);
  };

  const handleDrop = (e) => { e.preventDefault(); setDragging(false); handleFiles(e.dataTransfer.files); };
  const handleExport = () => { const wb = generateExcel(bills); XLSX.writeFile(wb, "STC_Bills_Report.xlsx"); };

  const grouped = bills.reduce((acc, b) => {
    if (!acc[b.site]) acc[b.site] = [];
    acc[b.site].push(b);
    return acc;
  }, {});

  const siteColors = {
    ARA: "#3b82f6", AIIC: "#8b5cf6", DEYAR: "#10b981",
    ARAN: "#f59e0b", CALO: "#ef4444", NSH: "#06b6d4",
    QABANI: "#ec4899", "STAFF SIM": "#6b7280", OTHER: "#9ca3af",
  };

  return (
    <div style={{ minHeight: "100vh", background: "#0f0f13", color: "#e8e8f0", fontFamily: "'Georgia', serif" }}>
      <div style={{ background: "linear-gradient(135deg, #1a1a2e 0%, #16213e 100%)", borderBottom: "1px solid #2a2a45", padding: "28px 40px", display: "flex", alignItems: "center", gap: "16px" }}>
        <div style={{ width: "40px", height: "40px", background: "linear-gradient(135deg, #4f8ef7, #8b5cf6)", borderRadius: "10px", display: "flex", alignItems: "center", justifyContent: "center", fontSize: "20px" }}>📄</div>
        <div>
          <div style={{ fontSize: "22px", fontWeight: "bold", color: "#fff" }}>STC Bills Processor</div>
          <div style={{ fontSize: "13px", color: "#8888aa", marginTop: "2px" }}>100% offline — no internet, no API key needed</div>
        </div>
      </div>

      <div style={{ maxWidth: "960px", margin: "0 auto", padding: "40px 24px" }}>
        <div
          onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={handleDrop}
          onClick={() => document.getElementById("file-input").click()}
          style={{ border: `2px dashed ${dragging ? "#4f8ef7" : "#2a2a45"}`, borderRadius: "16px", padding: "56px 32px", textAlign: "center", cursor: "pointer", background: dragging ? "rgba(79,142,247,0.06)" : "rgba(255,255,255,0.02)", transition: "all 0.2s", marginBottom: "32px" }}
        >
          <div style={{ fontSize: "52px", marginBottom: "14px" }}>📂</div>
          <div style={{ fontSize: "18px", color: "#ccc", marginBottom: "8px" }}>Drop PDF bills here or click to browse</div>
          <div style={{ fontSize: "13px", color: "#555" }}>Multiple PDFs supported — merged and sorted by site automatically</div>
          <input id="file-input" type="file" accept=".pdf" multiple style={{ display: "none" }} onChange={(e) => handleFiles(e.target.files)} />
          {files.length > 0 && (
            <div style={{ marginTop: "18px", display: "flex", gap: "8px", flexWrap: "wrap", justifyContent: "center" }}>
              {files.map((f, i) => <span key={i} style={{ background: "#1e1e35", border: "1px solid #3a3a55", borderRadius: "20px", padding: "4px 14px", fontSize: "13px", color: "#aaa" }}>📄 {f.name}</span>)}
            </div>
          )}
        </div>

        {loading && (
          <div style={{ textAlign: "center", padding: "40px", color: "#8888aa" }}>
            <div style={{ fontSize: "32px", marginBottom: "12px", animation: "spin 1.5s linear infinite", display: "inline-block" }}>⚙️</div>
            <div style={{ fontSize: "16px" }}>Extracting bills from PDF...</div>
            <style>{`@keyframes spin { from{transform:rotate(0deg)} to{transform:rotate(360deg)} }`}</style>
          </div>
        )}

        {error && <div style={{ background: "rgba(239,68,68,0.1)", border: "1px solid rgba(239,68,68,0.3)", borderRadius: "10px", padding: "16px", color: "#fc8181", marginBottom: "24px" }}>⚠️ {error}</div>}

        {done && bills.length > 0 && (
          <>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(160px, 1fr))", gap: "12px", marginBottom: "32px" }}>
              {Object.entries(grouped).map(([site, sb]) => (
                <div key={site} style={{ background: "rgba(255,255,255,0.03)", border: `1px solid ${siteColors[site] || "#444"}33`, borderLeft: `3px solid ${siteColors[site] || "#888"}`, borderRadius: "10px", padding: "16px" }}>
                  <div style={{ fontSize: "11px", color: "#888", textTransform: "uppercase", letterSpacing: "1px", marginBottom: "4px" }}>{site}</div>
                  <div style={{ fontSize: "22px", fontWeight: "bold", color: siteColors[site] || "#fff" }}>{sb.length}</div>
                  <div style={{ fontSize: "12px", color: "#666" }}>lines</div>
                  <div style={{ fontSize: "13px", color: "#aaa", marginTop: "6px", borderTop: "1px solid #222", paddingTop: "6px" }}>
                    {sb.reduce((s, b) => s + b.amount, 0).toLocaleString("en-US", { minimumFractionDigits: 2 })} SR
                  </div>
                </div>
              ))}
            </div>

            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", background: "rgba(79,142,247,0.08)", border: "1px solid rgba(79,142,247,0.2)", borderRadius: "12px", padding: "20px 28px", marginBottom: "32px" }}>
              <div>
                <div style={{ fontSize: "13px", color: "#888", marginBottom: "4px" }}>Grand Total</div>
                <div style={{ fontSize: "28px", fontWeight: "bold", color: "#4f8ef7" }}>
                  {bills.reduce((s, b) => s + b.amount, 0).toLocaleString("en-US", { minimumFractionDigits: 2 })} SR
                </div>
                <div style={{ fontSize: "13px", color: "#666" }}>{bills.length} entries across {Object.keys(grouped).length} sites</div>
              </div>
              <button onClick={handleExport} style={{ background: "linear-gradient(135deg, #22c55e, #16a34a)", border: "none", borderRadius: "10px", color: "#fff", padding: "14px 28px", fontSize: "15px", cursor: "pointer", fontWeight: "bold" }}>
                📥 Export Excel
              </button>
            </div>

            <div style={{ background: "rgba(255,255,255,0.02)", border: "1px solid #2a2a45", borderRadius: "12px", overflow: "hidden" }}>
              <div style={{ padding: "16px 24px", borderBottom: "1px solid #2a2a45", fontSize: "14px", color: "#888", fontFamily: "monospace" }}>
                Preview — {bills.length} bills detected
              </div>
              <div style={{ overflowX: "auto", maxHeight: "420px", overflowY: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "13px" }}>
                  <thead>
                    <tr style={{ background: "#1a1a2e", position: "sticky", top: 0 }}>
                      {["#", "Name", "Site", "Due Date", "Amount (SR)"].map(h => (
                        <th key={h} style={{ padding: "10px 16px", textAlign: "left", color: "#666", fontWeight: "normal", borderBottom: "1px solid #2a2a45", whiteSpace: "nowrap" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {bills.map((b, i) => (
                      <tr key={i} style={{ borderBottom: "1px solid #1a1a2e" }}>
                        <td style={{ padding: "9px 16px", color: "#555" }}>{i + 1}</td>
                        <td style={{ padding: "9px 16px", color: "#ddd" }}>{b.name}</td>
                        <td style={{ padding: "9px 16px" }}>
                          <span style={{ background: `${siteColors[b.site] || "#888"}22`, color: siteColors[b.site] || "#aaa", border: `1px solid ${siteColors[b.site] || "#888"}44`, borderRadius: "4px", padding: "2px 8px", fontSize: "11px", fontFamily: "monospace" }}>{b.site}</span>
                        </td>
                        <td style={{ padding: "9px 16px", color: "#888", fontFamily: "monospace", fontSize: "12px" }}>{b.date || "—"}</td>
                        <td style={{ padding: "9px 16px", color: "#22c55e", fontFamily: "monospace", textAlign: "right" }}>{b.amount.toLocaleString("en-US", { minimumFractionDigits: 2 })}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
