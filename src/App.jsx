import { useState, useCallback } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

const STEPS = ["ファイル読み込み", "列の設定", "メール作成", "プレビュー"];

export default function App() {
  const [step, setStep] = useState(0);
  const [rows, setRows] = useState([]);
  const [headers, setHeaders] = useState([]);
  const [emailCol, setEmailCol] = useState("");
  const [extraCols, setExtraCols] = useState([]);
  const [subject, setSubject] = useState("");
  const [body, setBody] = useState("");
  const [copied, setCopied] = useState({});
  const [dragOver, setDragOver] = useState(false);
  const [fileName, setFileName] = useState("");
  const [allCopied, setAllCopied] = useState(false);

  const parseFile = (file) => {
    setFileName(file.name);
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv") {
      Papa.parse(file, {
        header: true, skipEmptyLines: true, dynamicTyping: false,
        complete: (r) => { setHeaders(Object.keys(r.data[0] || {})); setRows(r.data); setStep(1); }
      });
    } else {
      const reader = new FileReader();
      reader.onload = (e) => {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws, { defval: "" });
        setHeaders(Object.keys(data[0] || {}));
        setRows(data);
        setStep(1);
      };
      reader.readAsArrayBuffer(file);
    }
  };

  const onFileChange = (e) => e.target.files[0] && parseFile(e.target.files[0]);
  const onDrop = (e) => { e.preventDefault(); setDragOver(false); e.dataTransfer.files[0] && parseFile(e.dataTransfer.files[0]); };

  const renderText = (template, row) =>
    template.replace(/\{\{(.+?)\}\}/g, (_, k) => row[k.trim()] ?? `{{${k.trim()}}}`);

  const emails = rows.map((row) => ({
    to: row[emailCol] || "",
    subject: renderText(subject, row),
    body: renderText(body, row),
  }));

  const copyOne = (i, text) => {
    navigator.clipboard.writeText(text);
    setCopied((p) => ({ ...p, [i]: true }));
    setTimeout(() => setCopied((p) => ({ ...p, [i]: false })), 2000);
  };

  const copyAll = () => {
    const all = emails.map((e, i) =>
      `--- ${i + 1}件目 ---\nTo: ${e.to}\n件名: ${e.subject}\n\n${e.body}`
    ).join("\n\n");
    navigator.clipboard.writeText(all);
    setAllCopied(true);
    setTimeout(() => setAllCopied(false), 2000);
  };

  const varHints = headers.filter(h => h !== emailCol);

  return (
    <div style={{ fontFamily: "sans-serif", maxWidth: 720, margin: "0 auto", padding: "24px 16px", color: "#1a1a2e" }}>
      {/* Header */}
      <div style={{ marginBottom: 28 }}>
        <h1 style={{ fontSize: 22, fontWeight: 700, margin: 0 }}>📧 メール一斉送信ツール</h1>
        <p style={{ color: "#666", fontSize: 13, margin: "4px 0 0" }}>スプレッドシートから宛先を読み込み、メールを一括生成</p>
      </div>

      {/* Step indicator */}
      <div style={{ display: "flex", gap: 0, marginBottom: 32 }}>
        {STEPS.map((s, i) => (
          <div key={i} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center" }}>
            <div style={{
              width: 28, height: 28, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center",
              fontSize: 13, fontWeight: 700,
              background: i < step ? "#4f46e5" : i === step ? "#4f46e5" : "#e5e7eb",
              color: i <= step ? "#fff" : "#9ca3af"
            }}>{i < step ? "✓" : i + 1}</div>
            <div style={{ fontSize: 11, marginTop: 4, color: i === step ? "#4f46e5" : "#9ca3af", fontWeight: i === step ? 700 : 400, textAlign: "center" }}>{s}</div>
            {i < STEPS.length - 1 && (
              <div style={{ position: "absolute", display: "none" }} />
            )}
          </div>
        ))}
      </div>

      {/* Step 0: File Upload */}
      {step === 0 && (
        <div
          onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={onDrop}
          style={{
            border: `2px dashed ${dragOver ? "#4f46e5" : "#d1d5db"}`,
            borderRadius: 12, padding: "48px 24px", textAlign: "center",
            background: dragOver ? "#eef2ff" : "#fafafa", cursor: "pointer", transition: "all 0.2s"
          }}
          onClick={() => document.getElementById("fileInput").click()}
        >
          <div style={{ fontSize: 40, marginBottom: 12 }}>📂</div>
          <div style={{ fontWeight: 600, marginBottom: 6 }}>CSVまたはExcelファイルをアップロード</div>
          <div style={{ color: "#888", fontSize: 13 }}>クリックまたはドラッグ＆ドロップ（.csv / .xlsx / .xls）</div>
          <input id="fileInput" type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }} onChange={onFileChange} />
        </div>
      )}

      {/* Step 1: Column settings */}
      {step === 1 && (
        <div>
          <div style={{ background: "#f3f4f6", borderRadius: 8, padding: "10px 14px", fontSize: 13, marginBottom: 20, color: "#555" }}>
            📄 <strong>{fileName}</strong> を読み込みました（{rows.length}件）
          </div>
          <label style={labelStyle}>メールアドレスの列 <span style={{ color: "red" }}>*</span></label>
          <select value={emailCol} onChange={e => setEmailCol(e.target.value)} style={selectStyle}>
            <option value="">-- 選択してください --</option>
            {headers.map(h => <option key={h} value={h}>{h}</option>)}
          </select>

          <label style={{ ...labelStyle, marginTop: 20 }}>差し込みに使う列（複数選択可）</label>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 6 }}>
            {headers.filter(h => h !== emailCol).map(h => (
              <label key={h} style={{
                display: "flex", alignItems: "center", gap: 6, padding: "6px 12px",
                border: `1px solid ${extraCols.includes(h) ? "#4f46e5" : "#d1d5db"}`,
                borderRadius: 20, cursor: "pointer", fontSize: 13,
                background: extraCols.includes(h) ? "#eef2ff" : "#fff",
                color: extraCols.includes(h) ? "#4f46e5" : "#333"
              }}>
                <input type="checkbox" style={{ display: "none" }}
                  checked={extraCols.includes(h)}
                  onChange={e => setExtraCols(p => e.target.checked ? [...p, h] : p.filter(x => x !== h))}
                />
                {extraCols.includes(h) ? "✓ " : ""}{h}
              </label>
            ))}
          </div>

          <div style={{ marginTop: 28, display: "flex", gap: 10 }}>
            <button onClick={() => setStep(0)} style={btnSecondary}>← 戻る</button>
            <button disabled={!emailCol} onClick={() => setStep(2)} style={emailCol ? btnPrimary : btnDisabled}>次へ →</button>
          </div>
        </div>
      )}

      {/* Step 2: Compose */}
      {step === 2 && (
        <div>
          {varHints.length > 0 && (
            <div style={{ background: "#eef2ff", border: "1px solid #c7d2fe", borderRadius: 8, padding: "10px 14px", fontSize: 13, marginBottom: 20, color: "#4338ca" }}>
              💡 差し込み変数: {[emailCol, ...extraCols].map(h => <code key={h} style={{ background: "#e0e7ff", padding: "1px 6px", borderRadius: 4, margin: "0 3px" }}>{`{{${h}}}`}</code>)}
            </div>
          )}
          <label style={labelStyle}>件名 <span style={{ color: "red" }}>*</span></label>
          <input value={subject} onChange={e => setSubject(e.target.value)} placeholder="例: 【ご案内】イベントのご招待" style={inputStyle} />

          <label style={{ ...labelStyle, marginTop: 20 }}>本文 <span style={{ color: "red" }}>*</span></label>
          <textarea value={body} onChange={e => setBody(e.target.value)}
            placeholder={`例:\n{{名前}} 様\n\nいつもお世話になっております。\n...`}
            style={{ ...inputStyle, minHeight: 200, resize: "vertical", lineHeight: 1.7 }}
          />

          <div style={{ marginTop: 28, display: "flex", gap: 10 }}>
            <button onClick={() => setStep(1)} style={btnSecondary}>← 戻る</button>
            <button disabled={!subject || !body} onClick={() => setStep(3)} style={subject && body ? btnPrimary : btnDisabled}>プレビューを見る →</button>
          </div>
        </div>
      )}

      {/* Step 3: Preview */}
      {step === 3 && (
        <div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
            <div style={{ fontWeight: 600 }}>{emails.length}件のメールが生成されました</div>
            <button onClick={copyAll} style={{ ...btnPrimary, padding: "8px 16px", fontSize: 13 }}>
              {allCopied ? "✓ コピー済み" : "📋 全件コピー"}
            </button>
          </div>

          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            {emails.map((e, i) => (
              <div key={i} style={{ border: "1px solid #e5e7eb", borderRadius: 10, overflow: "hidden" }}>
                <div style={{ background: "#f9fafb", padding: "10px 14px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <div style={{ fontSize: 13 }}>
                    <span style={{ color: "#888" }}>To: </span>
                    <strong>{e.to}</strong>
                    <span style={{ marginLeft: 12, color: "#888" }}>件名: </span>
                    <span>{e.subject}</span>
                  </div>
                  <button
                    onClick={() => copyOne(i, `To: ${e.to}\n件名: ${e.subject}\n\n${e.body}`)}
                    style={{ fontSize: 12, padding: "4px 12px", borderRadius: 6, border: "1px solid #d1d5db", background: copied[i] ? "#d1fae5" : "#fff", cursor: "pointer", color: copied[i] ? "#065f46" : "#333" }}
                  >
                    {copied[i] ? "✓ コピー済み" : "コピー"}
                  </button>
                </div>
                <div style={{ padding: "12px 14px", fontSize: 13, lineHeight: 1.7, whiteSpace: "pre-wrap", color: "#374151" }}>
                  {e.body}
                </div>
              </div>
            ))}
          </div>

          <div style={{ marginTop: 24, display: "flex", gap: 10 }}>
            <button onClick={() => setStep(2)} style={btnSecondary}>← 本文を編集</button>
            <button onClick={() => { setStep(0); setRows([]); setHeaders([]); setEmailCol(""); setExtraCols([]); setSubject(""); setBody(""); setFileName(""); }} style={btnSecondary}>🔄 最初からやり直す</button>
          </div>
        </div>
      )}
    </div>
  );
}

const labelStyle = { display: "block", fontWeight: 600, fontSize: 14, marginBottom: 6 };
const inputStyle = { width: "100%", padding: "10px 12px", borderRadius: 8, border: "1px solid #d1d5db", fontSize: 14, boxSizing: "border-box", outline: "none" };
const selectStyle = { ...inputStyle, background: "#fff" };
const btnPrimary = { padding: "10px 24px", background: "#4f46e5", color: "#fff", border: "none", borderRadius: 8, fontWeight: 700, fontSize: 14, cursor: "pointer" };
const btnSecondary = { padding: "10px 24px", background: "#fff", color: "#374151", border: "1px solid #d1d5db", borderRadius: 8, fontWeight: 600, fontSize: 14, cursor: "pointer" };
const btnDisabled = { ...btnPrimary, background: "#c7d2fe", cursor: "not-allowed" };