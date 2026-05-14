import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

const SHARE_TYPES = ["Ordinary Shares", "A Shares", "B Shares", "Seed Shares", "Others"];

const fl = Math.floor;
const ceilP = (v) => Math.ceil(v * 100) / 100;
const parse = (s) => parseFloat(String(s).replace(/,/g, "")) || 0;
const fmtN = (n) => Math.round(n).toLocaleString("en-GB");
const fmtGBP = (n, d = 2) =>
  "£" + n.toLocaleString("en-GB", { minimumFractionDigits: d, maximumFractionDigits: d });

const C = {
  pageBg: "#f5f7fa",
  cardBg: "#ffffff",
  border: "#e3e8ef",
  navy: "#1b2d4f",
  navyLight: "#2c4a7c",
  blue: "#3060c0",
  blueLight: "rgba(48,96,192,0.08)",
  blueBorder: "rgba(48,96,192,0.22)",
  text: "#111827",
  muted: "#6b7280",
  dim: "#b0b8c4",
  red: "#c93535",
  redFaint: "#fff5f5",
  redBorder: "rgba(201,53,53,0.25)",
  stripe: "#f8f9fb",
};

const CHEVRON = `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M4 6l4 4 4-4' stroke='%236b7280' stroke-width='1.5' fill='none' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E")`;

// Defined OUTSIDE App to prevent remount-on-render (fixes input focus loss)
function GBPWrap({ children }) {
  return (
    <div style={{
      display: "flex",
      alignItems: "center",
      background: "#fff",
      border: `1px solid ${C.border}`,
      borderRadius: 6,
    }}>
      <span style={{
        padding: "0 10px",
        color: C.muted,
        fontSize: 14,
        fontWeight: 500,
        userSelect: "none",
        cursor: "default",
      }}>
        £
      </span>
      {children}
    </div>
  );
}

let _invId = 2;

export default function App() {
  const [roundTarget, setRoundTarget] = useState("");
  const [shareType, setShareType]     = useState("Ordinary Shares");
  const [customName, setCustomName]   = useState("");
  const [pricePerShare, setPPS]       = useState("");
  const [investors, setInvestors]     = useState([{ id: 1, name: "", commitment: "" }]);

  useEffect(() => {
    const el = document.createElement("style");
    el.textContent = `
      @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=IBM+Plex+Sans:wght@300;400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');

      *, *::before, *::after {
        box-sizing: border-box;
        margin: 0;
        padding: 0;
        /* Fix white cursor: ensure pointer doesn't inherit a white colour */
        cursor: default;
      }

      html, body {
        background: ${C.pageBg};
        color: ${C.text};
        font-family: 'IBM Plex Sans', sans-serif;
        -webkit-font-smoothing: antialiased;
        cursor: default;
      }

      /* Restore appropriate cursors */
      input, textarea {
        cursor: text;
        color: ${C.text};
      }
      button, select {
        cursor: pointer;
        color: ${C.text};
      }
      a { cursor: pointer; }

      input[type=number]::-webkit-inner-spin-button,
      input[type=number]::-webkit-outer-spin-button {
        -webkit-appearance: none;
        margin: 0;
      }

      input:focus, select:focus {
        outline: none;
        border-color: ${C.blue} !important;
        box-shadow: 0 0 0 3px rgba(48,96,192,0.12);
      }

      ::placeholder { color: ${C.dim}; }

      tbody tr:hover td { background: rgba(48,96,192,0.02); }
    `;
    document.head.appendChild(el);
    return () => document.head.removeChild(el);
  }, []);

  // ── Derived values ──────────────────────────────────────────────────────────
  const displayName = shareType === "Others" ? (customName.trim() || "Custom Shares") : shareType;
  const rt  = parse(roundTarget);
  const pps = parse(pricePerShare);
  const sharesAllotted = rt > 0 && pps > 0 ? fl(rt / pps) : 0;
  const hasRoundData   = rt > 0 && pps > 0;

  const invData = investors.map((inv) => {
    const c      = parse(inv.commitment);
    const shares = pps > 0 && c > 0 ? fl(c / pps) : 0;
    const sub    = shares > 0 ? ceilP(shares * pps) : 0;
    return { ...inv, c, shares, sub };
  });

  const totalShares    = invData.reduce((s, i) => s + i.shares, 0);
  const totalSub       = invData.reduce((s, i) => s + i.sub,    0);
  const headroomShares = sharesAllotted - totalShares;
  const headroomGBP    = headroomShares * pps;
  const isOver         = hasRoundData && headroomShares < 0;
  const pctFilled      = sharesAllotted > 0 ? Math.min(100, (totalShares / sharesAllotted) * 100) : 0;
  const hasInvData     = invData.some((i) => i.shares > 0);

  // ── Investor helpers ────────────────────────────────────────────────────────
  const addInvestor = () => {
    setInvestors((p) => [...p, { id: _invId++, name: "", commitment: "" }]);
  };
  const removeInvestor = (id) =>
    setInvestors((p) => (p.length > 1 ? p.filter((i) => i.id !== id) : p));
  const updateInv = (id, field, val) =>
    setInvestors((p) => p.map((i) => (i.id === id ? { ...i, [field]: val } : i)));

  // ── Excel Export ────────────────────────────────────────────────────────────
  const downloadExcel = () => {
    const wb  = XLSX.utils.book_new();
    const n   = invData.length;
    const aoa = [];
    let row   = 1;

    aoa.push(["FUNDING ROUND CALCULATOR — SHARE ALLOTMENT SCHEDULE", "", "", ""]);  row++;
    aoa.push([]);                                                                    row++;
    aoa.push(["ROUND PARAMETERS", "", "", ""]);                                      row++;
    aoa.push(["Round Target (£)",   rt,  "", ""]);  const rtRow  = row++;
    aoa.push(["Type of Shares",     displayName, "", ""]);                           row++;
    aoa.push(["Price Per Share (£)", pps, "", ""]);  const ppsRow = row++;
    aoa.push(["Shares to be Allotted", sharesAllotted, "", ""]); const allottedRow = row++;
    aoa.push([]);                                                                    row++;

    aoa.push(["INVESTOR SCHEDULE", "", "", ""]);                                     row++;
    aoa.push(["Investor", "Commitment (£)", `No. of ${displayName}`, "Subscription Amount (£)"]); row++;

    const firstInvRow = row;
    invData.forEach((inv) => {
      aoa.push([inv.name || "(Unnamed)", inv.c, inv.shares, inv.sub]);
      row++;
    });
    const lastInvRow = row - 1;
    const totalRowN  = row;

    aoa.push(["TOTAL", "", totalShares, totalSub]); row++;
    aoa.push([]);                                    row++; // empty row before headroom
    aoa.push(["HEADROOM ANALYSIS", "", "", ""]);     row++;
    aoa.push([`Headroom – ${displayName} (Shares)`, "", headroomShares, ""]); row++;
    aoa.push([`Headroom – ${displayName} (£)`,      "", headroomGBP,    ""]); row++;

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    // Formulas
    ws[`B${allottedRow}`] = { t: "n", f: `FLOOR(B${rtRow}/B${ppsRow},1)`,         v: sharesAllotted };
    invData.forEach((inv, i) => {
      const r = firstInvRow + i;
      ws[`C${r}`] = { t: "n", f: `FLOOR(B${r}/$B$${ppsRow},1)`,          v: inv.shares };
      ws[`D${r}`] = { t: "n", f: `CEILING(C${r}*$B$${ppsRow},0.01)`,     v: inv.sub    };
    });
    ws[`C${totalRowN}`] = { t: "n", f: `SUM(C${firstInvRow}:C${lastInvRow})`, v: totalShares };
    ws[`D${totalRowN}`] = { t: "n", f: `SUM(D${firstInvRow}:D${lastInvRow})`, v: totalSub    };

    ws["!cols"] = [{ wch: 36 }, { wch: 22 }, { wch: 24 }, { wch: 26 }];
    XLSX.utils.book_append_sheet(wb, ws, "Funding Round");

    const out  = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([out], { type: "application/octet-stream" });
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement("a");
    a.href     = url;
    a.download = "funding_round_calculator.xlsx";
    a.click();
    URL.revokeObjectURL(url);
  };

  // ── Shared style primitives (constants, not recreated per render) ───────────
  const inputBase = {
    width: "100%", background: "#fff", border: `1px solid ${C.border}`,
    borderRadius: 6, color: C.text, fontSize: 14, padding: "10px 12px",
    fontFamily: "'IBM Plex Sans', sans-serif",
    transition: "border-color 0.15s, box-shadow 0.15s",
  };
  const monoInput = {
    ...inputBase,
    fontFamily: "'IBM Plex Mono', monospace",
    fontSize: 13,
  };
  const selectStyle = {
    ...inputBase, paddingRight: 34, cursor: "pointer",
    backgroundImage: CHEVRON, backgroundRepeat: "no-repeat",
    backgroundPosition: "right 10px center", backgroundSize: "16px",
    appearance: "none", WebkitAppearance: "none",
  };
  const card = {
    background: C.cardBg, border: `1px solid ${C.border}`, borderRadius: 12,
    padding: "28px", marginBottom: 20,
    boxShadow: "0 1px 4px rgba(0,0,0,0.05), 0 1px 2px rgba(0,0,0,0.04)",
  };
  const sectionTitle = {
    fontSize: 16, fontWeight: 700, color: C.navy, marginBottom: 22,
    display: "flex", alignItems: "center", gap: 12, letterSpacing: "-0.01em",
  };
  const rule       = { flex: 1, height: 1, background: C.border };
  const fieldLabel = {
    display: "block", fontSize: 12, fontWeight: 600,
    color: C.muted, marginBottom: 6, letterSpacing: "0.02em",
  };
  const th = {
    fontSize: 11, fontWeight: 600, color: C.muted, textAlign: "left",
    padding: "0 10px 12px", letterSpacing: "0.04em",
    whiteSpace: "nowrap", textTransform: "uppercase",
  };
  const td = { padding: "8px 10px", borderBottom: `1px solid ${C.stripe}` };
  const btnX = {
    background: "none", border: `1px solid ${C.border}`, borderRadius: 5,
    color: C.dim, cursor: "pointer", width: 28, height: 28, fontSize: 16,
    display: "inline-flex", alignItems: "center", justifyContent: "center",
  };

  // ── Render ─────────────────────────────────────────────────────────────────
  return (
    <div style={{ minHeight: "100vh", background: C.pageBg, padding: "40px 20px 80px", cursor: "default" }}>
      <div style={{ maxWidth: 940, margin: "0 auto" }}>

        {/* ── Header ── */}
        <header style={{
          textAlign: "center", marginBottom: 36,
          paddingBottom: 28, borderBottom: `1px solid ${C.border}`,
        }}>
          <div style={{
            display: "inline-block", background: C.navy,
            color: "#fff", fontSize: 10, fontWeight: 600,
            letterSpacing: "0.14em", padding: "4px 14px",
            borderRadius: 20, textTransform: "uppercase", marginBottom: 16,
          }}>
            Equity Financing Tool
          </div>
          <h1 style={{
            fontFamily: "'Playfair Display', serif",
            fontSize: "clamp(26px,4vw,42px)", fontWeight: 700,
            color: C.navy, letterSpacing: "-0.02em", lineHeight: 1.15,
          }}>
            Funding Round Calculator
          </h1>
          <p style={{ fontSize: 14, color: C.muted, marginTop: 8 }}>
            Share allotment · Subscription amounts · Headroom analysis
          </p>
        </header>

        {/* ── ROUND PARAMETERS ── */}
        <section style={card}>
          <div style={sectionTitle}>
            Round Parameters
            <div style={rule} />
          </div>

          {/* Row 1: Round Target (full width) */}
          <div style={{ marginBottom: 16 }}>
            <label style={fieldLabel}>Round Target (£)</label>
            <GBPWrap>
              <input
                type="number"
                style={{ ...monoInput, border: "none", borderRadius: "0 6px 6px 0", padding: "10px 12px 10px 0", flex: 1 }}
                value={roundTarget}
                onChange={(e) => setRoundTarget(e.target.value)}
              />
            </GBPWrap>
          </div>

          {/* Row 2: Type of Shares + Price Per Share */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
            <div>
              <label style={fieldLabel}>Type of Shares</label>
              <select
                style={selectStyle}
                value={shareType}
                onChange={(e) => setShareType(e.target.value)}
              >
                {SHARE_TYPES.map((t) => (
                  <option key={t} value={t}>{t}</option>
                ))}
              </select>
              {shareType === "Others" && (
                <input
                  style={{ ...inputBase, marginTop: 8 }}
                  placeholder="Enter share name"
                  value={customName}
                  onChange={(e) => setCustomName(e.target.value)}
                />
              )}
            </div>

            <div>
              <label style={fieldLabel}>Price Per Share (£)</label>
              <GBPWrap>
                <input
                  type="number"
                  style={{ ...monoInput, border: "none", borderRadius: "0 6px 6px 0", padding: "10px 12px 10px 0", flex: 1 }}
                  value={pricePerShare}
                  onChange={(e) => setPPS(e.target.value)}
                />
              </GBPWrap>
            </div>
          </div>

          {/* Shares Allotted result */}
          <div style={{
            display: "flex", alignItems: "center", justifyContent: "space-between",
            background: hasRoundData ? C.blueLight : "#f0f2f5",
            border: `1px solid ${hasRoundData ? C.blueBorder : C.border}`,
            borderRadius: 6, padding: "14px 18px",
          }}>
            <span style={{ fontSize: 12, fontWeight: 600, color: C.muted, textTransform: "uppercase", letterSpacing: "0.06em" }}>
              Shares to be Allotted
            </span>
            <span style={{
              fontFamily: "'IBM Plex Mono', monospace",
              fontSize: 24, fontWeight: 500,
              color: hasRoundData ? C.navy : C.dim,
            }}>
              {hasRoundData ? fmtN(sharesAllotted) : "—"}
            </span>
          </div>
        </section>

        {/* ── INVESTOR SCHEDULE ── */}
        <section style={card}>
          <div style={sectionTitle}>
            Investor Schedule
            <div style={rule} />
          </div>

          <div style={{ overflowX: "auto", marginBottom: 16 }}>
            <table style={{ width: "100%", borderCollapse: "collapse" }}>
              <thead>
                <tr style={{ borderBottom: `2px solid ${C.border}` }}>
                  <th style={{ ...th, width: "28%" }}>Investor</th>
                  <th style={{ ...th, width: "22%" }}>Commitment (£)</th>
                  <th style={{ ...th, width: "24%", textAlign: "right" }}>
                    {hasRoundData ? `No. of ${displayName}` : "No. of Shares"}
                  </th>
                  <th style={{ ...th, width: "22%", textAlign: "right" }}>Subscription Amount</th>
                  <th style={{ width: 36 }} />
                </tr>
              </thead>

              <tbody>
                {invData.map((inv, ri) => (
                  <tr key={inv.id} style={{ background: ri % 2 === 0 ? "#fff" : C.stripe }}>
                    <td style={td}>
                      <input
                        style={inputBase}
                        placeholder="Investor name"
                        value={inv.name}
                        onChange={(e) => updateInv(inv.id, "name", e.target.value)}
                      />
                    </td>
                    <td style={td}>
                      <GBPWrap>
                        <input
                          type="number"
                          style={{ ...monoInput, border: "none", borderRadius: "0 6px 6px 0", padding: "10px 10px 10px 0", flex: 1 }}
                          value={inv.commitment}
                          onChange={(e) => updateInv(inv.id, "commitment", e.target.value)}
                        />
                      </GBPWrap>
                    </td>
                    <td style={{ ...td, textAlign: "right" }}>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 14, color: inv.shares > 0 ? C.text : C.dim }}>
                        {inv.c > 0 ? fmtN(inv.shares) : "—"}
                      </span>
                    </td>
                    <td style={{ ...td, textAlign: "right" }}>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 14, color: inv.sub > 0 ? C.text : C.dim }}>
                        {inv.sub > 0 ? fmtGBP(inv.sub) : "—"}
                      </span>
                    </td>
                    <td style={{ ...td, textAlign: "center" }}>
                      <button onClick={() => removeInvestor(inv.id)} style={btnX}>×</button>
                    </td>
                  </tr>
                ))}
              </tbody>

              {hasInvData && (
                <tfoot>
                  <tr style={{ background: "#eef2f8", borderTop: `2px solid ${C.border}` }}>
                    <td colSpan={2} style={{ ...td, borderBottom: "none", fontSize: 13, fontWeight: 700, color: C.navy, textTransform: "uppercase", letterSpacing: "0.04em" }}>
                      Total
                    </td>
                    <td style={{ ...td, borderBottom: "none", textAlign: "right" }}>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 15, fontWeight: 700, color: C.navy }}>
                        {fmtN(totalShares)}
                      </span>
                    </td>
                    <td style={{ ...td, borderBottom: "none", textAlign: "right" }}>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 15, fontWeight: 700, color: C.navy }}>
                        {fmtGBP(totalSub)}
                      </span>
                    </td>
                    <td style={{ ...td, borderBottom: "none" }} />
                  </tr>
                </tfoot>
              )}
            </table>
          </div>

          <button
            onClick={addInvestor}
            style={{
              background: "none", border: `1.5px dashed ${C.border}`,
              borderRadius: 8, color: C.muted, cursor: "pointer",
              padding: "10px 18px", fontSize: 13, fontWeight: 500,
              fontFamily: "'IBM Plex Sans', sans-serif", width: "100%",
            }}
          >
            + Add Investor
          </button>
        </section>

        {/* ── HEADROOM ANALYSIS ── */}
        <section style={card}>
          <div style={sectionTitle}>
            Headroom Analysis
            <div style={rule} />
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 12, marginBottom: hasRoundData ? 16 : 0 }}>
            {[
              { label: "Total Allotted",       value: hasRoundData ? fmtN(sharesAllotted)  : "—", sub: hasRoundData ? `at ${fmtGBP(pps, 4)}/share` : null, hi: false },
              { label: "Total Subscribed",     value: fmtN(totalShares),                          sub: hasInvData ? fmtGBP(totalSub) + " committed" : null,    hi: false },
              { label: "Headroom (Shares)",    value: hasRoundData ? fmtN(headroomShares)   : "—", sub: isOver ? "Oversubscribed" : null, hi: true, over: isOver },
              { label: "Headroom (£)",         value: hasRoundData ? fmtGBP(headroomGBP)    : "—", sub: null,                            hi: true, over: isOver },
            ].map((item, j) => (
              <div key={j} style={{
                background: item.hi ? (item.over ? C.redFaint : C.blueLight) : C.stripe,
                border: `1px solid ${item.hi ? (item.over ? C.redBorder : C.blueBorder) : C.border}`,
                borderRadius: 8, padding: "16px 18px",
              }}>
                <div style={{ fontSize: 11, fontWeight: 600, color: C.muted, textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 8 }}>
                  {item.label}
                </div>
                <div style={{
                  fontFamily: "'IBM Plex Mono', monospace", fontSize: 19, fontWeight: 500,
                  color: item.hi ? (item.over ? C.red : C.navy) : C.text,
                }}>
                  {item.value}
                </div>
                {item.sub && (
                  <div style={{ fontSize: 11, color: item.over ? C.red : C.muted, marginTop: 4, fontWeight: item.over ? 600 : 400 }}>
                    {item.sub}
                  </div>
                )}
              </div>
            ))}
          </div>

          {hasRoundData && (
            <>
              <div style={{ height: 5, background: C.border, borderRadius: 99, overflow: "hidden" }}>
                <div style={{
                  height: "100%", width: pctFilled + "%",
                  background: isOver ? C.red : pctFilled >= 90 ? "#1a7f4e" : C.blue,
                  borderRadius: 99, transition: "width 0.4s ease",
                }} />
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", marginTop: 6, fontSize: 11, color: C.muted }}>
                <span>{pctFilled.toFixed(1)}% of round filled</span>
                <span>{fmtN(totalShares)} / {fmtN(sharesAllotted)} shares</span>
              </div>
            </>
          )}
        </section>

        {/* ── EXPORT ── */}
        <button
          onClick={downloadExcel}
          disabled={!hasRoundData}
          style={{
            display: "flex", alignItems: "center", justifyContent: "center", gap: 10,
            background: hasRoundData ? C.navy : "#c8d0dc",
            border: "none", color: "#fff",
            cursor: hasRoundData ? "pointer" : "not-allowed",
            padding: "15px 28px", borderRadius: 10,
            fontSize: 14, fontWeight: 600,
            fontFamily: "'IBM Plex Sans', sans-serif",
            width: "100%",
            boxShadow: hasRoundData ? "0 2px 10px rgba(27,45,79,0.25)" : "none",
          }}
        >
          <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
            <path d="M8 1v9M5 7l3 3 3-3M1 11v1.5A2.5 2.5 0 003.5 15h9a2.5 2.5 0 002.5-2.5V11"
              stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
          Export to Excel (.xlsx) with Formulas
        </button>

      </div>
    </div>
  );
}
