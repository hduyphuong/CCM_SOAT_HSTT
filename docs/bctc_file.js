// ══════════════════════════════════════════════════════════════════════════════════════════════
// DASHBOARD TỪ FILE EXCEL TRÊN MÁY (không cần engine)
// Anh chọn file BCTC (vd 261215_CCM_VD4_BAO_CAO_TAI_CHINH_v3.xlsx) một lần → trình duyệt nhớ file đó,
// cứ vài giây kiểm tra "ngày sửa" của file; anh bấm Lưu trong Excel là dashboard tự vẽ lại.
// File đọc ngay trong trình duyệt (SheetJS) — KHÔNG gửi lên mạng, không qua engine.
// Số đọc từ giá trị Excel đã tính (sheet BC_TongQuan_In, _DB, Chi phí gián tiếp) — trang không tự tính lại.
// ══════════════════════════════════════════════════════════════════════════════════════════════
(function () {
  const XLSX_CDN = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
  const CHU_KY = 5000;                                   // ms – chu kỳ kiểm tra file đã đổi chưa
  const S = {handle: null, file: null, mod: 0, timer: null, data: null, loi: null, ten: ""};
  const coFSA = "showOpenFilePicker" in window;
  const q = s => document.querySelector(s);
  const e_ = s => String(s ?? "").replace(/[&<>"]/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}[c]));

  // ── CSS riêng (theo màu thương hiệu của trang: tím --pur, cam --ora) ──
  const css = document.createElement("style");
  css.textContent = `
  #t-tqx{--x-ink:#1f1a3a;--x-mu:#6b6688;--x-ln:#ebe8f3;--x-bg:#faf9fd;--x-ok:#0f8a5f;--x-er:#c0362c;--x-st:#a7a2c3;--x-st2:#d9d5ea}
  #t-tqx .xbar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:#fff;border:1px solid var(--x-ln);border-radius:14px;padding:12px 16px;box-shadow:var(--sh)}
  #t-tqx .xbar b{color:var(--pur)}#t-tqx .xbar .note{flex:1;min-width:200px}
  #t-tqx .live{display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:600;color:var(--x-mu)}
  #t-tqx .live i{width:8px;height:8px;border-radius:50%;background:#bbb}#t-tqx .live.on i{background:#34c77b;box-shadow:0 0 0 3px rgba(52,199,123,.2);animation:xnhip 2s infinite}
  @keyframes xnhip{50%{box-shadow:0 0 0 6px rgba(52,199,123,.05)}}
  #t-tqx .xhero{background:linear-gradient(120deg,#2c2156,var(--pur) 55%,#6b2f5f);color:#fff;border-radius:16px;padding:18px 22px;display:flex;align-items:center;gap:18px;flex-wrap:wrap;box-shadow:var(--sh)}
  #t-tqx .xhero h2{margin:0;font-size:20px;letter-spacing:.01em}#t-tqx .xhero .sub{font-size:12px;color:#d9d2f2;margin-top:2px}
  #t-tqx .xhero .cut{margin-left:auto;text-align:right}#t-tqx .xhero .cut small{display:block;font-size:10px;letter-spacing:.14em;color:#c9bfe8}
  #t-tqx .xhero .cut b{font-size:22px}
  #t-tqx .badge{display:inline-block;margin-top:6px;padding:3px 10px;border-radius:999px;font-size:11.5px;font-weight:700}
  #t-tqx .badge.ok{background:rgba(52,199,123,.18);color:#8ff0c0}#t-tqx .badge.er{background:rgba(239,83,80,.22);color:#ffb3ae}
  #t-tqx .xk{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}
  #t-tqx .xk>div{background:#fff;border:1px solid var(--x-ln);border-radius:14px;padding:14px 16px 12px;box-shadow:var(--sh);border-left:4px solid var(--ora)}
  #t-tqx .xk>div:nth-child(2){border-left-color:var(--x-st)}#t-tqx .xk>div:nth-child(3),#t-tqx .xk>div:nth-child(4){border-left-color:var(--x-ok)}
  #t-tqx .xk span{font-size:11px;font-weight:700;letter-spacing:.06em;color:var(--x-mu);text-transform:uppercase}
  #t-tqx .xk b{display:block;font-size:27px;font-weight:800;color:var(--x-ink);font-variant-numeric:tabular-nums;margin:2px 0}
  #t-tqx .xk em{font-style:normal;font-size:12px;color:var(--x-mu)}#t-tqx .xk em.up{color:var(--x-ok);font-weight:700}#t-tqx .xk em.dn{color:var(--x-er);font-weight:700}
  #t-tqx .xc{background:#fff;border:1px solid var(--x-ln);border-radius:14px;box-shadow:var(--sh);overflow:hidden}
  #t-tqx .xc h4{margin:0;padding:12px 16px;font-size:13.5px;color:var(--x-ink);border-bottom:1px solid var(--x-ln);display:flex;gap:8px;align-items:center}
  #t-tqx .xc h4::before{content:"";width:4px;height:15px;border-radius:3px;background:var(--ora)}
  #t-tqx .xc h4 small{font-weight:500;color:var(--x-mu)}#t-tqx .xc .in{padding:12px 16px}
  #t-tqx .g2{display:grid;grid-template-columns:1fr 1.35fr;gap:14px}#t-tqx .g3{display:grid;grid-template-columns:.9fr 1.1fr 1.1fr;gap:14px}
  #t-tqx .g2b{display:grid;grid-template-columns:1.3fr 1fr;gap:14px}
  #t-tqx .pg{display:grid;grid-template-columns:190px 1fr 70px 170px;gap:12px;align-items:center;font-size:13px;margin:7px 0}
  #t-tqx .pg .tr{height:14px;background:#f0eef6;border-radius:99px;overflow:hidden}#t-tqx .pg .tr i{display:block;height:100%;border-radius:99px;transition:width 1.2s cubic-bezier(.16,1,.3,1)}
  #t-tqx .pg b{text-align:right;font-variant-numeric:tabular-nums}#t-tqx .pg small{color:var(--x-mu);text-align:right}
  #t-tqx svg{width:100%;height:auto;display:block;font-family:inherit}
  #t-tqx svg text{font-size:11px;fill:#6b6688}#t-tqx svg .lb{font-size:11px;font-weight:700;fill:var(--x-ink)}#t-tqx svg .lbw{font-size:11px;font-weight:700;fill:#fff}
  #t-tqx svg .gl{stroke:#f0eef6}
  #t-tqx .lg{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--x-mu);margin-top:6px}#t-tqx .lg i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:5px;vertical-align:-1px}
  #t-tqx table.xt{width:100%;border-collapse:collapse;font-size:12.5px}#t-tqx table.xt th{font-size:10.5px;color:var(--x-mu);text-align:left;padding:7px 8px;border-bottom:1px solid var(--x-ln);text-transform:uppercase;letter-spacing:.04em}
  #t-tqx table.xt td{padding:8px;border-bottom:1px solid #f4f2f9;vertical-align:middle}#t-tqx table.xt td.n,#t-tqx table.xt th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
  #t-tqx table.xt tfoot td{font-weight:800;background:#fff6ec;border-top:1px solid var(--ora)}
  #t-tqx .rk{display:inline-grid;place-items:center;width:22px;height:22px;border-radius:7px;background:#fff1e8;color:var(--ora);font-weight:800;font-size:12px}
  #t-tqx .dv{font-size:11px;color:var(--x-mu)}#t-tqx .dv.er{color:var(--x-er);font-weight:700}
  #t-tqx .ck{display:flex;gap:10px;align-items:center;padding:8px 0;border-bottom:1px solid #f4f2f9;font-size:13px}
  #t-tqx .ck i{flex:none;width:22px;height:22px;border-radius:7px;display:grid;place-items:center;color:#fff;font-style:normal;font-weight:800;font-size:12px}
  #t-tqx .ck i.ok{background:var(--x-ok)}#t-tqx .ck i.wa{background:var(--amb)}
  #t-tqx .cash{display:grid;grid-template-columns:repeat(5,1fr);background:#241b47;border-radius:14px;overflow:hidden;box-shadow:var(--sh)}
  #t-tqx .cash>div{padding:13px 16px;border-left:1px solid rgba(255,255,255,.08)}#t-tqx .cash>div:first-child{border-left:0}
  #t-tqx .cash span{font-size:10.5px;font-weight:700;letter-spacing:.08em;color:var(--amb);text-transform:uppercase}
  #t-tqx .cash b{display:block;font-size:21px;color:#fff;margin:3px 0 1px;font-variant-numeric:tabular-nums}#t-tqx .cash b.neg{color:#ffb3ae}
  #t-tqx .cash small{font-size:11px;color:#a9a3c9}
  #t-tqx .xsrc{font-size:11.5px;color:var(--x-mu);text-align:right}
  @media(max-width:1150px){#t-tqx .xk{grid-template-columns:1fr 1fr}#t-tqx .g2,#t-tqx .g3,#t-tqx .g2b{grid-template-columns:1fr}#t-tqx .cash{grid-template-columns:1fr 1fr}#t-tqx .pg{grid-template-columns:130px 1fr 60px}#t-tqx .pg small{display:none}}
  @media print{#t-tqx .xbar{display:none}}`;
  document.head.appendChild(css);

  // ── định dạng số kiểu Việt Nam ──
  const nf = (v, d = 2) => typeof v === "number" && isFinite(v) ? v.toLocaleString("vi-VN", {minimumFractionDigits: d, maximumFractionDigits: d}) : "—";
  const tyF = v => typeof v === "number" ? nf(v / 1e9) + " tỷ" : "—";
  const trF = v => typeof v === "number" ? nf(v / 1e6, 0) + " tr" : "—";
  const pcF = (v, d = 1) => typeof v === "number" ? nf(v * 100, d) + "%" : "—";
  const dF = v => v instanceof Date ? v.toLocaleDateString("vi-VN", {day: "2-digit", month: "2-digit", year: "numeric", timeZone: "UTC"}) : (v ? String(v) : "—");

  // ── nạp SheetJS khi cần ──
  let xlsxP = null;
  const canXLSX = () => xlsxP || (xlsxP = window.XLSX ? Promise.resolve() : new Promise((ok, no) => {
    const s = document.createElement("script"); s.src = XLSX_CDN; s.onload = ok; s.onerror = () => no(new Error("Không tải được thư viện đọc Excel (SheetJS) — kiểm tra mạng"));
    document.head.appendChild(s);
  }));

  // ── nhớ file đã chọn (IndexedDB) để lần sau mở trang không phải chọn lại ──
  const idb = (mode, fn) => new Promise((ok, no) => {
    const r = indexedDB.open("ccm_tqx", 1); r.onupgradeneeded = () => r.result.createObjectStore("kv");
    r.onerror = () => no(r.error);
    r.onsuccess = () => { try { const tx = r.result.transaction("kv", mode); const st = tx.objectStore("kv"); const x = fn(st); tx.oncomplete = () => ok(x && x.result); tx.onerror = () => no(tx.error) } catch (er) { no(er) } };
  });
  const luuHandle = h => idb("readwrite", st => st.put(h, "file")).catch(() => {});
  const layHandle = () => idb("readonly", st => st.get("file")).catch(() => null);

  // ── đọc workbook → số liệu dashboard ──
  function doc(wb) {
    const sh = n => wb.Sheets[n];
    const v = (ws, a) => ws && ws[a] ? ws[a].v : undefined;
    const so = (ws, a) => { const x = v(ws, a); return typeof x === "number" ? x : 0 };
    const In = sh("BC_TongQuan_In") || sh("BC_TongQuan");
    if (!In) throw new Error("File không có sheet BC_TongQuan_In — chọn đúng file BÁO CÁO TÀI CHÍNH (bản v3 trở lên).");
    const M = {}; let cut = null, ten = "";
    for (let r = 1; r <= 150; r++) {
      const b = v(In, "B" + r), c = String(v(In, "C" + r) ?? "");
      // mã chỉ tiêu ở cột B, từ khung C trở xuống (khung B. CHỈ SỐ CHÍNH dùng số thứ tự trùng mã)
      if (r >= 20 && b !== undefined && b !== null && String(b).trim() !== "") M[String(b).trim()] = v(In, "D" + r);
      if (/^Ngày chốt số liệu/.test(c)) cut = v(In, "D" + r);
      if (/^Dự án:/.test(c)) ten = c.replace(/^Dự án:\s*/, "");
    }
    const m = k => typeof M[k] === "number" ? M[k] : 0;
    if (!Object.values(M).some(x => typeof x === "number" && x !== 0))
      throw new Error("File chưa có số đã tính — mở file bằng Excel, bấm Lưu (Ctrl+S) một lần rồi chọn lại.");
    const dn = x => typeof x === "number" ? new Date(Math.round((x - 25569) * 864e5)) : null;   // số ngày Excel → ngày (UTC)
    const qc = [4, 5, 6, 7].map(r => so(In, "L" + r));
    const db = sh("_DB"), cg = sh("Chi phí gián tiếp");
    const rows = (r1, r2, cols) => { const o = []; for (let r = r1; r <= r2; r++) o.push(cols.map(c => v(db, c + r))); return o };
    const d = {
      ten, cut: dn(cut),
      dt: m("3"), dtGoc: m("1"), ps: m("2"), nt: m("3a"), htGT: m("3b"), ns: m("4"), th: m("5"), trich: m("6"), dp: m("7"), cpKy: m("8"),
      etc: m("10"), eac: m("11"), ln: m("12"), ts: m("13"), ts0: m("14"), bd: m("15"), cl: m("16"),
      cdtTT: m("17"), cdtGiu: m("18"), tuCdt: m("19"), traDT: m("20"), tuDT: m("21"), conTra: m("22"), dong: m("23"),
      chuaDV: m("24"), nsChuaDV: m("25"), psChuaKy: m("26"), hmLo: m("27"), vuot: m("28"), qcLech: qc.reduce((a, x) => a + Math.abs(x), 0),
      batDau: v(cg, "M2"), ketThuc: v(cg, "M3"), coDB: !!db
    };
    if (db) {
      d.hm = rows(4, 13, ["A", "B", "C", "D", "E"]).map(([t, dt, cp, ln, ts]) => ({t, dt: +dt || 0, cp: +cp || 0, ln: +ln || 0, ts: +ts || 0}));
      d.nhom = rows(4, 7, ["H", "I", "J", "K"]).map(([t, ns, th, p]) => ({t, ns: +ns || 0, th: +th || 0, p: +p || 0}));
      d.thang = rows(4, 40, ["M", "N", "O"]).filter(([t]) => t).map(([t, x, lk]) => ({t, x: +x || 0, lk: +lk || 0}));
      // chỉ hiện các tháng đã có chi phí + 2 tháng kế tiếp (không kéo đường lũy kế phẳng tới cuối HĐ)
      let cuoi = -1; d.thang.forEach((m, i) => { if (m.x) cuoi = i });
      d.thang = d.thang.slice(0, Math.max(6, cuoi + 3));
      d.top = rows(4, 8, ["Z", "AA", "AB", "AC"]).map(([t, dv, ns, p]) => ({t, dv, ns: +ns || 0, p: +p || 0}));
      d.wf = rows(4, 9, ["AD", "AE", "AF"]).map(([t, b, x]) => ({t, b: +b || 0, x: +x || 0}));
      d.loTen = v(db, "F14") || "";
    }
    const bd = dn(d.batDau), kt = dn(d.ketThuc);
    d.tgQua = bd && kt && d.cut ? Math.max(0, Math.min(1, (d.cut - bd) / (kt - bd))) : null;
    d.conNgay = kt && d.cut ? Math.max(0, Math.round((kt - d.cut) / 864e5)) : null;
    d.tongNgay = bd && kt ? Math.round((kt - bd) / 864e5) : null;
    return d;
  }

  // ── biểu đồ SVG thuần (không thư viện) ──
  const C = {pur: "#3B2D6F", ora: "#E8552A", amb: "#F5A623", ok: "#0f8a5f", st: "#a7a2c3", st2: "#d9d5ea", ink: "#1f1a3a"};
  const nice = mx => { if (mx <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(mx))); return [1, 2, 2.5, 5, 10].map(k => k * p).find(k => k >= mx) || mx };
  function luoi(W, H, L, T, B, max, fmt = x => nf(x, 0), n = 4) {
    let s = ""; for (let i = 0; i <= n; i++) { const y = T + (H - T - B) * (1 - i / n), val = max * i / n;
      s += `<line class="gl" x1="${L}" x2="${W - 8}" y1="${y}" y2="${y}"/><text x="${L - 6}" y="${y + 4}" text-anchor="end">${fmt(val)}</text>` } return s;
  }
  function thacNuoc(wf) {
    const W = 560, H = 300, L = 44, T = 16, B = 34, n = wf.length, bw = (W - L - 16) / n;
    const max = nice(Math.max(...wf.map(s => s.b + s.x)) * 1.05), y = val => T + (H - T - B) * (1 - val / max);
    const mau = [C.pur, C.ora, C.ora, C.st, C.st2, C.ok];
    let s = luoi(W, H, L, T, B, max);
    wf.forEach((st, i) => { const x = L + i * bw + bw * .18, w = bw * .64, y1 = y(st.b + st.x), h = Math.max(1, y(st.b) - y1);
      s += `<rect x="${x}" y="${y1}" width="${w}" height="${h}" rx="3" fill="${mau[i] || C.st}"/>`;
      if (i < n - 1) s += `<line x1="${x + w}" x2="${x + bw}" y1="${i === 0 ? y1 : y(st.b)}" y2="${i === 0 ? y1 : y(st.b)}" stroke="#cfcae3" stroke-dasharray="3 3"/>`;
      s += `<text class="${h > 18 ? "lbw" : "lb"}" x="${x + w / 2}" y="${h > 18 ? y1 + 15 : y1 - 5}" text-anchor="middle">${nf(st.x, 1)}</text>`;
      s += `<text x="${x + w / 2}" y="${H - 14}" text-anchor="middle">${e_(st.t)}</text>` });
    return `<svg viewBox="0 0 ${W} ${H}">${s}</svg>`;
  }
  function cotCum(cats, series, opt = {}) {
    const W = opt.W || 640, H = opt.H || 300, L = 40, T = 14, B = opt.B || 46, n = cats.length, gw = (W - L - 12) / n;
    const max = nice(Math.max(...series.flatMap(s => s.v)) * 1.08), y = val => T + (H - T - B) * (1 - val / max);
    const bw = gw * .72 / series.length;
    let s = luoi(W, H, L, T, B, max);
    cats.forEach((c, i) => { series.forEach((se, k) => { const x = L + i * gw + gw * .14 + k * bw, y1 = y(Math.max(0, se.v[i]));
        s += `<rect x="${x}" y="${y1}" width="${bw - 2}" height="${Math.max(0, y(0) - y1)}" rx="2.5" fill="${se.c}"><title>${e_(c)} · ${se.t}: ${nf(se.v[i])}</title></rect>` });
      const words = String(c).split(" "), l1 = words.slice(0, Math.ceil(words.length / 2)).join(" "), l2 = words.slice(Math.ceil(words.length / 2)).join(" ");
      s += `<text x="${L + i * gw + gw / 2}" y="${H - B + 16}" text-anchor="middle" style="font-size:10px">${e_(l1)}</text><text x="${L + i * gw + gw / 2}" y="${H - B + 29}" text-anchor="middle" style="font-size:10px">${e_(l2)}</text>` });
    return `<svg viewBox="0 0 ${W} ${H}">${s}</svg>` + `<div class="lg">${series.map(se => `<span><i style="background:${se.c}"></i>${se.t}</span>`).join("")}</div>`;
  }
  function banh(items) {
    const R = 80, r = 50, cx = 100, cy = 100, tot = items.reduce((a, x) => a + x.v, 0) || 1, mau = [C.pur, C.ora, C.st, C.st2];
    let a0 = -Math.PI / 2, s = "";
    items.forEach((it, i) => { const a1 = a0 + it.v / tot * Math.PI * 2, big = a1 - a0 > Math.PI ? 1 : 0;
      const p = (rr, a) => `${cx + rr * Math.cos(a)},${cy + rr * Math.sin(a)}`;
      s += `<path d="M${p(R, a0)} A${R},${R} 0 ${big} 1 ${p(R, a1)} L${p(r, a1)} A${r},${r} 0 ${big} 0 ${p(r, a0)} Z" fill="${mau[i]}" stroke="#fff" stroke-width="2"><title>${e_(it.t)}: ${pcF(it.v / tot)}</title></path>`;
      const am = (a0 + a1) / 2; if (it.v / tot > .05) s += `<text class="lbw" x="${cx + (R + r) / 2 * Math.cos(am)}" y="${cy + (R + r) / 2 * Math.sin(am) + 4}" text-anchor="middle">${Math.round(it.v / tot * 100)}%</text>`;
      a0 = a1 });
    s += `<text class="lb" x="${cx}" y="${cy - 2}" text-anchor="middle" style="font-size:15px">${nf(tot, 1)}</text><text x="${cx}" y="${cy + 15}" text-anchor="middle">tỷ</text>`;
    return `<svg viewBox="0 0 200 200" style="max-width:220px;margin:0 auto">${s}</svg><div class="lg" style="justify-content:center">${items.map((it, i) => `<span><i style="background:${mau[i]}"></i>${e_(it.t)}</span>`).join("")}</div>`;
  }
  function theoThang(ds) {
    const W = 520, H = 280, L = 40, R = 44, T = 16, B = 34, n = ds.length, gw = (W - L - R) / n;
    const m1 = nice(Math.max(1, ...ds.map(d => d.x)) * 1.1), m2 = nice(Math.max(1, ...ds.map(d => d.lk)) * 1.05);
    const y1 = v => T + (H - T - B) * (1 - v / m1), y2 = v => T + (H - T - B) * (1 - v / m2);
    let s = luoi(W - R + 8, H, L, T, B, m1);
    for (let i = 0; i <= 4; i++) s += `<text x="${W - R + 6}" y="${T + (H - T - B) * (1 - i / 4) + 4}">${nf(m2 * i / 4, 0)}</text>`;
    ds.forEach((d, i) => { const x = L + i * gw + gw * .2, w = gw * .6;
      s += `<rect x="${x}" y="${y1(d.x)}" width="${w}" height="${y1(0) - y1(d.x)}" rx="2.5" fill="${C.ora}"><title>${d.t}: ${nf(d.x, 0)} tr</title></rect>`;
      if (d.x) s += `<text class="lb" x="${x + w / 2}" y="${y1(d.x) - 4}" text-anchor="middle">${nf(d.x, 0)}</text>`;
      s += `<text x="${x + w / 2}" y="${H - 14}" text-anchor="middle" style="font-size:10px">${e_(d.t)}</text>` });
    s += `<polyline fill="none" stroke="${C.pur}" stroke-width="2.5" points="${ds.map((d, i) => [i, d]).filter(([i]) => i <= ds.reduce((c, d, j) => d.x ? j : c, 0)).map(([i, d]) => `${L + i * gw + gw / 2},${y2(d.lk)}`).join(" ")}"/>`;
    return `<svg viewBox="0 0 ${W} ${H}">${s}</svg><div class="lg"><span><i style="background:${C.ora}"></i>Chi phí trong tháng (tr)</span><span><i style="background:${C.pur}"></i>Lũy kế (trục phải)</span></div>`;
  }

  // ── vẽ toàn màn ──
  function ve() {
    const el = q("#t-tqx");
    const thanh = `<div class="xbar"><span class="live ${S.timer && S.data ? "on" : ""}"><i></i>${S.timer && S.data ? "Đang theo dõi file" : "Chưa theo dõi"}</span>
      <div class="note">${S.ten ? `File: <b>${e_(S.ten)}</b>${S.mod ? ` · lưu lúc ${new Date(S.mod).toLocaleString("vi-VN")}` : ""}` :
        "Chọn file <b>BÁO CÁO TÀI CHÍNH</b> (.xlsx) trên máy anh — trang đọc trực tiếp, không gửi file lên mạng."}
        ${coFSA ? " Bấm Lưu trong Excel là dashboard tự cập nhật sau vài giây." : " <b>Trình duyệt này không hỗ trợ tự cập nhật</b> — dùng Chrome/Edge, hoặc chọn lại file sau mỗi lần lưu."}</div>
      ${S.handle && !S.timer ? `<button class="btn" data-x="quyen">↻ Mở lại file lần trước</button>` : ""}
      <button class="${S.data ? "btn2" : "btn"}" data-x="chon">📂 ${S.data ? "Đổi file" : "Chọn file Excel"}</button>
      <input type="file" accept=".xlsx,.xlsm" class="hide" data-x="inp"></div>`;
    if (S.loi) { el.innerHTML = thanh + `<div class="card"><div class="empty">${e_(S.loi)}</div></div>`; noi(el); return }
    if (!S.data) { el.innerHTML = thanh + `<div class="card"><div class="empty">Chưa có dữ liệu. Chọn file BCTC để xem dashboard.<br><span class="note">Gợi ý: file 261215_CCM_VD4_BAO_CAO_TAI_CHINH (bản có sheet BC_TongQuan_In và _DB).</span></div></div>`; noi(el); return }
    const d = S.data, vuot = d.cl < -0.5;
    const ck = [
      [d.trich === 0, d.trich === 0 ? "Trích trước: chưa nhập — tỷ suất chưa chốt được" : `Trích trước: ${tyF(d.trich)} đã ghi nhận`],
      [d.chuaDV > 0, d.chuaDV > 0 ? `Ngân sách chưa có đơn vị: ${d.chuaDV} mã — ${tyF(d.nsChuaDV)}` : "Mọi mã ngân sách đã có đơn vị thực hiện"],
      [d.hmLo > 0, d.hmLo > 0 ? `Hạng mục lỗ: ${e_(d.loTen || d.hmLo + " hạng mục")}` : "Không có hạng mục lỗ"],
      [d.vuot > 0, d.vuot > 0 ? `${d.vuot} dòng ngân sách dự báo vượt` : "Không có dòng ngân sách dự báo vượt"],
      [d.dong < 0, `Dòng tiền ròng: ${trF(d.dong)}${d.dong < 0 ? " (đang ứng vốn)" : ""}`],
      [d.qcLech !== 0, d.qcLech !== 0 ? "Lệch số liệu giữa các sheet — mở BC_TongQuan_In cột K–L" : "Số liệu các sheet khớp nhau"]];
    const pg = [["Thời gian đã qua", d.tgQua, C.st, d.conNgay != null ? `còn ${nf(d.conNgay, 0)} / ${nf(d.tongNgay, 0)} ngày` : ""],
                ["Giá trị nghiệm thu CĐT", d.htGT, C.ok, `${nf(d.nt / 1e9)} / ${nf(d.dt / 1e9)} tỷ`],
                ["Chi phí đã thực hiện", d.ns ? d.th / d.ns : 0, C.ora, `${nf(d.th / 1e9)} / ${nf(d.ns / 1e9)} tỷ`]];
    el.innerHTML = thanh + `
    <div class="xhero"><div><h2>${e_(d.ten || "Dự án")}</h2><div class="sub">Báo cáo tài chính tổng quan · đọc trực tiếp từ file Excel trên máy</div>
      <span class="badge ${vuot ? "er" : "ok"}">${vuot ? "▼ DỰ BÁO VƯỢT NGÂN SÁCH" : "● TRONG NGÂN SÁCH"}</span></div>
      <div class="cut"><small>CHỐT SỐ LIỆU</small><b>${dF(d.cut)}</b></div></div>
    <div class="xk">
      <div><span>Doanh thu hợp đồng</span><b>${tyF(d.dt)}</b><em>chưa VAT${d.ps ? ` · gồm PS ${tyF(d.ps)}` : ""}</em></div>
      <div><span>Chi phí dự kiến (EAC)</span><b>${tyF(d.eac)}</b><em>Ngân sách ${tyF(d.ns)} · chênh ${tyF(d.cl)}</em></div>
      <div><span>Lợi nhuận dự kiến</span><b style="${d.ln < 0 ? "color:#c0362c" : ""}">${tyF(d.ln)}</b><em>doanh thu − chi phí dự kiến</em></div>
      <div><span>Tỷ suất lợi nhuận</span><b>${pcF(d.ts, 2)}</b><em class="${d.bd >= 0 ? "up" : "dn"}">${d.bd >= 0 ? "▲" : "▼"} ${pcF(Math.abs(d.bd), 2)} so với NS ban đầu (${pcF(d.ts0, 2)})</em></div></div>
    <div class="xc"><h4>Tiến độ dự án <small>· thời gian đã qua so với giá trị làm được và tiền đã tiêu</small></h4><div class="in">
      ${pg.map(([t, p, c, s]) => `<div class="pg"><span>${t}</span><div class="tr"><i style="width:${(Math.max(0, Math.min(1, p || 0)) * 100).toFixed(1)}%;background:${c}"></i></div><b>${pcF(p)}</b><small>${s}</small></div>`).join("")}</div></div>
    ${d.coDB ? `
    <div class="g2">
      <div class="xc"><h4>Từ doanh thu đến lợi nhuận <small>· tỷ đ, theo ngân sách</small></h4><div class="in">${thacNuoc(d.wf)}</div></div>
      <div class="xc"><h4>Doanh thu & chi phí trực tiếp theo hạng mục <small>· tỷ đ</small></h4><div class="in">${cotCum(d.hm.map(x => x.t), [{t: "Doanh thu", v: d.hm.map(x => x.dt), c: C.pur}, {t: "CP trực tiếp", v: d.hm.map(x => x.cp), c: C.ora}])}</div></div></div>
    <div class="g3">
      <div class="xc"><h4>Cơ cấu ngân sách</h4><div class="in">${banh(d.nhom.map(x => ({t: x.t, v: x.ns})))}</div></div>
      <div class="xc"><h4>Chi phí thực hiện theo tháng <small>· triệu đ</small></h4><div class="in">${theoThang(d.thang)}</div></div>
      <div class="xc"><h4>Ngân sách vs thực hiện theo nhóm</h4><div class="in"><table class="xt"><thead><tr><th>Nhóm</th><th class="n">NS (tỷ)</th><th class="n">Đã TH</th><th class="n">% TH</th></tr></thead><tbody>
        ${d.nhom.map((x, i) => `<tr><td style="box-shadow:inset 3px 0 0 ${[C.pur, C.ora, C.st, C.st2][i]};padding-left:10px"><b>${e_(x.t)}</b></td><td class="n">${nf(x.ns)}</td><td class="n">${nf(x.th)}</td><td class="n"><b>${pcF(x.p)}</b></td></tr>`).join("")}</tbody>
        <tfoot><tr><td>Tổng cộng</td><td class="n">${nf(d.nhom.reduce((a, x) => a + x.ns, 0))}</td><td class="n">${nf(d.nhom.reduce((a, x) => a + x.th, 0))}</td><td class="n">${pcF(d.nhom.reduce((a, x) => a + x.th, 0) / (d.nhom.reduce((a, x) => a + x.ns, 0) || 1))}</td></tr></tfoot></table>
        <p class="note" style="margin:10px 0 0">Gián tiếp + dự phòng / doanh thu: <b>${pcF(((d.nhom[2]?.ns || 0) + (d.nhom[3]?.ns || 0)) * 1e9 / (d.dt || 1))}</b> · Chi phí trực tiếp / doanh thu: <b>${pcF(((d.nhom[0]?.ns || 0) + (d.nhom[1]?.ns || 0)) * 1e9 / (d.dt || 1))}</b></p></div></div></div>
    <div class="g2b">
      <div class="xc"><h4>5 khoản ngân sách lớn nhất</h4><div class="in"><table class="xt"><thead><tr><th>#</th><th>Khoản ngân sách · đơn vị thực hiện</th><th class="n">NS (tỷ)</th><th class="n">% TH</th></tr></thead><tbody>
        ${d.top.map((x, i) => `<tr><td><span class="rk">${i + 1}</span></td><td><b>${e_(x.t)}</b><div class="dv ${/^Chưa/.test(x.dv || "") ? "er" : ""}">${e_(x.dv || "")}</div></td><td class="n"><b>${nf(x.ns)}</b></td><td class="n">${pcF(x.p)}</td></tr>`).join("")}</tbody></table></div></div>
      <div class="xc"><h4>Kiểm soát & cảnh báo</h4><div class="in">${ck.map(([xau, t]) => `<div class="ck"><i class="${xau ? "wa" : "ok"}">${xau ? "!" : "✓"}</i><span>${t}</span></div>`).join("")}</div></div></div>`
    : `<div class="card"><div class="empty">File chưa có sheet _DB (dữ liệu biểu đồ) — dùng bản BCTC v3 trở lên để có đủ biểu đồ.</div></div>`}
    <div class="cash">
      <div><span>CĐT đã thanh toán</span><b>${tyF(d.cdtTT)}</b><small>giữ lại ${tyF(d.cdtGiu)}</small></div>
      <div><span>Đã trả đối tác</span><b>${trF(d.traDT)}</b><small>NTP · NCC · dịch vụ</small></div>
      <div><span>Tạm ứng chưa hoàn</span><b>${trF(d.tuDT)}</b><small>thu hồi trước quyết toán</small></div>
      <div><span>Còn phải trả</span><b>${trF(d.conTra)}</b><small>đã thực hiện, chưa trả</small></div>
      <div><span>Dòng tiền ròng</span><b class="${d.dong < 0 ? "neg" : ""}">${trF(d.dong)}</b><small>thu CĐT − chi đối tác</small></div></div>
    <div class="xsrc">Nguồn: file Excel trên máy anh (sheet BC_TongQuan_In · _DB · Chi phí gián tiếp) — trang chỉ đọc giá trị Excel đã tính, không gửi file lên mạng.</div>`;
    noi(el);
  }
  function noi(el) {
    const b = el.querySelector('[data-x="chon"]'), inp = el.querySelector('[data-x="inp"]'), qn = el.querySelector('[data-x="quyen"]');
    if (b) b.onclick = chon; if (inp) inp.onchange = e => { const f = e.target.files[0]; if (f) { dungTheoDoi(); S.handle = null; docFile(f) } };
    if (qn) qn.onclick = async () => { try { if (await S.handle.requestPermission({mode: "read"}) === "granted") batDau() } catch (er) { S.loi = er.message; ve() } };
  }

  async function docFile(f) {
    try {
      await canXLSX();
      const wb = XLSX.read(await f.arrayBuffer(), {type: "array"});
      S.data = doc(wb); S.loi = null; S.ten = f.name; S.mod = f.lastModified;
    } catch (er) { S.loi = er.message || String(er); }
    if (document.querySelector("#t-tqx") && !q("#t-tqx").classList.contains("hide")) ve();
  }
  async function kiem() {                                             // gọi định kỳ: file đổi thì đọc lại
    if (!S.handle) return;
    try { const f = await S.handle.getFile(); if (f.lastModified !== S.mod) await docFile(f) }
    catch (er) { /* Excel đang ghi file – thử lại ở chu kỳ sau */ }
  }
  function dungTheoDoi() { if (S.timer) clearInterval(S.timer); S.timer = null }
  async function batDau() {
    dungTheoDoi(); S.mod = 0; await kiem(); S.timer = setInterval(kiem, CHU_KY); ve();
  }
  async function chon() {
    if (!coFSA) { q('#t-tqx [data-x="inp"]').click(); return }
    try {
      const [h] = await window.showOpenFilePicker({types: [{description: "Excel", accept: {"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx", ".xlsm"]}}], multiple: false});
      S.handle = h; luuHandle(h); batDau();
    } catch (er) { if (er.name !== "AbortError") { S.loi = er.message; ve() } }
  }
  // về lại tab sau khi chuyển cửa sổ (vd vừa lưu trong Excel) ⇒ kiểm ngay, không đợi chu kỳ
  document.addEventListener("visibilitychange", () => { if (!document.hidden) kiem() });
  window.addEventListener("focus", kiem);

  window.tabTQX = async function () {
    if (!S.handle && coFSA) {
      const h = await layHandle();
      if (h) { S.handle = h; S.ten = h.name;
        try { if (await h.queryPermission({mode: "read"}) === "granted") { batDau(); return } } catch {} }
    }
    ve();
  };
})();
