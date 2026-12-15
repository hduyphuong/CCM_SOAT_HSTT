// ══════════════════════════════════════════════════════════════════════════════════════════════
// NGUỒN SỐ LIỆU: FILE EXCEL BCTC TRÊN MÁY (không cần engine)
// Cụm báo cáo (Tổng quan · Hợp đồng · Bill · BC tài chính · Đối tác) giữ nguyên — chỉ đổi chỗ lấy DL:
// anh chọn file *_BAO_CAO_TAI_CHINH_v4.xlsx một lần → trang dựng DL đúng cấu trúc như engine trả về.
// File đọc ngay trong trình duyệt (SheetJS), KHÔNG gửi lên mạng. Anh lưu file trong Excel ⇒ vài giây sau trang tự vẽ lại.
// Trang chỉ đọc giá trị Excel đã tính (BC_TongQuan_In, R_NS, HD_DoiTac, TT_CDT, DongTien, Kiem_Tra, A. BCTC, Data, Data-Thanh toán);
// phần duy nhất trang tự cộng là gom dòng Data-Thanh toán theo (HĐ, lần thanh toán) để ra Bill.
// ══════════════════════════════════════════════════════════════════════════════════════════════
(function () {
  const XLSX_CDN = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
  const CHU_KY = 5000;
  // ds: các dự án là file Excel đã nạp {key "xl:<id>", handle, ten (tên file), ten_da, dl, mod, loi}; cur = key đang chọn
  const X = {ds: [], cur: null, timer: null};
  const coFSA = "showOpenFilePicker" in window;
  window.NGUON_EXCEL = X;

  // ── thư viện + nhớ file ──
  let xlsxP = null;
  const canXLSX = () => xlsxP || (xlsxP = window.XLSX ? Promise.resolve() : new Promise((ok, no) => {
    const s = document.createElement("script"); s.src = XLSX_CDN; s.onload = ok;
    s.onerror = () => { xlsxP = null; no(new Error("Không tải được thư viện đọc Excel (SheetJS) — kiểm tra mạng")) }; document.head.appendChild(s);
  }));
  const idb = (mode, fn) => new Promise((ok, no) => {
    const r = indexedDB.open("ccm_nguon_excel", 1); r.onupgradeneeded = () => r.result.createObjectStore("kv"); r.onerror = () => no(r.error);
    r.onsuccess = () => { try { const tx = r.result.transaction("kv", mode), x = fn(tx.objectStore("kv")); tx.oncomplete = () => ok(x && x.result); tx.onerror = () => no(tx.error) } catch (e) { no(e) } };
  });
  const luuDS = () => idb("readwrite", st => st.put(X.ds.map(f => ({key: f.key, handle: f.handle, ten: f.ten, ten_da: f.ten_da, buf: f.handle ? null : f.buf, mod0: f.mod0})), "ds")).catch(() => {});
  const layDS = () => idb("readonly", st => st.get("ds")).catch(() => null);
  const layCu = () => idb("readonly", st => st.get("file")).catch(() => null);         // bản trước: 1 file

  // ── tiện ích đọc ô ──
  const iso = n => typeof n === "number" ? new Date(Math.round((n - 25569) * 864e5)).toISOString().slice(0, 10) : (n ? String(n) : null);
  const so = v => typeof v === "number" && isFinite(v) ? v : 0;
  const soN = v => typeof v === "number" && isFinite(v) ? v : null;
  const tx = v => v == null ? "" : String(v).trim();
  function bang(ws, r1, cot, khoa) {                                  // đọc khối dòng → list object (dừng ở 200 dòng trống liên tiếp)
    const out = [], R = XLSX.utils.decode_range(ws["!ref"] || "A1").e.r + 1;
    for (let r = r1; r <= R; r++) {
      const o = {}; for (const [k, c] of Object.entries(cot)) { const x = ws[c + r]; o[k] = x ? x.v : null }
      if (tx(o[khoa]) !== "") { o._r = r; out.push(o) }
    }
    return out;
  }
  const LOAI = {"ĐTC": "Đội thi công", "NTP": "Thầu phụ", "NCC": "Nhà cung cấp", "DVK": "Dịch vụ khác", "CĐT": "Chủ đầu tư", "NB": "Nội bộ"};
  const R1 = {   // mã mục R1_CVR của engine ← mã chỉ tiêu ở BC_TongQuan_In cột B
    "1": ["1", "Hợp đồng với CĐT — bản gốc"], "2": ["2", "Phụ lục / phát sinh với CĐT"], "3": ["3", "DOANH THU ĐIỀU CHỈNH"],
    "3a": ["3a", "Giá trị đã nghiệm thu với CĐT (lũy kế)"], "4": ["5", "Chi phí đã thực hiện (lũy kế)"], "5": ["9", "Cam kết đã giao đơn vị, chưa thực hiện"],
    "6": ["6", "Trích trước"], "7": ["7", "Dự phòng rủi ro"], "8": ["8", "TỔNG CHI PHÍ ĐẾN KỲ"], "9": ["10", "Chi phí còn lại để hoàn thành"],
    "10": ["11", "EAC — chi phí cuối dự kiến"], "11": ["12", "Biên lợi nhuận dự kiến"], "12": ["13", "Tỷ suất lợi nhuận dự kiến"],
    "13": ["14", "Tỷ suất ngân sách ban đầu / kỳ trước"], "14": ["15", "Biến động so kỳ trước"], "15": ["17", "CĐT: tiền được thanh toán theo HSTT (lũy kế)"],
    "16": ["18", "CĐT đang giữ lại của mình"], "17": ["19", "Tạm ứng CĐT chưa thu hồi"], "18": ["21", "Tạm ứng đối tác chưa hoàn"], "19": [null, "Mình đang giữ lại của đối tác"]};

  // ── workbook BCTC → DL (đúng cấu trúc /du-lieu của engine) ──
  function dung(wb, ten_file, mod) {
    const chuan = n => String(n).replace(/^[A-Z]{0,2}\d*(\.\d+)*\.\s*/i, "").trim().toLowerCase();   // "B1. BCTC" ≡ "A. BCTC", "B3.Data-Thanh toán" ≡ "Data-Thanh toán"
    const S = n => { const k = wb.SheetNames.find(x => x === n) || wb.SheetNames.find(x => chuan(x) === chuan(n)), w = k && wb.Sheets[k]; if (!w) throw new Error(`File thiếu sheet "${n}" — dùng file BCTC bản v4 trở lên (có HD_DoiTac, TT_CDT, R_NS, DongTien, Kiem_Tra).`); return w };
    const In = S("BC_TongQuan_In"), NS = S("R_NS"), HD = S("HD_DoiTac"), TC = S("TT_CDT"), DT = S("DongTien"), KT = S("Kiem_Tra"), AB = S("A. BCTC"), DA = S("Data"), TT = S("Data-Thanh toán");
    const v = (ws, a) => ws[a] ? ws[a].v : undefined;
    // R1 / CVR
    const M = {}; let moc = null, ten = "", cdt = "";
    for (let r = 1; r <= 150; r++) {
      const b = v(In, "B" + r), c = tx(v(In, "C" + r));
      if (r >= 20 && tx(b) !== "") M[tx(b)] = v(In, "D" + r);
      if (/^Ngày chốt số liệu/.test(c)) moc = v(In, "D" + r);
      if (/^Dự án:/.test(c)) ten = c.replace(/^Dự án:\s*/, "");
      if (/^Chủ đầu tư:/.test(c)) cdt = c.replace(/^Chủ đầu tư:\s*/, "");
    }
    if (!Object.values(M).some(x => typeof x === "number" && x !== 0)) throw new Error("File chưa có số đã tính — mở file bằng Excel, bấm Lưu (Ctrl+S) rồi chọn lại.");
    const cvr = {}; for (const [k, [m, t]] of Object.entries(R1)) cvr[k] = {ten: t, nguon: m ? "BC_TongQuan_In mục " + m : "chưa theo dõi", gia_tri: m ? so(M[m]) : 0, ghi: null};
    for (let r = 6; r <= 400; r++) if (tx(v(HD, "A" + r)) === "TỔNG CỘNG ĐỐI TÁC") {      // cam kết = HĐ đối tác đã ký còn lại chưa thực hiện
      cvr["5"] = {ten: "Cam kết đã ký chưa thực hiện", nguon: "HD_DoiTac – còn lại theo HĐ", gia_tri: so(v(HD, "Y" + r)), ghi: null}; break }
    const du_an = {ma: "VD4", ten: ten || ten_file, cdt, trang_thai: "Đang thi công", moc: iso(moc)};
    // Đối tác (sheet Data)
    const ds_dt = bang(DA, 9, {ten: "B", ma: "C", loai: "E"}, "ma").map(x => ({ma: tx(x.ma), ten: tx(x.ten), loai: tx(x.loai).split(" - ")[0]}));
    const dtTheoTen = {}, dtTheoMa = {}; ds_dt.forEach(d => { dtTheoTen[d.ten.toUpperCase()] = d; dtTheoMa[d.ma] = d });
    // Hợp đồng (HD_DoiTac)
    const hd = {};
    for (const x of bang(HD, 6, {ma: "A", ben: "B", mdt: "C", tdt: "D", so: "F", ngay: "G", nd: "H", ns: "I", dang: "J", vat: "L", tu: "M", tt: "N", gl: "O",
                                  trang: "P", thieu: "Q", ghi: "R", gt: "S", th: "T", ttlk: "U", tucon: "V", conno: "W", pct: "X", conlai: "Y", cb: "Z"}, "ben")) {
      const m = tx(x.ma); if (!m) continue; if (hd[m]) { hd[m].phu_luc++; continue }
      const d = dtTheoMa[tx(x.mdt)] || {}, ben = tx(x.ben) === "CĐT" ? "CĐT" : "ĐỐI TÁC";
      hd[m] = {ma_hd: m, ben, ma_doi_tac: tx(x.mdt), doi_tac: tx(x.tdt) || d.ten || tx(x.mdt), loai: LOAI[d.loai] || d.loai || "", so_hd: tx(x.so) || "(chưa nhập số HĐ)",
        ngay_ky: iso(x.ngay), noi_dung: tx(x.nd), dang: tx(x.dang), don_gia: !soN(x.gt), vat: soN(x.vat), pct_tu: soN(x.tu), pct_tt: soN(x.tt), pct_qt: soN(x.gl),
        ma_goi: tx(x.ns), gia_tri: so(x.gt), ns_pb: 0, thuc_hien: so(x.th), pct: soN(x.pct), tu_con: so(x.tucon), giu_lai: 0, khau_tru: 0, tt_lk: so(x.ttlk),
        con_lai: so(x.conlai), con_no: so(x.conno), trang_thai: tx(x.trang), canh_bao: tx(x.cb), ho_so_thieu: tx(x.thieu), den_han: {}, phu_luc: 0, dong: [], dot_cuoi: 0, ma_ns: tx(x.ns)};
    }
    // Dòng hợp đồng theo khối lượng: đối tác ← B5.1.HD_ChiTiet; CĐT ← B2.Theo doi NS (KL HĐ, đơn giá, KL lũy kế IPC)
    const tim = n => { const k = wb.SheetNames.find(x => chuan(x) === chuan(n)); return k && wb.Sheets[k] };
    const HC = tim("HD_ChiTiet");
    if (HC) for (const x of bang(HC, 6, {ma: "A", cv: "B", nd: "E", dvt: "F", kl: "G", dg: "H", lk: "J"}, "ma")) {
      const h = hd[tx(x.ma)]; if (!h || !tx(x.cv)) continue;
      h.dong.push({stt: tx(x.cv), noi_dung: tx(x.nd), dvt: tx(x.dvt), kl_hd: soN(x.kl), don_gia: soN(x.dg), ngoai: false, kl_lk: so(x.lk)});
    }
    const TN = tim("Theo doi NS"), cdt0 = Object.values(hd).find(h => h.ben === "CĐT");
    if (TN && cdt0) { const R = XLSX.utils.decode_range(TN["!ref"]).e.r + 1;
      for (let r = 14; r <= R; r++) { const kl = soN(v(TN, "M" + r)); if (!kl || !tx(v(TN, "I" + r))) continue;
        cdt0.dong.push({stt: tx(v(TN, "I" + r)), noi_dung: tx(v(TN, "J" + r)), dvt: tx(v(TN, "K" + r)), kl_hd: kl, don_gia: soN(v(TN, "Q" + r)), ngoai: false, kl_lk: so(v(TN, "AU" + r))}) } }
    if (cvr["16"]) { const c = Object.values(hd).find(h => h.ben === "CĐT"); if (c) c.giu_lai = cvr["16"].gia_tri }
    // Bill — đối tác: gom Data-Thanh toán theo (Mã HĐ cột Y, lần TT); dòng chưa gắn HĐ ⇒ HĐ tạm theo đối tác
    const bill = {};
    for (const x of bang(TT, 8, {nt: "B", lan: "C", thang: "D", j: "J", r: "R", t: "T", u: "U", y: "Y", nd: "K"}, "nt")) {
      let m = tx(x.y);
      if (!m || !hd[m]) {
        const d = dtTheoTen[tx(x.nt).toUpperCase()] || {ma: tx(x.nt), ten: tx(x.nt), loai: ""};
        m = "CHUA-HD:" + d.ma;
        hd[m] = hd[m] || {ma_hd: m, ben: "ĐỐI TÁC", ma_doi_tac: d.ma, doi_tac: d.ten, loai: LOAI[d.loai] || d.loai || "", so_hd: "(chưa có HĐ trong HD_DoiTac)", ngay_ky: null,
          noi_dung: "Thanh toán chưa gắn hợp đồng", dang: "", don_gia: true, vat: null, pct_tu: null, pct_tt: null, pct_qt: null, ma_goi: "", gia_tri: 0, ns_pb: 0, thuc_hien: 0,
          pct: null, tu_con: 0, giu_lai: 0, khau_tru: 0, tt_lk: 0, con_lai: 0, trang_thai: "Chưa có HĐ", canh_bao: "", ho_so_thieu: "Chưa có hợp đồng trong sheet HD_DoiTac",
          den_han: {}, phu_luc: 0, dong: [], dot_cuoi: 0, _tam: true};
      }
      const dot = parseInt(String(x.lan || "").replace(/\D+/g, "")) || 1, k = m + "|" + dot, th = String(x.thang || "").match(/^(\d{1,2})-(\d{4})$/);
      const b = bill[k] = bill[k] || {ma_hd: m, dot, ngay: null, han: null, da_tra: null, san_luong_ky: 0, tien_tt: 0, tam_ung: 0, hoan_ung: 0, so_dong: 0, nguon: [], con_no: 0};
      const ng = th ? `${th[2]}-${th[1].padStart(2, "0")}` : null; if (ng && (!b.ngay || ng > b.ngay)) b.ngay = ng;
      if (tx(x.j) === "Tạm ứng") b.tam_ung += so(x.r); else if (tx(x.j) !== "Vật tư-KL nhập") b.san_luong_ky += so(x.r);
      b.tien_tt += so(x.t); b.con_no += so(x.u); b.so_dong++;
      if (hd[m]._tam) { const h = hd[m]; if (tx(x.j) === "Tạm ứng") h.tu_con += so(x.r); else if (tx(x.j) !== "Vật tư-KL nhập") h.thuc_hien += so(x.r); h.tt_lk += so(x.t) }
    }
    // Bill — CĐT: sheet TT_CDT
    const hdCDT = Object.values(hd).find(h => h.ben === "CĐT");
    if (hdCDT) for (const x of bang(TC, 6, {dot: "A", ngay: "B", nt: "D", tu: "E", thu: "F", tien: "I", tra: "J", han: "K"}, "dot")) {
      const dot = parseInt(x.dot) || 0; if (!dot) continue;
      bill[hdCDT.ma_hd + "|" + dot] = {ma_hd: hdCDT.ma_hd, dot, ngay: iso(x.ngay), han: iso(x.han), da_tra: iso(x.tra), san_luong_ky: so(x.nt), tien_tt: so(x.tien),
        tam_ung: so(x.tu), hoan_ung: -so(x.thu), so_dong: 1, nguon: ["TT_CDT"], con_no: x.tra ? 0 : 1};
    }
    const lk = {}, ds_bill = Object.values(bill).sort((a, b) => a.ma_hd.localeCompare(b.ma_hd) || a.dot - b.dot).map(b => {
      const h = hd[b.ma_hd]; lk[b.ma_hd] = (lk[b.ma_hd] || 0) + b.san_luong_ky; h.dot_cuoi = Math.max(h.dot_cuoi, b.dot);
      return {...b, ben: h.ben, doi_tac: h.doi_tac, so_hd: h.so_hd, gia_tri_hd: h.gia_tri, don_gia: h.don_gia, san_luong_lk: lk[b.ma_hd],
        pct: h.gia_tri ? lk[b.ma_hd] / h.gia_tri : null, qua_app: false, tinh_trang: b.con_no > 0.5 ? (h.ben === "CĐT" ? "Chưa ghi ngày trả" : "Còn phải trả") : "Đã trả"};
    });
    // Ngân sách theo mã NS (R_NS) + đơn vị từ A. BCTC
    const dongD = (t, tu = 1) => { for (let r = tu; r <= 3000; r++) if (tx(v(AB, "D" + r)).toUpperCase() === t) return r; return 0 };
    const rCP = dongD("CHI PHÍ") || 24, rLN = dongD("LỢI NHUẬN", rCP) || 104;       // dò vùng chi phí của A. BCTC — thêm/bớt dòng vẫn đúng
    const dvTheoMa = {}; let maHT = null;
    for (let r = rCP + 1; r < rLN; r++) {
      const c = tx(v(AB, "C" + r)); if (c) { maHT = c; continue }
      if (maHT && tx(v(AB, "J" + r))) (dvTheoMa[maHT] = dvTheoMa[maHT] || []).push({ma: tx(v(AB, "K" + r)), ten: tx(v(AB, "L" + r)), du_tru: so(v(AB, "M" + r))});
    }
    const ns = bang(NS, 6, {ma: "A", ten: "B", nhom: "C", r00: "D", dc: "E", ns: "F", ck: "G", th: "H", pct: "I", etc: "J", eac: "K", chenh: "L", tu: "M", dv: "N", cb: "O", ghi: "P"}, "nhom")
      .filter(x => tx(x.ma) && tx(x.ma) !== "TỔNG").map(x => {
        const m = tx(x.ma), co = Object.values(hd).filter(h => h.ben !== "CĐT" && !h._tam && h.ma_ns === m);
        const daHD = new Set(co.map(h => h.ma_doi_tac));
        const lien = co.map(h => ({ma_hd: h.ma_hd, doi_tac: h.doi_tac, so_hd: h.so_hd, cam_ket: h.gia_tri, ac: h.thuc_hien}))
          .concat((dvTheoMa[m] || []).filter(d => d.ma && !daHD.has(d.ma)).map(d => ({ma_hd: "", doi_tac: d.ten || d.ma, so_hd: "đơn vị dự kiến — chưa có HĐ", cam_ket: 0, ac: 0})));
        return {ma_ns: m, ten: tx(x.ten), nhom: tx(x.nhom), ns_r00: so(x.r00), dieu_chinh: so(x.dc), ns: so(x.ns), cam_ket: so(x.ck), thuc_hien: so(x.th), pct: soN(x.pct),
          cach: "NS", con_lai: so(x.etc), eac: so(x.eac), ns_tru_eac: so(x.chenh), ns_qt: null, canh_bao: tx(x.cb), ghi: tx(x.ghi), hop_dong: lien};
      });
    const T = ns.reduce((a, x) => a + x.ns, 0), A = cvr["3"].gia_tri;
    const tong_lai_lo = {"TỔNG DỰ ÁN": {dt_pb: A, ns: T, ln_kh: A - T, eac: cvr["10"].gia_tri, ln_dk: cvr["11"].gia_tri}};
    // Lãi lỗ theo hạng mục (A. BCTC bảng phân bổ, dòng 110–119)
    const goi = [];
    let rHM = 0; for (let r = rLN; r <= rLN + 200; r++) if (tx(v(AB, "C" + r)) === "Mã HM") { rHM = r; break }
    for (let r = rHM + 1; rHM && r <= rHM + 60; r++) {
      const t = tx(v(AB, "D" + r)); if (!t || /^T[ỔO]NG/i.test(t)) { if (goi.length) break; continue }
      goi.push({"Mã gói": "HM " + tx(v(AB, "C" + r)), "Tên gói thầu": t, "Doanh thu phân bổ": soN(v(AB, "E" + r)), "EAC": soN(v(AB, "J" + r)),
        "LN dự kiến": soN(v(AB, "K" + r)), "% LN dự kiến": soN(v(AB, "L" + r)), "LN dự kiến − kế hoạch": null});
    }
    // Kiểm tra · dòng tiền
    const kiem = bang(KT, 6, {so: "A", ten: "B", trai: "C", phai: "D", lech: "E", kl: "F", nguon: "G"}, "ten")
      .map(x => ({so: x.so, ten: tx(x.ten), trai: soN(x.trai), phai: soN(x.phai), lech: soN(x.lech), ket_luan: tx(x.kl).replace(/^CÓ RỦI RO/, "CÓ RỦI RO"), nguon: tx(x.nguon)}));
    const dong_tien = bang(DT, 6, {ma: "A", thang: "B", thu: "C", chi: "D", rong: "E", lk: "F", ghi: "G"}, "thang")
      .map(x => ({thang: tx(x.thang), thu: so(x.thu), chi: so(x.chi), rong: so(x.rong), lk: so(x.lk), ghi: tx(x.ghi)}));
    // Đối tác tổng hợp
    const dsHD = Object.values(hd);
    const doi_tac = ds_dt.filter(d => d.loai !== "NB").map(d => {
      const hs = dsHD.filter(h => h.ma_doi_tac === d.ma);
      return {ma: d.ma, ten: d.ten, loai: d.loai, loai_ten: LOAI[d.loai] || d.loai, so_hd: hs.filter(h => !h._tam).length, gia_tri: hs.reduce((a, h) => a + h.gia_tri, 0),
        thuc_hien: hs.reduce((a, h) => a + h.thuc_hien, 0), tt_lk: hs.reduce((a, h) => a + h.tt_lk, 0), giu_lai: hs.reduce((a, h) => a + h.giu_lai, 0),
        ho_so_thieu: hs.filter(h => h.ho_so_thieu).length, ma_hd: hs.map(h => h.ma_hd)};
    });
    const t = new Date(mod);
    return {du_an, cvr, kiem, r0_ghi: {}, ns, goi, tong_lai_lo, hop_dong: dsHD, bill: ds_bill, doi_tac, dong_tien, workdone_canh_bao: [],
      cap_nhat: t.toLocaleDateString("vi-VN") + " " + t.toLocaleTimeString("vi-VN", {hour: "2-digit", minute: "2-digit"}), _nguon: "excel", _file: ten_file, _da: "excel"};
  }

  // ── nối vào cụm báo cáo: taiDL / chan / nhóm B.5 ──
  NHOM["B.5"] = "Chi phí gián tiếp Công ty";
  const taiDL_engine = taiDL, chan_engine = chan;
  const fCur = () => X.ds.find(f => f.key === X.cur);
  taiDL = async function (force) {                                   // eslint-disable-line no-global-assign
    const k = $("#da").value;
    if (k && k.startsWith("xl:")) {
      if (X.cur !== k) { X.cur = k; nhoChon(k); await batDau() }
      else if (force) await kiem(true);
      const f = fCur();
      if (f && f.dl) { DL = f.dl; return DL }
      throw new Error(f && f.loi ? f.loi : "Chưa đọc được file — bấm “↻ Mở lại file” ở góc dưới menu trái để cho phép trình duyệt đọc file.");
    }
    if (X.cur) { X.cur = null; clearInterval(X.timer); X.timer = null; veUI() }
    try { return await taiDL_engine(force) }
    catch (e) { throw new Error("Chưa có nguồn số liệu. Bấm “＋ Thêm file BCTC Excel” ở góc dưới menu trái — hoặc chạy engine trên máy (" + e.message + ").") }
  };
  chan = function (d) {                                              // eslint-disable-line no-global-assign
    if (!d || d._nguon !== "excel") return chan_engine(d);
    return `<p class="note src">Nguồn: file Excel trên máy anh <b>${esc(d._file)}</b> (sheet BC_TongQuan_In · R_NS · HD_DoiTac · TT_CDT · DongTien · Kiem_Tra · Data-Thanh toán — nhận cả tên có tiền tố như "B3.")
      · cut-off ${dd(d.du_an.moc)} · file lưu lúc ${esc(d.cap_nhat)}. Trang chỉ đọc, không gửi file lên mạng — sửa số trong Excel rồi Lưu, trang tự cập nhật.
      Nhãn R1/R2/R5/R7/90_Check trên trang tương ứng: BC_TongQuan_In / R_NS / DongTien / B1. BCTC (phân bổ hạng mục) / Kiem_Tra.</p>`;
  };

  // ── danh sách DỰ ÁN: dự án engine + dự án file Excel ──
  let obs = null;
  function veDuAn() {
    const sel = $("#da"); if (!sel) return; if (obs) obs.disconnect();
    const giu = (() => { try { return localStorage.getItem("da_chon") } catch { return null } })() || sel.value;
    sel.querySelectorAll('[data-xl]').forEach(o => o.remove());
    if (X.ds.length) {
      const g = document.createElement("optgroup"); g.label = "📄 File Excel trên máy"; g.dataset.xl = "1";
      X.ds.forEach(f => { const o = document.createElement("option"); o.value = f.key; o.textContent = f.ten_da || f.ten; g.appendChild(o) });
      sel.appendChild(g);
    }
    if (!sel.options.length) {                                      // chưa có dự án nào ⇒ nhắc cách thêm
      const o = document.createElement("option"); o.value = ""; o.disabled = true; o.selected = true; o.dataset.xl = "1";
      o.textContent = "— Chưa có dự án: bấm ＋ Thêm file BCTC Excel (góc dưới menu trái) —"; sel.appendChild(o);
    }
    if (giu && [...sel.options].some(o => o.value === giu)) sel.value = giu;
    if (obs) obs.observe(sel, {childList: true});                    // tự sửa danh sách ⇒ không tự kích lại chính mình
  }
  function nhoChon(k) { try { localStorage.setItem("da_chon", k) } catch {} }
  document.addEventListener("change", e => { if (e.target && e.target.id === "da") nhoChon(e.target.value) }, true);
  obs = new MutationObserver(() => veDuAn()); obs.observe($("#da"), {childList: true});   // engine nạp lại danh sách ⇒ gắn lại nhóm File Excel

  // ── đọc file, theo dõi thay đổi (chỉ file đang chọn) ──
  const tabDangMo = () => { const b = document.querySelector("nav button.on"); return b && b.dataset.t };
  function veLai() {
    const t = tabDangMo(); veUI(); veDuAn();
    if (t && TAB_DAU_RA[t] && ($("#da").value || "").startsWith("xl:"))
      TAB_DAU_RA[t]().catch(e => $("#t-" + t).innerHTML = `<div class="card"><div class="empty">${esc(e.message)}</div></div>`);
  }
  async function docFile(f, file) {
    try { await canXLSX(); const buf = await file.arrayBuffer(); if (!f.handle) { f.buf = buf; f.mod0 = file.lastModified }   // điện thoại: giữ bản sao trong trình duyệt
      f.dl = dung(XLSX.read(buf, {type: "array"}), file.name, file.lastModified); f.loi = null; f.ten_da = f.dl.du_an.ten || f.ten_da }
    catch (e) { f.dl = null; f.loi = e.message || String(e) }
    f.mod = file.lastModified; luuDS();
    if (f.key === X.cur) { DL = f.dl; veLai() } else veDuAn();
  }
  async function kiem(ep) {
    const f = fCur(); if (!f || !f.handle) return;
    try { const file = await f.handle.getFile(); if (ep || file.lastModified !== f.mod) await docFile(f, file) }
    catch (e) { if (e.name === "NotAllowedError" || e.name === "SecurityError") { f.loi = null; f.can_quyen = true; veUI() } }   // khác: Excel đang ghi — thử lại sau
  }
  async function batDau() {
    clearInterval(X.timer); X.timer = null; const f = fCur(); if (!f) return;
    if (!f.handle) { if (f.buf && !f.dl) await docFile(f, new File([f.buf], f.ten, {lastModified: f.mod0 || 0})); veUI(); return }
    let q = "prompt"; try { q = await f.handle.queryPermission({mode: "read"}) } catch {}
    if (q !== "granted") { try { q = await f.handle.requestPermission({mode: "read"}) } catch {} }
    if (q !== "granted") { f.can_quyen = true; veUI(); return }
    f.can_quyen = false; f.mod = 0; X.timer = setInterval(kiem, CHU_KY); await kiem(true); veUI();
  }
  function them(handle, file) {
    const ten = handle ? handle.name : file.name;
    let f = X.ds.find(x => x.ten === ten);                                  // cùng tên file ⇒ thay file cũ (vd đổi bản)
    if (!f) { f = {key: "xl:" + Date.now().toString(36), ten, ten_da: ten.replace(/\.xlsx?m?$/i, "")}; X.ds.push(f) }
    f.handle = handle || null; f.dl = null; f.loi = null; X.cur = f.key; nhoChon(f.key); veDuAn(); $("#da").value = f.key;
    return f;
  }
  async function chon() {
    if (!coFSA) { $("#xl-inp").click(); return }
    try {
      const [h] = await window.showOpenFilePicker({types: [{description: "Excel", accept: {"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx", ".xlsm"]}}]});
      them(h); luuDS(); await batDau(); veLai();
    } catch (e) { if (e.name !== "AbortError") alert(e.message) }
  }
  function bo() {
    const f = fCur(); if (!f || !confirm(`Bỏ "${f.ten_da || f.ten}" khỏi danh sách dự án? (file trên máy không bị xoá)`)) return;
    clearInterval(X.timer); X.timer = null; X.ds = X.ds.filter(x => x !== f); X.cur = null; DL = null; luuDS(); veDuAn();
    const sel = $("#da"); if (sel.options.length) { sel.value = sel.options[0].value; sel.dispatchEvent(new Event("change")) } else veLai();
  }
  function veUI() {
    const el = $("#xl-src"); if (!el) return; const f = fCur();
    const st = !f ? `<i class="dot"></i>${X.ds.length} file Excel` : f.dl ? `<i class="dot on"></i>${f.handle ? "đọc file Excel" + (X.timer ? " · tự cập nhật" : "") : "bản lưu trong máy · muốn cập nhật thì thêm lại file"}`
      : f.loi ? `<i class="dot"></i>file lỗi` : `<i class="dot"></i>cần cấp quyền đọc file`;
    el.innerHTML = `<span class="pill">${st}</span>${f ? `<div class="xl-ten" title="${esc(f.ten)}">${esc(f.ten)}</div>` : ""}
      <div class="xl-nut">${f && (f.can_quyen || !X.timer) && f.handle ? `<button data-x="quyen">↻ Mở lại file</button>` : ""}<button data-x="chon">＋ Thêm file BCTC Excel</button>${f ? `<button data-x="bo" title="Bỏ dự án này khỏi danh sách">✕</button>` : ""}</div>
      ${f && f.loi ? `<div class="xl-loi">${esc(f.loi)}</div>` : ""}<input type="file" id="xl-inp" accept=".xlsx,.xlsm" hidden>`;
    el.querySelector('[data-x="chon"]').onclick = chon;
    const b = el.querySelector('[data-x="bo"]'); if (b) b.onclick = bo;
    const q = el.querySelector('[data-x="quyen"]'); if (q) q.onclick = async () => { await batDau(); veLai() };
    $("#xl-inp").onchange = e => { const file = e.target.files[0]; if (!file) return; const f = them(null, file); clearInterval(X.timer); X.timer = null; docFile(f, file) };
  }
  const css = document.createElement("style");
  css.textContent = `#xl-src{width:100%;display:flex;flex-direction:column;gap:6px;padding-bottom:10px;margin-bottom:4px;border-bottom:1px solid rgba(255,255,255,.14)}
    #xl-src .dot.on{background:#34d399}#xl-src .xl-ten{font-size:10.5px;opacity:.8;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    #xl-src .xl-nut{display:flex;gap:5px;flex-wrap:wrap}#xl-src button{font:inherit;font-size:11.5px;font-weight:600;color:#fff;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.32);border-radius:7px;padding:6px 9px;cursor:pointer}
    #xl-src button[data-x="chon"]{flex:1}#xl-src button:hover{background:rgba(255,255,255,.26)}#xl-src .xl-loi{font-size:10.5px;background:rgba(0,0,0,.25);border-radius:6px;padding:6px 8px;line-height:1.4}`;
  document.head.appendChild(css);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) kiem() });
  window.addEventListener("focus", () => kiem());
  (async () => {                                                     // mở trang: nạp lại danh sách file, mở sẵn tab Tổng quan
    X.ds = ((await layDS()) || []).map(x => ({...x, dl: null, loi: null, mod: 0}));
    if (coFSA) {
      if (!X.ds.length) { const h = await layCu(); if (h) { X.ds = [{key: "xl:" + Date.now().toString(36), handle: h, ten: h.name, ten_da: h.name.replace(/\.xlsx?m?$/i, "")}]; luuDS() } }
    }
    veDuAn(); veUI();
    const b = document.querySelector('nav button[data-t="bc"]'); if (b) b.click();
  })();
})();
