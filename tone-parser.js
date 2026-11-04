/* อ่านไฟล์ตารางสอน T_ONE (.XLS แบบเก่าที่ส่งออกจากโปรแกรมจัดตารางสอน)
 * 1 แถว = ครู 1 คน, คอลัมน์ a101..a510 = วันจันทร์–ศุกร์ คาบ 1–10
 * ใช้คู่กับ SheetJS: rows = XLSX.utils.sheet_to_json(sheet, {header:1, defval:''})
 * คืนค่า {meta:{school,term,year}, teachers:[{id,n,g,t,x:[{d,p,s,c,r}|{d,p,a}]}], warnings:[]}
 */
(function (root) {
  const DAYCOL = [4, 15, 26, 37, 48]; // คอลัมน์คาบ 1 ของแต่ละวัน (ตามหัวคอลัมน์ a101, a201, ...)

  function parseCell(v, d, p) {
    const parts = v.split(/\s{2,}/);
    const e = { d, p };
    const flat = v.replace(/\s+/g, ' ');
    const m1 = /^(เสริม\S+?|CEFR)\s*(\d\/\d+)\s+(\S+)$/.exec(flat);
    if (/^[ก-ฮA-Za-z]\d{5}/.test(parts[0])) {
      e.s = parts[0];
      if (parts.length > 1) e.c = parts[1];
      if (parts.length > 2) e.r = parts[2];
    } else if (m1) {
      e.s = m1[1]; e.c = m1[2]; e.r = m1[3];
    } else if (/^[ก-ฮ]\s+เสรี/.test(v)) {
      e.s = parts[0] + ' (เสรี)'; e.c = 'เสรี';
      if (parts.length > 2) e.r = parts[2];
    } else {
      e.a = flat.replace('การ เงิน', 'การเงิน');
    }
    return e;
  }

  function parseTOne(rows) {
    const warnings = [];
    let meta = null;
    const teachers = [];
    const header = (rows[0] || []).map(String);
    if (header[4] && header[4] !== 'a101') warnings.push('หัวคอลัมน์ไม่ตรงรูปแบบ T_ONE (คาดว่าคอลัมน์ E คือ a101) ผลลัพธ์อาจคลาดเคลื่อน');
    for (let r = 1; r < rows.length; r++) {
      const row = rows[r].map(x => String(x == null ? '' : x));
      const nm = /ชื่อ-สกุล\s+(\S+)\s+(.+?)\s+จำนวนคาบ\s*(\d+)/.exec(row[2] || '');
      if (!nm) { if (row.join('').trim()) warnings.push(`แถว ${r + 1}: อ่านชื่อครูไม่ได้ ข้ามแถวนี้`); continue; }
      const hdr = row[1] || '';
      const m = /ภาคเรียนที่\s*(\d)\s+ปีการศึกษา\s*(\d{4})/.exec(hdr);
      if (m && !meta) meta = { term: m[1], year: m[2], school: (row[0] || '').trim() };
      const dept = hdr.split('งาน').pop().trim();
      const slots = [];
      DAYCOL.forEach((c0, d) => {
        for (let p = 0; p < 10; p++) {
          const v = (row[c0 + p] || '').trim();
          if (v) slots.push(parseCell(v, d, p));
        }
      });
      teachers.push({ id: nm[1], n: nm[2].trim(), g: dept, t: +nm[3], x: slots });
    }
    if (!meta) warnings.push('ไม่พบข้อความ "ภาคเรียนที่ … ปีการศึกษา …" ในไฟล์');
    if (!teachers.length) warnings.push('ไม่พบข้อมูลครูในไฟล์ ตรวจสอบว่าเป็นไฟล์ T_ONE');
    return { meta: meta || { term: '', year: '', school: '' }, teachers, warnings };
  }

  /* ---------- S_ONE: ตารางเรียนรายห้อง (1 แถว = 1 ห้อง) ----------
   * คอลัมน์ A = "ตารางเรียน ชั้น ม. 1/1 ห้องเรียนประจำ 532 ภาคเรียนที่ 2/2569 ...", B = วันจันทร์, C..L = คาบ 1–10 ...
   * ช่องวิชา = "รหัส  ครู(ชื่อเล่น)  ห้อง", ช่องอื่น = ป้ายกิจกรรม/วิชาเลือก (ช่องพักกลางวันเป็นตัวอักษรแนวตั้ง ข้ามไป)
   * คืนค่า {meta:{term,year}, classes:{'1/1':{'d-p':{s,tn,r}|{a}}}, warnings} */
  const SDAYCOL = [2, 13, 24, 35, 46];
  const LUNCH_BITS = new Set(['พั', 'ก', 'กลาง', 'วั', 'น', 'พัก', 'กลางวัน']);
  function parseSOne(rows) {
    const warnings = [], classes = {};
    let meta = null;
    const header = (rows[0] || []).map(String);
    if (header[2] && header[2] !== 'a101') warnings.push('หัวคอลัมน์ไม่ตรงรูปแบบ S_ONE (คาดว่าคอลัมน์ C คือ a101)');
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const hdr = String(row[0] || '');
      const cm = /ชั้น\s*ม\.?\s*(\d\/\d+)/.exec(hdr);
      if (!cm) continue;
      const m = /ภาคเรียนที่\s*(\d)\s*\/\s*(\d{4})/.exec(hdr);
      if (m && !meta) meta = { term: m[1], year: m[2] };
      const g = {};
      SDAYCOL.forEach((c0, d) => {
        for (let p = 0; p < 10; p++) {
          const v = String(row[c0 + p] || '').trim();
          if (!v || LUNCH_BITS.has(v)) continue;
          const parts = v.split(/\s{2,}/);
          const flat = v.replace(/\s+/g, ' ');
          let e;
          if (/^[ก-ฮA-Za-z]\d{5}/.test(parts[0])) {
            // บางช่องชื่อครูยาวจนติดเลขห้อง เช่น "ครูเสาวลักษณ์(ส)255", "T.Christan Andre422"
            let tn = (parts[1] || '').trim(), r = (parts[2] || '').trim();
            if (!r) { const mm = /^(.*?)([A-Za-z]{0,4}\d{2,4})$/.exec(tn); if (mm) { tn = mm[1].trim(); r = mm[2]; } }
            e = { s: parts[0].trim(), tn, r };
          } else {
            const mx = /^(CEFR|เสริม[ก-๙]*?)\s*(ครู\S+|T\.\D+?)\s*([A-Za-z]{0,4}\d{2,4})$/.exec(flat);
            e = mx ? { s: mx[1], tn: mx[2], r: mx[3] } : { a: flat };
          }
          g[d + '-' + p] = e;
        }
      });
      classes[cm[1]] = g;
    }
    if (!meta) warnings.push('ไม่พบข้อความ "ภาคเรียนที่ …/…" ในไฟล์ S_ONE');
    if (!Object.keys(classes).length) warnings.push('ไม่พบตารางรายห้องในไฟล์ ตรวจสอบว่าเป็นไฟล์ S_ONE');
    return { meta: meta || { term: '', year: '' }, classes, warnings };
  }

  /* เทียบ S_ONE กับ T_ONE: เก็บเฉพาะช่องที่ T_ONE ไม่มีข้อมูลของห้องนั้น (T_ONE เป็นหลัก)
   * คืนค่ารูปแบบเดียวกับ pdf-fill.json: {source,term,year,classes:{c:{'d-p':{a}|{s,t,r}}},teachers:{id:{'d-p':{s,c,r}}},subjects:{}}
   * พร้อมรายงาน diff: ช่องที่รหัสวิชาไม่ตรงกัน */
  function buildSOneFill(sone, teachers, expandClass) {
    expandClass = expandClass || (c => { const m = /^(\d)\/(\d+)-(\d+)$/.exec(c); if (!m) return [c]; const o = []; for (let i = +m[2]; i <= +m[3]; i++) o.push(m[1] + '/' + i); return o; });
    const has = new Map(), tBusy = new Set();
    for (const t of teachers) for (const e of t.x) {
      tBusy.add(t.id + '|' + e.d + '-' + e.p);
      if (e.c) for (const c of expandClass(e.c)) {
        const k = c + '|' + e.d + '-' + e.p;
        if (!has.has(k)) has.set(k, []);
        has.get(k).push({ s: e.s, t: t.id });
      }
    }
    // จับคู่ชื่อครูใน S_ONE (ครูจริยา / T.Mishael / ครูเสาวลักษณ์(ส)) กับรหัสครูใน T_ONE
    const first = n => n.replace(/^(นางสาว|นาง|นาย|ว่าที่\s*ร\.?ต\.?\s*(หญิง)?|ว่าที่ร้อยตรี(หญิง)?|ดร\.|Mr\.|Ms\.|Mrs\.|Miss)\s*/i, '').trim().split(/\s+/)[0] || '';
    const teachesCode = new Map();
    for (const t of teachers) for (const e of t.x) if (e.s) { if (!teachesCode.has(e.s)) teachesCode.set(e.s, new Set()); teachesCode.get(e.s).add(t.id); }
    const cache = new Map();
    function findT(tn, s) {
      const key = tn + '|' + s; if (cache.has(key)) return cache.get(key);
      const mm = /^(?:ครู|T\.)\s*(.+?)(?:\((.)\))?$/.exec(tn.trim());
      let id = '';
      if (mm) {
        const nm = mm[1].trim(), tag = mm[2], word = nm.split(/\s+/)[0].toLowerCase();
        let cand = teachers.filter(t => first(t.n).toLowerCase() === word || first(t.n).toLowerCase().startsWith(word) && word.length >= 4);
        if (cand.length > 1 && tag) cand = cand.filter(t => t.x.some(e => e.s && e.s[0] === tag)) .length ? cand.filter(t => t.x.some(e => e.s && e.s[0] === tag)) : cand;
        if (cand.length > 1 && s && teachesCode.has(s)) { const c2 = cand.filter(t => teachesCode.get(s).has(t.id)); if (c2.length) cand = c2; }
        if (cand.length > 1 && s) { const c3 = cand.filter(t => t.x.some(e => e.s && e.s[0] === s[0])); if (c3.length) cand = c3; }
        if (cand.length === 1) id = cand[0].id;
      }
      cache.set(key, id); return id;
    }
    const out = { source: 'S_ONE', term: sone.meta.term, year: sone.meta.year, classes: {}, teachers: {}, subjects: {} };
    const diff = [], unmatched = new Set();
    for (const [c, g] of Object.entries(sone.classes)) for (const [k, e] of Object.entries(g)) {
      const tl = has.get(c + '|' + k);
      if (tl && tl.length) {
        if (e.s && !tl.some(x => x.s === e.s)) diff.push({ c, k, sone: e.s + ' ' + e.tn, tone: tl.map(x => x.s + ' ' + x.t).join(', ') });
        continue;
      }
      if (e.a) { if (!/ชุมนุม|ลูกเสือ/.test(e.a)) (out.classes[c] = out.classes[c] || {})[k] = { a: e.a }; continue; }   // ชุมนุม/ลูกเสือ หน้าเว็บเติมให้เองอยู่แล้ว
      const t = findT(e.tn, e.s);
      if (!t) unmatched.add(e.tn);
      (out.classes[c] = out.classes[c] || {})[k] = { s: e.s, t: t || '', tn: e.tn, r: e.r };
      if (t && !tBusy.has(t + '|' + k)) (out.teachers[t] = out.teachers[t] || {})[k] = { s: e.s, c, r: e.r };
    }
    return { fill: out, diff, unmatched: [...unmatched] };
  }

  root.parseTOne = parseTOne;
  root.parseSOne = parseSOne;
  root.buildSOneFill = buildSOneFill;
  if (typeof module !== 'undefined') module.exports = { parseTOne, parseSOne, buildSOneFill };
})(typeof window !== 'undefined' ? window : globalThis);
