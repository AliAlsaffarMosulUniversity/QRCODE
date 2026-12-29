/* Admin panel for دليل المكتبة الرقمية — loaded only when the admin clicks "دخول الإدارة".
   Uses Firebase Auth (Google sign-in) + Firestore. Security is enforced by firestore.rules, not by this file. */
(function () {
  "use strict";
  if (window.__ADM_OPEN) return;

  const FBV = "10.12.2", FBB = "https://www.gstatic.com/firebasejs/" + FBV + "/";
  const XLSX_URL = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
  const $a = (s, r) => (r || document).querySelector(s);
  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  let sdk = null, authBound = false, user = null, root = null, tab = "add", editId = null, imp = null;

  /* ---------- styles ---------- */
  const css = document.createElement("style");
  css.textContent = `
#adm{position:fixed;inset:0;z-index:9999;background:rgba(10,24,52,.55);backdrop-filter:blur(6px);display:flex;align-items:flex-start;justify-content:center;overflow:auto;padding:18px 12px;direction:rtl;font-family:inherit}
#adm .box{width:min(860px,100%);background:var(--card,#fff);color:var(--ink,#17325a);border:2px solid #38a8f0;border-radius:22px;box-shadow:0 24px 60px rgba(0,0,0,.35);padding:18px 18px 22px;position:relative}
#adm h2{margin:0 0 4px;font-size:21px}
#adm .sub{color:var(--mut,#6b7f9c);font-size:13px;margin-bottom:14px}
#adm .x{position:absolute;top:12px;left:12px;width:36px;height:36px;border-radius:50%;border:2px solid #7dc3f5;background:transparent;color:inherit;font-size:18px;cursor:pointer}
#adm .tabs{display:flex;gap:8px;flex-wrap:wrap;margin:10px 0 16px}
#adm .tabs button{flex:1;min-width:110px;padding:10px 12px;border-radius:14px;border:2px solid #7dc3f5;background:transparent;color:inherit;font:inherit;font-weight:700;cursor:pointer}
#adm .tabs button.on{background:linear-gradient(135deg,#38a8f0,#2a7dd6);color:#fff;border-color:#2a7dd6}
#adm .grid{display:grid;grid-template-columns:1fr 1fr;gap:12px}
#adm .grid .full{grid-column:1/-1}
@media(max-width:600px){#adm .grid{grid-template-columns:1fr}}
#adm label{display:block;font-size:13px;font-weight:700;margin-bottom:4px}
#adm label i{color:#e04b4b;font-style:normal}
#adm input[type=text],#adm input[type=number],#adm textarea,#adm select,#adm input[list]{width:100%;box-sizing:border-box;padding:10px 12px;border-radius:12px;border:2px solid #9bd0f7;background:transparent;color:inherit;font:inherit}
#adm textarea{min-height:70px;resize:vertical}
#adm input:focus,#adm textarea:focus,#adm select:focus{outline:none;border-color:#2a7dd6;box-shadow:0 0 0 3px rgba(56,168,240,.25)}
#adm .chk{display:flex;gap:14px;flex-wrap:wrap}
#adm .chk label{display:flex;align-items:center;gap:6px;font-weight:600;margin:0}
#adm .btn{padding:11px 20px;border-radius:14px;border:2px solid #2a7dd6;background:linear-gradient(135deg,#38a8f0,#2a7dd6);color:#fff;font:inherit;font-weight:800;cursor:pointer}
#adm .btn.sec{background:transparent;color:inherit;border-color:#7dc3f5}
#adm .btn[disabled]{opacity:.5;cursor:default}
#adm .row{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-top:14px}
#adm .msg{margin-top:12px;padding:10px 14px;border-radius:12px;font-size:14px;border:2px solid}
#adm .msg.ok{border-color:#37b26c;background:rgba(55,178,108,.12)}
#adm .msg.er{border-color:#e04b4b;background:rgba(224,75,75,.12)}
#adm .msg.wr{border-color:#e0a13a;background:rgba(224,161,58,.14)}
#adm .rec{border:2px solid #cfe6fb;border-radius:14px;padding:10px 12px;margin-top:10px;display:flex;gap:10px;align-items:center;justify-content:space-between}
#adm .rec b{display:block;font-size:14.5px}
#adm .rec small{color:var(--mut,#6b7f9c)}
#adm table{width:100%;border-collapse:collapse;font-size:13px;margin-top:10px}
#adm th,#adm td{border-bottom:1px solid #cfe6fb;padding:6px 8px;text-align:right;vertical-align:top}
#adm .tw{max-height:320px;overflow:auto;border:2px solid #cfe6fb;border-radius:12px}
#adm .st-ok{color:#1f9d55;font-weight:700}#adm .st-dup{color:#c98a12;font-weight:700}#adm .st-er{color:#d33;font-weight:700}
#adm .who{font-size:12.5px;color:var(--mut,#6b7f9c);margin-bottom:6px}
html[data-theme=dark] #adm .box{background:#0f2147;color:#eaf3ff}
html[data-theme=dark] #adm input,html[data-theme=dark] #adm textarea,html[data-theme=dark] #adm select{color:#eaf3ff;border-color:#3b82c4;background:#12254a}
html[data-theme=dark] #adm .rec,html[data-theme=dark] #adm .tw{border-color:#2f6fb5}
html[data-theme=dark] #adm th,html[data-theme=dark] #adm td{border-color:#2f6fb5}
`;
  document.head.appendChild(css);

  /* ---------- Firebase ---------- */
  async function loadSdk() {
    if (sdk) return sdk;
    const [A, Au, F] = await Promise.all([import(FBB + "firebase-app.js"), import(FBB + "firebase-auth.js"), import(FBB + "firebase-firestore.js")]);
    const app = A.initializeApp({ apiKey: FB.apiKey, authDomain: FB.authDomain, projectId: FB.projectId, appId: FB.appId });
    sdk = { Au, F, auth: Au.getAuth(app), db: F.getFirestore(app) };
    return sdk;
  }
  const isAdmin = u => !!u && !!u.email && (FB.admins || []).map(s => s.toLowerCase()).includes(u.email.toLowerCase());

  /* ---------- helpers ---------- */
  function msg(kind, html) { const m = $a("#admMsg"); if (m) m.innerHTML = html ? `<div class="msg ${kind}">${html}</div>` : ""; }
  function opts(arr, sel) { return `<option value="">—</option>` + arr.map((t, i) => `<option value="${i}"${sel === i ? " selected" : ""}>${esc(t)}</option>`).join(""); }
  const uniq = k => [...new Set(ROWS.map(r => r[k]).filter(Boolean))].sort((a, b) => a.localeCompare(b, "ar"));
  const fmtDate = ms => ms ? new Date(ms).toLocaleDateString("ar-IQ") : "";
  const truthy = v => /^(1|نعم|yes|y|true|x|✓|✔)$/i.test(String(v).trim());
  const findIdx = (v, arr) => { const n = norm(v); if (!n) return -1; let k = arr.findIndex(t => norm(t) === n); if (k < 0) k = arr.findIndex(t => norm(t).includes(n) || n.includes(norm(t))); return k < 0 ? -2 : k };

  /* ---------- shell ---------- */
  function shell(inner) {
    root.innerHTML = `<div class="box"><button class="x" type="button" id="admX" aria-label="إغلاق">✕</button>${inner}<div id="admMsg"></div></div>`;
    $a("#admX").onclick = close;
  }
  function close() { if (root) { root.remove(); root = null; } if (location.hash === "#admin") history.replaceState(null, "", location.pathname + location.search); }

  function viewLogin(err) {
    shell(`<h2>🔒 دخول الإدارة</h2><div class="sub">لإضافة الرسائل والأطاريح وتعديلها. الدخول بحساب جوجل المخوَّل فقط.</div>
      <div class="row"><button class="btn" id="admGo" type="button">الدخول بحساب Google</button></div>`);
    if (err) msg("er", err);
    $a("#admGo").onclick = async () => {
      try {
        const { Au, auth } = await loadSdk();
        const p = new Au.GoogleAuthProvider(); p.setCustomParameters({ prompt: "select_account" });
        await Au.signInWithPopup(auth, p);
      } catch (e) { msg("er", "تعذّر تسجيل الدخول: " + esc(e && e.code || e)); }
    };
  }

  function viewDenied() {
    shell(`<h2>غير مخوَّل</h2><div class="sub">الحساب <b dir="ltr">${esc(user.email)}</b> ليس ضمن حسابات الإدارة.</div>
      <div class="row"><button class="btn sec" id="admOut" type="button">تسجيل الخروج</button></div>`);
    $a("#admOut").onclick = () => sdk.Au.signOut(sdk.auth);
  }

  function viewMain() {
    shell(`<h2>لوحة الإدارة</h2>
      <div class="who">الحساب: <b dir="ltr">${esc(user.email)}</b> · <a href="#" id="admOut">تسجيل الخروج</a></div>
      <div class="tabs">
        <button type="button" data-t="add" class="${tab === "add" ? "on" : ""}">${editId ? "✏️ تعديل سجل" : "➕ إضافة سجل"}</button>
        <button type="button" data-t="list" class="${tab === "list" ? "on" : ""}">📚 المضاف (${CLOUD.rows.length})</button>
        <button type="button" data-t="xls" class="${tab === "xls" ? "on" : ""}">📊 Excel</button>
      </div><div id="admBody"></div>`);
    $a("#admOut").onclick = e => { e.preventDefault(); sdk.Au.signOut(sdk.auth); };
    root.querySelectorAll(".tabs button").forEach(b => b.onclick = () => { tab = b.dataset.t; if (tab !== "add") editId = null; viewMain(); });
    (tab === "add" ? bodyForm : tab === "list" ? bodyList : bodyXls)();
  }

  /* ---------- add / edit form ---------- */
  async function bodyForm(prefill) {
    const r = prefill || (editId ? CLOUD.rows.find(x => x.id === editId) : null) || {};
    const f = r.fl || 0;
    $a("#admBody").innerHTML = `
    <form id="admF" autocomplete="off"><div class="grid">
      <div class="full"><label>عنوان الرسالة أو الأطروحة <i>*</i></label><textarea id="f_t" required>${esc(r.t)}</textarea></div>
      <div><label>اسم الباحث</label><input type="text" id="f_nm" value="${esc(r.nm || (r.id ? r.a : ""))}"></div>
      <div><label>لقب الباحث</label><input type="text" id="f_ln" value="${esc(r.ln)}"></div>
      <div><label>السنة</label><input type="number" id="f_y" min="1900" max="2100" value="${r.y || ""}"></div>
      <div><label>طبيعة الدراسة</label><select id="f_ty">${opts(TYPES, r.ty >= 0 ? r.ty : null)}</select></div>
      <div><label>القسم</label><select id="f_d">${opts(DEPTS, r.d >= 0 ? r.d : null)}</select></div>
      <div><label>الجامعة</label><input type="text" id="f_u" list="dl_u" value="${esc(r.u)}"><datalist id="dl_u">${uniq("u").slice(0, 60).map(x => `<option value="${esc(x)}">`).join("")}</datalist></div>
      <div class="full"><label>المشرف</label><input type="text" id="f_s" list="dl_s" value="${esc(r.s)}"><datalist id="dl_s">${uniq("s").slice(0, 400).map(x => `<option value="${esc(x)}">`).join("")}</datalist></div>
      <div><label>رقم التصنيف</label><input type="text" id="f_c" value="${esc(r.c)}"></div>
      <div><label>التصنيف الكسري</label><input type="text" id="f_f" value="${esc(r.f)}"></div>
      <div><label>رقم القيد</label><input type="text" id="f_q" value="${esc(r.q)}"></div>
      <div><label>النسخة المتوفرة</label><div class="chk">
        <label><input type="checkbox" id="f_el"${f & 4 ? " checked" : ""}> إلكترونية</label>
        <label><input type="checkbox" id="f_pp"${f & 1 ? " checked" : ""}> ورقية فقط</label>
        <label><input type="checkbox" id="f_st"${f & 2 ? " checked" : ""}> في المخزن</label></div></div>
      <div class="full"><label>كلمات مفتاحية <small>(تساعد الطالب في الوصول للسجل، تُفصل بفاصلة)</small></label><input type="text" id="f_kw" value="${esc(r.kw)}"></div>
      <div class="full"><label>ملاحظات <small>(داخلية، لا تظهر للطلبة)</small></label><textarea id="f_nt"></textarea></div>
    </div>
    <div class="row"><button class="btn" type="submit" id="admSave">${editId ? "حفظ التعديل" : "حفظ السجل"}</button>
      ${editId ? `<button class="btn sec" type="button" id="admCancel">إلغاء التعديل</button>` : ""}</div></form>`;
    if (editId) {
      $a("#admCancel").onclick = () => { editId = null; tab = "list"; viewMain(); };
      try { const s = await sdk.F.getDoc(sdk.F.doc(sdk.db, "lib_notes", editId)); if (s.exists()) $a("#f_nt").value = s.data().nt || ""; } catch (e) { }
    }
    let force = false;
    $a("#admF").onsubmit = async ev => {
      ev.preventDefault();
      const v = id => $a("#" + id).value.trim();
      const rec = {
        t: v("f_t"), nm: v("f_nm"), ln: v("f_ln"), y: parseInt(v("f_y"), 10) || 0,
        ty: v("f_ty") === "" ? -1 : +v("f_ty"), d: v("f_d") === "" ? -1 : +v("f_d"),
        u: v("f_u"), s: v("f_s"), c: v("f_c"), f: v("f_f"), q: v("f_q"), kw: v("f_kw"),
        fl: ($a("#f_el").checked ? 4 : 0) | ($a("#f_pp").checked ? 1 : 0) | ($a("#f_st").checked ? 2 : 0)
      };
      rec.a = (rec.nm + " " + rec.ln).trim();
      if (rec.t.length < 3) return msg("er", "اكتب عنوان الرسالة أو الأطروحة.");
      if (rec.y && (rec.y < 1900 || rec.y > 2100)) return msg("er", "السنة غير صحيحة.");
      const dup = ROWS.find(x => x.nt === norm(rec.t) && x.id !== editId);
      if (dup && !force) {
        force = true;
        return msg("wr", `⚠️ يوجد سجل بالعنوان نفسه${dup.a ? " (" + esc(dup.a) + ")" : ""}. اضغط «حفظ» مرة ثانية إن كنت متأكدًا.`);
      }
      const b = $a("#admSave"); b.disabled = true;
      try {
        const { F, db } = sdk, ref = editId ? F.doc(db, "lib_records", editId) : F.doc(F.collection(db, "lib_records"));
        const batch = F.writeBatch(db), now = F.serverTimestamp();
        batch.set(ref, editId ? { ...rec, ut: now } : { ...rec, by: user.email, at: now, ut: now }, { merge: !!editId });
        batch.set(F.doc(db, "lib_notes", ref.id), { nt: v("f_nt"), by: user.email, ut: now }, { merge: true });
        await batch.commit();
        const old = CLOUD.rows.find(x => x.id === ref.id);
        CLOUD.put({ ...rec, id: ref.id, at: old ? old.at : Date.now() }); CLOUD.refresh();
        const wasEdit = !!editId; editId = null; tab = wasEdit ? "list" : "add"; viewMain();
        msg("ok", wasEdit ? "✅ تم حفظ التعديل، وهو ظاهر الآن للطلبة." : "✅ تمت إضافة السجل، وهو ظاهر الآن في البحث.");
      } catch (e) { b.disabled = false; msg("er", "تعذّر الحفظ: " + esc(e && (e.code || e.message) || e)); }
    };
  }

  /* ---------- list of added records ---------- */
  function bodyList() {
    $a("#admBody").innerHTML = `<input type="text" id="admQ" placeholder="ابحث في المضاف بالعنوان أو اسم الباحث…" style="width:100%;box-sizing:border-box;padding:10px 12px;border-radius:12px;border:2px solid #9bd0f7;background:transparent;color:inherit;font:inherit"><div id="admL"></div>`;
    const draw = () => {
      const q = norm($a("#admQ").value);
      const rows = CLOUD.rows.filter(r => !q || r.nt.includes(q) || r.na.includes(q)).sort((a, b) => b.at - a.at).slice(0, 60);
      $a("#admL").innerHTML = rows.length ? rows.map(r => `<div class="rec"><div><b>${esc(r.t)}</b><small>${esc(r.a)}${r.y ? " · " + r.y : ""}${r.at ? " · أُضيف " + fmtDate(r.at) : ""}</small></div><button class="btn sec" type="button" data-id="${esc(r.id)}">تعديل</button></div>`).join("") : `<div class="sub" style="margin-top:14px">لا توجد سجلات مضافة بعد.</div>`;
      $a("#admL").querySelectorAll("button").forEach(b => b.onclick = () => { editId = b.dataset.id; tab = "add"; viewMain(); });
    };
    $a("#admQ").oninput = draw; draw();
  }

  /* ---------- Excel ---------- */
  const COLS = ["عنوان الرسالة أو الأطروحة", "اسم الباحث", "لقب الباحث", "السنة", "طبيعة الدراسة", "القسم", "الجامعة", "المشرف", "رقم التصنيف", "التصنيف الكسري", "رقم القيد", "إلكتروني", "ورقي فقط", "مخزن", "كلمات مفتاحية", "ملاحظات"];
  const ALIAS = { t: ["عنوان الرسالة أو الأطروحة", "عنوان الرسالة او الاطروحة", "العنوان", "عنوان"], nm: ["اسم الباحث", "الباحث"], ln: ["لقب الباحث", "اللقب"], y: ["السنة"], ty: ["طبيعة الدراسة", "نوع الدراسة"], d: ["القسم"], u: ["الجامعة"], s: ["المشرف"], c: ["رقم التصنيف", "التصنيف"], f: ["التصنيف الكسري"], q: ["رقم القيد", "القيد"], el: ["إلكتروني", "الكتروني"], pp: ["ورقي فقط", "ورقي"], st: ["مخزن", "في المخزن"], kw: ["كلمات مفتاحية"], nt: ["ملاحظات"] };

  function loadXlsx() {
    return window.XLSX ? Promise.resolve() : new Promise((ok, no) => { const s = document.createElement("script"); s.src = XLSX_URL; s.onload = ok; s.onerror = () => no(new Error("تعذّر تحميل مكتبة Excel (تحقق من الإنترنت).")); document.head.appendChild(s); });
  }
  function saveBook(rows, name) {
    const ws = XLSX.utils.aoa_to_sheet(rows); ws["!cols"] = COLS.concat(["تاريخ الإضافة", "أضافه"]).map((c, i) => ({ wch: i === 0 ? 48 : 18 }));
    const wb = XLSX.utils.book_new(); wb.Workbook = { Views: [{ RTL: true }] }; XLSX.utils.book_append_sheet(wb, ws, "السجلات"); XLSX.writeFile(wb, name);
  }

  function bodyXls() {
    $a("#admBody").innerHTML = `
      <div class="sub">ملف Excel للإضافات الجديدة فقط. السجلات القديمة (من الملف الأصلي) لا تدخل فيه.</div>
      <div class="row" style="margin-top:0"><button class="btn sec" type="button" id="xT">⬇️ قالب Excel فارغ</button><button class="btn" type="button" id="xE">⬇️ تحميل المضاف (${CLOUD.rows.length})</button></div>
      <hr style="border:0;border-top:2px dashed #9bd0f7;margin:18px 0">
      <label>رفع ملف Excel لإضافة عدة سجلات دفعة واحدة</label>
      <input type="file" id="xF" accept=".xlsx,.xls,.csv" style="margin-top:6px"><div id="xPrev"></div>`;
    $a("#xT").onclick = async () => { try { await loadXlsx(); saveBook([COLS, ["مثال: أثر التسويق الأخضر في سلوك المستهلك", "علي", "الصفار", 2025, "رسالة ماجستير", "التسويق", "الموصل", "اسم المشرف", "658", "8", "3901", "", "", "", "تسويق، سلوك المستهلك", ""]], "قالب-إضافة-السجلات.xlsx"); } catch (e) { msg("er", esc(e.message)); } };
    $a("#xE").onclick = async () => {
      try {
        await loadXlsx(); const { F, db } = sdk, notes = {};
        try { (await F.getDocs(F.collection(db, "lib_notes"))).forEach(d => notes[d.id] = d.data().nt || ""); } catch (e) { }
        const rows = [COLS.concat(["تاريخ الإضافة", "أضافه"])];
        CLOUD.rows.slice().sort((a, b) => a.at - b.at).forEach(r => rows.push([r.t, r.nm || r.a, r.ln, r.y || "", r.ty >= 0 ? TYPES[r.ty] : "", r.d >= 0 ? DEPTS[r.d] : "", r.u, r.s, r.c, r.f, r.q, r.fl & 4 ? "نعم" : "", r.fl & 1 ? "نعم" : "", r.fl & 2 ? "نعم" : "", r.kw, notes[r.id] || "", r.at ? new Date(r.at).toISOString().slice(0, 10) : "", ""]));
        saveBook(rows, "السجلات-المضافة-" + new Date().toISOString().slice(0, 10) + ".xlsx");
        msg("ok", "تم تحميل الملف.");
      } catch (e) { msg("er", esc(e.message || e)); }
    };
    $a("#xF").onchange = async ev => {
      const file = ev.target.files[0]; if (!file) return;
      try { await loadXlsx(); parseFile(await file.arrayBuffer()); } catch (e) { msg("er", "تعذّرت قراءة الملف: " + esc(e.message || e)); }
    };
  }

  function parseFile(buf) {
    const wb = XLSX.read(buf), ws = wb.Sheets[wb.SheetNames[0]], raw = XLSX.utils.sheet_to_json(ws, { defval: "" });
    if (!raw.length) return msg("er", "الملف فارغ.");
    if (raw.length > 2000) return msg("er", "الحد الأقصى 2000 صف في الملف الواحد.");
    const hmap = {}; Object.keys(raw[0]).forEach(h => { const n = norm(h); for (const k in ALIAS) if (ALIAS[k].some(a => norm(a) === n)) hmap[k] = h; });
    if (!hmap.t) return msg("er", "لم أجد عمود «عنوان الرسالة أو الأطروحة». استخدم القالب الجاهز.");
    const seen = new Set(), list = raw.map((r, i) => {
      const g = k => hmap[k] ? String(r[hmap[k]]).trim() : "", errs = [], rec = { t: g("t"), nm: g("nm"), ln: g("ln"), u: g("u"), s: g("s"), c: g("c"), f: g("f"), q: g("q"), kw: g("kw") };
      rec.a = (rec.nm + " " + rec.ln).trim(); rec.nt = g("nt");
      rec.y = parseInt(g("y"), 10) || 0; if (rec.y && (rec.y < 1900 || rec.y > 2100)) errs.push("سنة غير صحيحة");
      rec.ty = findIdx(g("ty"), TYPES); if (rec.ty === -2) { errs.push("طبيعة الدراسة غير معروفة"); rec.ty = -1; }
      rec.d = findIdx(g("d"), DEPTS); if (rec.d === -2) { errs.push("القسم غير معروف"); rec.d = -1; }
      rec.fl = (truthy(g("el")) ? 4 : 0) | (truthy(g("pp")) ? 1 : 0) | (truthy(g("st")) ? 2 : 0);
      if (rec.t.length < 3) errs.push("العنوان ناقص");
      const key = norm(rec.t); let dup = false;
      if (key && (ROWS.some(x => x.nt === key) || seen.has(key))) dup = true; seen.add(key);
      return { n: i + 2, rec, errs, dup };
    });
    imp = list; drawPreview();
  }

  function drawPreview() {
    const ok = imp.filter(x => !x.errs.length && !x.dup).length, dup = imp.filter(x => !x.errs.length && x.dup).length, er = imp.filter(x => x.errs.length).length;
    $a("#xPrev").innerHTML = `<div class="msg ok" style="margin-top:12px">${imp.length} صف: ✅ جاهز ${ok} · ⚠️ مكرر ${dup} · ❌ فيه خطأ ${er}</div>
      <div class="tw"><table><tr><th>صف</th><th>العنوان</th><th>الباحث</th><th>السنة</th><th>الحالة</th></tr>${imp.slice(0, 300).map(x => `<tr><td>${x.n}</td><td>${esc(x.rec.t.slice(0, 80))}</td><td>${esc(x.rec.a)}</td><td>${x.rec.y || ""}</td><td class="${x.errs.length ? "st-er" : x.dup ? "st-dup" : "st-ok"}">${x.errs.length ? "❌ " + esc(x.errs.join("، ")) : x.dup ? "⚠️ مكرر" : "✅ جاهز"}</td></tr>`).join("")}</table></div>
      <div class="row"><label style="display:flex;gap:6px;align-items:center;margin:0"><input type="checkbox" id="xDup"> استيراد المكرر أيضًا</label>
      <button class="btn" type="button" id="xGo">استيراد السجلات الجاهزة</button><button class="btn sec" type="button" id="xNo">إلغاء</button></div>`;
    $a("#xNo").onclick = () => { imp = null; $a("#xPrev").innerHTML = ""; $a("#xF").value = ""; };
    $a("#xGo").onclick = async () => {
      const withDup = $a("#xDup").checked, todo = imp.filter(x => !x.errs.length && (withDup || !x.dup));
      if (!todo.length) return msg("er", "لا توجد سجلات جاهزة للاستيراد.");
      const b = $a("#xGo"); b.disabled = true;
      try {
        const { F, db } = sdk; let done = 0;
        for (let i = 0; i < todo.length; i += 200) {
          const batch = F.writeBatch(db), now = F.serverTimestamp(), chunk = todo.slice(i, i + 200), made = [];
          chunk.forEach(x => {
            const ref = F.doc(F.collection(db, "lib_records")), { nt, ...rec } = x.rec;
            batch.set(ref, { ...rec, by: user.email, at: now, ut: now }); batch.set(F.doc(db, "lib_notes", ref.id), { nt, by: user.email, ut: now }); made.push({ ...rec, id: ref.id, at: Date.now() });
          });
          await batch.commit(); made.forEach(o => CLOUD.put(o)); done += chunk.length;
        }
        CLOUD.refresh(); imp = null; tab = "list"; viewMain(); msg("ok", `✅ تم استيراد ${done} سجل، وهي ظاهرة الآن في البحث.`);
      } catch (e) { b.disabled = false; msg("er", "تعذّر الاستيراد: " + esc(e && (e.code || e.message) || e) + " — ما تم حفظه قبل الخطأ يبقى محفوظًا."); }
    };
  }

  /* ---------- open ---------- */
  window.__ADM_OPEN = async function () {
    if (root) return;
    root = document.createElement("div"); root.id = "adm"; document.body.appendChild(root);
    root.addEventListener("click", e => { if (e.target === root) close(); });
    shell(`<h2>جارٍ التحميل…</h2>`);
    try {
      await loadSdk();
      if (!authBound) { authBound = true; sdk.Au.onAuthStateChanged(sdk.auth, u => { user = u; if (!root) return; if (!u) viewLogin(); else if (!isAdmin(u)) viewDenied(); else viewMain(); }); }
      else if (!user) viewLogin(); else if (!isAdmin(user)) viewDenied(); else viewMain();
    } catch (e) { viewLogin("تعذّر الاتصال بخدمة Firebase: " + esc(e && (e.code || e.message) || e)); }
  };
  window.__ADM_OPEN();
})();
