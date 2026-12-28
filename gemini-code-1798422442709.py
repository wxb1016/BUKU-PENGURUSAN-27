import pandas as pd, json, re

xlsx_path = "SENARAI_BERSATU_SMKTA_2027_terstruktur.xlsx"
df = pd.read_excel(xlsx_path, sheet_name="Senarai Bersatu 2027", header=3).fillna("")
for c in df.columns:
    df[c] = df[c].astype(str).str.strip()

records = df.to_dict(orient="records")
data_json = json.dumps(records, ensure_ascii=False)

html_v2 = f"""<!DOCTYPE html>
<html lang="ms" data-theme="light">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard &amp; Lantikan SMKTA 2027 (HTML5 Lengkap)</title>
<style>
  :root {{
    --bg: #f1f5f9;
    --surface: #ffffff;
    --surface-2: #f8fafc;
    --text: #0f172a;
    --muted: #475569;
    --border: #e2e8f0;
    --primary: #0f766e;
    --primary-strong: #115e59;
    --primary-soft: rgba(15, 118, 110, 0.12);
    --shadow: 0 10px 25px -10px rgba(15, 23, 42, 0.12);
    --radius: 16px;
  }}
  [data-theme="dark"] {{
    --bg: #0b1120;
    --surface: #111827;
    --surface-2: #1e293b;
    --text: #f8fafc;
    --muted: #94a3b8;
    --border: #273549;
    --primary: #2dd4bf;
    --primary-strong: #14b8a6;
    --primary-soft: rgba(45, 212, 191, 0.14);
    --shadow: 0 14px 30px -12px rgba(0, 0, 0, 0.55);
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    background: var(--bg);
    color: var(--text);
  }}
  header {{
    position: sticky; top: 0; z-index: 30;
    backdrop-filter: blur(12px);
    background: color-mix(in srgb, var(--surface) 88%, transparent);
    border-bottom: 1px solid var(--border);
    padding: 14px 22px;
    display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between;
  }}
  .brand {{ display: flex; align-items: center; gap: 12px; }}
  .logo {{
    width: 42px; height: 42px; border-radius: 12px;
    background: linear-gradient(135deg, var(--primary), #0284c7);
    color: #fff; font-weight: 800; display: grid; place-items: center;
  }}
  .brand h1 {{ margin: 0; font-size: 1.12rem; }}
  .brand p {{ margin: 2px 0 0; font-size: 0.78rem; color: var(--muted); }}
  .toolbar {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
  button, select, input {{
    font: inherit; font-size: 0.86rem; border-radius: 10px;
    border: 1px solid var(--border); background: var(--surface); color: var(--text); padding: 8px 12px;
  }}
  button {{ cursor: pointer; font-weight: 600; }}
  button.primary {{ background: var(--primary); color: #fff; border-color: var(--primary); }}
  [data-theme="dark"] button.primary {{ color: #052e2b; }}
  .tabs {{
    display: flex; flex-wrap: wrap; gap: 8px;
    max-width: 1440px; margin: 18px auto 0; padding: 0 22px;
  }}
  .tab-btn.active {{
    background: var(--primary); color: #fff; border-color: var(--primary);
  }}
  .container {{ max-width: 1440px; margin: 14px auto 48px; padding: 0 22px; display: flex; flex-direction: column; gap: 18px; }}
  .grid-4 {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 14px; }}
  .grid-2 {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(360px, 1fr)); gap: 16px; }}
  .card {{
    background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius);
    padding: 18px; box-shadow: var(--shadow);
  }}
  .kpi-val {{ font-size: 1.85rem; font-weight: 800; margin: 4px 0; }}
  .muted {{ color: var(--muted); font-size: 0.82rem; }}
  canvas {{ width: 100%; height: 300px; display: block; border-radius: 12px; background: var(--surface-2); }}
  .table-wrap {{ overflow: auto; max-height: 520px; border: 1px solid var(--border); border-radius: 12px; }}
  table {{ width: 100%; border-collapse: collapse; min-width: 820px; }}
  th, td {{ padding: 10px 12px; border-bottom: 1px solid var(--border); text-align: left; font-size: 0.85rem; vertical-align: top; }}
  th {{ position: sticky; top: 0; background: var(--surface-2); color: var(--muted); text-transform: uppercase; font-size: 0.74rem; }}
  .pill {{ display: inline-block; padding: 3px 9px; border-radius: 999px; background: var(--primary-soft); color: var(--primary); font-weight: 700; font-size: 0.75rem; }}
  .hidden {{ display: none !important; }}
  @media print {{
    header, .tabs, .no-print {{ display: none !important; }}
    .card {{ box-shadow: none; border: 1px solid #cbd5e1; }}
  }}
</style>
</head>
<body>
<header>
  <div class="brand">
    <div class="logo">27</div>
    <div>
      <h1>Senarai Bersatu SMKTA 2027 — Dashboard &amp; Lantikan</h1>
      <p id="metaInfo">102 rekod staf • Carian, Analisis KP/SU, Rumah Sukan 3D &amp; Eksport CSV/Cetak</p>
    </div>
  </div>
  <div class="toolbar">
    <button id="themeBtn" type="button">🌙 Tema</button>
    <button id="printBtn" type="button">🖨 Cetak / PDF</button>
    <button id="exportCsvBtn" type="button" class="primary">⬇ Eksport CSV</button>
  </div>
</header>

<nav class="tabs">
  <button class="tab-btn active" data-tab="ringkasan">Ringkasan &amp; Graf 2D/3D</button>
  <button class="tab-btn" data-tab="rumah">Ikut Rumah Sukan</button>
  <button class="tab-btn" data-tab="lantikan">Senarai KP &amp; SU (Lantikan)</button>
  <button class="tab-btn" data-tab="semua">Direktori Penuh (102)</button>
</nav>

<main class="container">
  <!-- TAB 1: RINGKASAN -->
  <section id="tab-ringkasan" class="tab-panel">
    <div class="grid-4" id="kpiRow"></div>
    <div class="grid-2" style="margin-top:16px;">
      <div class="card">
        <h3>Taburan Gred Staf (2D)</h3>
        <canvas id="chartGred"></canvas>
      </div>
      <div class="card">
        <h3>Rumah Sukan Interaktif (3D — Seret untuk Putar)</h3>
        <canvas id="chart3d"></canvas>
      </div>
    </div>
  </section>

  <!-- TAB 2: RUMAH SUKAN -->
  <section id="tab-rumah" class="tab-panel hidden">
    <div class="card">
      <div style="display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between;margin-bottom:12px;">
        <h3 style="margin:0;">Agihan Mengikut Rumah Sukan</h3>
        <select id="rumahSelect">
          <option value="ALL">Semua Rumah Sukan</option>
          <option value="HIJAU">HIJAU</option>
          <option value="MERAH">MERAH</option>
          <option value="BIRU">BIRU</option>
          <option value="KUNING">KUNING</option>
          <option value="LAIN">Perlu Semakan / Kosong</option>
        </select>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Bil</th><th>Nama</th><th>Gred</th><th>Rumah Sukan</th><th>Unit Uniform</th><th>Persatuan / Kelab</th><th>Sukan Permainan</th></tr></thead>
          <tbody id="rumahBody"></tbody>
        </table>
      </div>
    </div>
  </section>

  <!-- TAB 3: KP & SU -->
  <section id="tab-lantikan" class="tab-panel hidden">
    <div class="grid-2">
      <div class="card">
        <h3>Ketua Panitia (KP) — <span class="pill" id="kpCount">0</span></h3>
        <div class="table-wrap">
          <table><thead><tr><th>Bil</th><th>Nama</th><th>Gred</th><th>Kurikulum (JK / Jawatan)</th></tr></thead><tbody id="kpBody"></tbody></table>
        </div>
      </div>
      <div class="card">
        <h3>Setiausaha / Pen. SU / KSU — <span class="pill" id="suCount">0</span></h3>
        <div class="table-wrap">
          <table><thead><tr><th>Bil</th><th>Nama</th><th>Gred</th><th>Bidang</th></tr></thead><tbody id="suBody"></tbody></table>
        </div>
      </div>
    </div>
  </section>

  <!-- TAB 4: SEMUA -->
  <section id="tab-semua" class="tab-panel hidden">
    <div class="card">
      <div style="display:flex;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
        <input id="qInput" type="search" placeholder="Cari nama, jawatan, gred, JK..." style="flex:1;min-width:220px;">
        <select id="gredSelect"><option value="">Semua Gred</option></select>
      </div>
      <div class="table-wrap">
        <table><thead><tr><th>Bil</th><th>Nama</th><th>Jawatan</th><th>Gred</th><th>Pentadbiran (JK)</th><th>Kurikulum (JK)</th><th>HEM (JK)</th><th>Rumah Sukan</th></tr></thead><tbody id="allBody"></tbody></table>
      </div>
    </div>
  </section>
</main>

<script>
(() => {{
  const DATA = {data_json};
  let rotX = 0.42, rotY = -0.5, drag = false, lx = 0, ly = 0;

  const normRumah = v => {{
    const u = String(v||"").toUpperCase().replace(/\\(K\\)/g,"").replace(/RUMAH\\s+/g,"").trim();
    return ["KUNING","BIRU","MERAH","HIJAU"].includes(u) ? u : "LAIN";
  }};
  const esc = s => String(s??"").replace(/[&<>"']/g, m => ({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[m]));

  // Tabs
  document.querySelectorAll(".tab-btn").forEach(btn => {{
    btn.addEventListener("click", () => {{
      document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      document.querySelectorAll(".tab-panel").forEach(p => p.classList.add("hidden"));
      document.getElementById("tab-" + btn.dataset.tab).classList.remove("hidden");
      drawCharts();
    }});
  }});

  // KPIs
  const kpList = DATA.filter(r => /\\bKP\\b/i.test(`${{r["KURIKULUM (JK)"]}} ${{r["KURIKULUM (JAWATAN)"]}}`));
  const suList = DATA.map(r => {{
    const areas = [];
    if (/setiausaha|pen\\.?\\s*su|p\\.su|\\bsu\\b|ksu/i.test(`${{r["PENG & PENTADBIRAN (JK)"]}} ${{r["PENG & PENTADBIRAN (JAWATAN)"]}}`)) areas.push("Pentadbiran");
    if (/setiausaha|pen\\.?\\s*su|p\\.su|\\bsu\\b|ksu/i.test(`${{r["KURIKULUM (JK)"]}} ${{r["KURIKULUM (JAWATAN)"]}}`)) areas.push("Kurikulum");
    if (/setiausaha|pen\\.?\\s*su|p\\.su|\\bsu\\b|ksu/i.test(`${{r["HAL EHWAL MURID (JK)"]}} ${{r["HAL EHWAL MURID (JAWATAN)"]}}`)) areas.push("HEM");
    return areas.length ? {{ ...r, areas: areas.join(", ") }} : null;
  }}).filter(Boolean);

  document.getElementById("kpiRow").innerHTML = [
    ["Jumlah Staf", DATA.length, "Bil. 1–102"],
    ["Ketua Panitia (KP)", kpList.length, "Bidang Kurikulum"],
    ["Setiausaha / Pen. SU", suList.length, "Pentadbiran, Kurikulum & HEM"],
    ["Rumah Sukan Aktif", 4, "Hijau, Merah, Biru, Kuning"]
  ].map(([l,v,s]) => `<div class="card"><div class="muted">${{l}}</div><div class="kpi-val">${{v}}</div><div class="muted">${{s}}</div></div>`).join("");

  // KP & SU tables
  document.getElementById("kpCount").textContent = kpList.length;
  document.getElementById("suCount").textContent = suList.length;
  document.getElementById("kpBody").innerHTML = kpList.map(r => `<tr><td>${{esc(r["BIL"])}}</td><td><strong>${{esc(r["NAMA"])}}</strong></td><td>${{esc(r["GRED"])}}</td><td>${{esc(r["KURIKULUM (JK)"] || r["KURIKULUM (JAWATAN)"])}}</td></tr>`).join("");
  document.getElementById("suBody").innerHTML = suList.map(r => `<tr><td>${{esc(r["BIL"])}}</td><td><strong>${{esc(r["NAMA"])}}</strong></td><td>${{esc(r["GRED"])}}</td><td><span class="pill">${{esc(r.areas)}}</span></td></tr>`).join("");

  // Rumah Sukan table
  const rumahSel = document.getElementById("rumahSelect");
  function renderRumah() {{
    const f = rumahSel.value;
    const rows = DATA.filter(r => f === "ALL" ? true : normRumah(r["RUMAH SUKAN"]) === f);
    document.getElementById("rumahBody").innerHTML = rows.map(r => `<tr><td>${{esc(r["BIL"])}}</td><td><strong>${{esc(r["NAMA"])}}</strong></td><td>${{esc(r["GRED"])}}</td><td>${{esc(r["RUMAH SUKAN"] || "-")}}</td><td>${{esc(r["UNIT UNIFORM"] || "-")}}</td><td>${{esc(r["PERSATUAN / KELAB"] || "-")}}</td><td>${{esc(r["SUKAN PERMAINAN"] || "-")}}</td></tr>`).join("");
  }}
  rumahSel.addEventListener("change", renderRumah);
  renderRumah();

  // All table
  const gredSel = document.getElementById("gredSelect");
  [...new Set(DATA.map(r => r["GRED"]).filter(Boolean))].sort().forEach(g => {{
    const o = document.createElement("option"); o.value = g; o.textContent = g; gredSel.appendChild(o);
  }});
  const qInput = document.getElementById("qInput");
  function renderAll() {{
    const q = qInput.value.trim().toLowerCase();
    const g = gredSel.value;
    const rows = DATA.filter(r => (!g || r["GRED"] === g) && (!q || Object.values(r).some(v => String(v).toLowerCase().includes(q))));
    document.getElementById("allBody").innerHTML = rows.map(r => `<tr><td>${{esc(r["BIL"])}}</td><td><strong>${{esc(r["NAMA"])}}</strong></td><td>${{esc(r["JAWATAN"]||"-")}}</td><td>${{esc(r["GRED"])}}</td><td>${{esc(r["PENG & PENTADBIRAN (JK)"]||"-")}}</td><td>${{esc(r["KURIKULUM (JK)"]||"-")}}</td><td>${{esc(r["HAL EHWAL MURID (JK)"]||"-")}}</td><td>${{esc(r["RUMAH SUKAN"]||"-")}}</td></tr>`).join("");
  }}
  qInput.addEventListener("input", renderAll);
  gredSel.addEventListener("change", renderAll);
  renderAll();

  // Charts
  function drawCharts() {{
    const dark = document.documentElement.getAttribute("data-theme") === "dark";
    // 2D Gred
    const c1 = document.getElementById("chartGred");
    if (c1 && c1.offsetWidth) {{
      const dpr = window.devicePixelRatio || 1;
      c1.width = c1.offsetWidth * dpr; c1.height = c1.offsetHeight * dpr;
      const ctx = c1.getContext("2d"); ctx.scale(dpr, dpr);
      const map = {{}}; DATA.forEach(r => {{ const k = r["GRED"]||"N/A"; map[k]=(map[k]||0)+1; }});
      const entries = Object.entries(map).sort((a,b)=>b[1]-a[1]);
      const maxV = Math.max(1, ...entries.map(e=>e[1]));
      const slot = (c1.offsetWidth - 60) / entries.length;
      entries.forEach(([k,v], i) => {{
        const bh = (v/maxV) * (c1.offsetHeight - 85);
        const x = 35 + i*slot + slot*0.18, y = c1.offsetHeight - 40 - bh, w = Math.min(48, slot*0.64);
        ctx.fillStyle = ["#0f766e","#0284c7","#6366f1","#d97706","#16a34a"][i%5];
        ctx.beginPath(); ctx.roundRect(x, y, w, bh, [8,8,0,0]); ctx.fill();
        ctx.fillStyle = dark ? "#f8fafc" : "#0f172a"; ctx.font = "bold 12px sans-serif"; ctx.textAlign = "center";
        ctx.fillText(v, x+w/2, y-6); ctx.fillText(k, x+w/2, c1.offsetHeight-18);
      }});
    }}
    // 3D Rumah
    const c2 = document.getElementById("chart3d");
    if (c2 && c2.offsetWidth) {{
      const dpr = window.devicePixelRatio || 1;
      c2.width = c2.offsetWidth * dpr; c2.height = c2.offsetHeight * dpr;
      const ctx = c2.getContext("2d"); ctx.scale(dpr, dpr);
      const groups = ["MERAH","HIJAU","BIRU","KUNING"];
      const cols = {{"MERAH":"#dc2626","HIJAU":"#16a34a","BIRU":"#2563eb","KUNING":"#eab308"}};
      const vals = groups.map(g => DATA.filter(r => normRumah(r["RUMAH SUKAN"])===g).length);
      const maxV = Math.max(1, ...vals);
      const cx = c2.offsetWidth*0.5, cy = c2.offsetHeight*0.72;
      const proj = (x,y,z) => {{
        const x1 = x*Math.cos(rotY)-z*Math.sin(rotY), z1 = x*Math.sin(rotY)+z*Math.cos(rotY);
        const y2 = y*Math.cos(rotX)-z1*Math.sin(rotX);
        return [cx+x1, cy-y2];
      }};
      groups.forEach((g,i) => {{
        const bx = (i-1.5)*76, bh = 25 + (vals[i]/maxV)*130, bw = 20;
        const p = [proj(bx-bw,0,-bw),proj(bx+bw,0,-bw),proj(bx+bw,0,bw),proj(bx-bw,0,bw),proj(bx-bw,bh,-bw),proj(bx+bw,bh,-bw),proj(bx+bw,bh,bw),proj(bx-bw,bh,bw)];
        const face = (ids, col) => {{ ctx.beginPath(); ids.forEach((k,j)=>j?ctx.lineTo(...p[k]):ctx.moveTo(...p[k])); ctx.closePath(); ctx.fillStyle=col; ctx.fill(); }};
        face([0,1,5,4], cols[g]+"cc"); face([1,2,6,5], cols[g]+"aa"); face([4,5,6,7], cols[g]);
        ctx.fillStyle = dark ? "#f8fafc" : "#0f172a"; ctx.font = "bold 12px sans-serif"; ctx.textAlign = "center";
        ctx.fillText(`${{g}} (${{vals[i]}})`, p[6][0], p[6][1]-10);
      }});
    }}
  }}
  const c2 = document.getElementById("chart3d");
  c2.addEventListener("pointerdown", e => {{ drag=true; lx=e.clientX; ly=e.clientY; }});
  window.addEventListener("pointerup", () => drag=false);
  window.addEventListener("pointermove", e => {{ if(!drag)return; rotY+=(e.clientX-lx)*0.01; rotX=Math.max(0.15,Math.min(1.1,rotX+(e.clientY-ly)*0.008)); lx=e.clientX; ly=e.clientY; drawCharts(); }});

  document.getElementById("themeBtn").addEventListener("click", () => {{
    const h = document.documentElement;
    h.setAttribute("data-theme", h.getAttribute("data-theme")==="dark"?"light":"dark");
    drawCharts();
  }});
  document.getElementById("printBtn").addEventListener("click", () => window.print());
  document.getElementById("exportCsvBtn").addEventListener("click", () => {{
    const cols = Object.keys(DATA[0]);
    const csv = [cols, ...DATA.map(r => cols.map(c => `"${{String(r[c]||"").replace(/"/g,'""')}}"`) )].map(l=>l.join(",")).join("\\r\\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob(["\\uFEFF"+csv],{{type:"text/csv;charset=utf-8;"}}));
    a.download = "SENARAI_BERSATU_SMKTA_2027_lantikan.csv";
    a.click();
  }});
  window.addEventListener("resize", drawCharts);
  drawCharts();
}})();
</script>
</body>
</html>
"""

with open("index_lantikan_2027.html", "w", encoding="utf-8") as f:
    f.write(html_v2)
print("Saved index_lantikan_2027.html")