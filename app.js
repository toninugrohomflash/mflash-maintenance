/* MFlash Maintenance & Service — aplikasi langganan (Supabase + JS murni) */
const sb = supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_ANON_KEY);
const S = { user: null, profil: null, cabang: [], paket: null, pakets: [], benefit: [], set: {}, fc: "" };
const charts = [];

/* ---------- utilitas ---------- */
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const rp = (n) => "Rp " + Number(n || 0).toLocaleString("id-ID", { maximumFractionDigits: 0 });
const rpJt = (n) => { n = Number(n || 0); return Math.abs(n) >= 1e9 ? "Rp " + (n / 1e9).toLocaleString("id-ID", { maximumFractionDigits: 2 }) + " M" : Math.abs(n) >= 1e6 ? "Rp " + (n / 1e6).toLocaleString("id-ID", { maximumFractionDigits: 1 }) + " jt" : rp(n); };
const BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
const BULAN_P = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
const tgl = (d) => { if (!d) return "-"; const x = new Date(String(d).slice(0, 10) + "T00:00:00"); return `${x.getDate()} ${BULAN[x.getMonth()]} ${x.getFullYear()}`; };
const tglP = (d) => { if (!d) return "-"; const x = new Date(String(d).slice(0, 10) + "T00:00:00"); return `${x.getDate()} ${BULAN_P[x.getMonth()]} ${x.getFullYear()}`; };
const blnLabel = (d) => { const x = new Date(String(d).slice(0, 10) + "T00:00:00"); return `${BULAN[x.getMonth()]} ${String(x.getFullYear()).slice(2)}`; };
const iso = (d) => { const x = new Date(d); x.setMinutes(x.getMinutes() - x.getTimezoneOffset()); return x.toISOString().slice(0, 10); };
const today = () => iso(new Date());
const bulanIni = () => today().slice(0, 7) + "-01";
const addMonth = (p, n) => { const d = new Date(p + "T00:00:00"); d.setMonth(d.getMonth() + n); return iso(d).slice(0, 7) + "-01"; };
const isAdmin = () => S.profil?.peran === "super_admin";
const cabangNama = (id) => S.cabang.find((c) => c.id === id)?.nama || "-";
const setting = (k, d = "") => S.set[k] ?? d;
/* ---------- paket bertingkat (Basic · Silver · Gold · Star) ---------- */
const paketTier = () => S.pakets.filter((p) => p.aktif && p.kode).sort((a, b) => a.unit_min - b.unit_min);
const paketById = (id) => S.pakets.find((p) => p.id === id) || null;
function paketUntuk(n) { const L = paketTier(); if (!L.length) return S.paket; let r = L[0]; for (const p of L) if (n >= (p.unit_min || 0)) r = p; return r; }
const rentangUnit = (p) => p?.kode ? (p.unit_max ? `${p.unit_min}–${p.unit_max} unit` : `${p.unit_min} unit ke atas`) : "";
const responTeks = (j) => (j % 24 === 0 ? `${j / 24}×24 jam` : `${j} jam`);
function ketPaket(p) {
  if (!p) return [];
  const k = [];
  if (p.diskon_jasa >= 100) k.push("Gratis biaya jasa servis perbaikan"); else if (p.diskon_jasa > 0) k.push(`Diskon jasa servis perbaikan ${p.diskon_jasa}%`);
  if (p.diskon_sparepart > 0) k.push(`Diskon sparepart ${p.diskon_sparepart}%`);
  if (p.respon_jam) k.push(`Respon kerusakan maksimal ${responTeks(p.respon_jam)}`);
  if (p.bonus_ac_unit > 0) k.push(`Bonus servis ${p.bonus_ac_unit} unit AC + tambah freon per tahun`);
  if (p.diskon_sewa > 0) k.push(`Diskon sewa laptop MFlash ${p.diskon_sewa}%`);
  return k.concat(p.keuntungan || []);
}
const benefitUntuk = (p) => S.benefit.filter((b) => b.aktif && (!b.paket_kode || !b.paket_kode.length || (p?.kode && b.paket_kode.includes(p.kode))));
const paketBadge = (p) => p ? `<span class="badge b-paket p-${esc(p.kode || "std")}">${esc(p.nama)}</span>` : "-";

function toast(msg, bad = false) {
  const t = $("#toast"); t.textContent = msg; t.className = "toast" + (bad ? " bad" : "");
  clearTimeout(t._t); t._t = setTimeout(() => t.classList.add("hidden"), bad ? 6000 : 3000);
}
// ambil semua baris (Supabase membatasi 1.000 baris per permintaan)
async function ambilSemua(buat) {
  let out = [];
  for (let i = 0; ; i += 1000) {
    const { data, error } = await buat().range(i, i + 999);
    if (error) { toast(error.message, true); throw error; }
    out = out.concat(data || []);
    if (!data || data.length < 1000) return out;
  }
}
// unduh Excel: sheets = [{ nama, kolom: [judul...], baris: [[...]] }]
function unduhExcel(namaFile, sheets) {
  if (!window.XLSX) { toast("Modul Excel belum termuat, coba muat ulang halaman", true); return; }
  const wb = XLSX.utils.book_new();
  sheets.forEach((sh) => {
    const ws = XLSX.utils.aoa_to_sheet([sh.kolom, ...sh.baris]);
    ws["!cols"] = sh.kolom.map((k, i) => ({ wch: Math.min(45, Math.max(String(k).length, ...sh.baris.slice(0, 300).map((b) => String(b[i] ?? "").length)) + 2) }));
    XLSX.utils.book_append_sheet(wb, ws, sh.nama.slice(0, 31));
  });
  XLSX.writeFile(wb, namaFile);
}
function cek({ data, error }) { if (error) { toast(error.message, true); throw error; } return data; }
function modal(title, html, onOpen) {
  $("#modalTitle").textContent = title; $("#modalBody").innerHTML = html;
  $("#modal").classList.remove("hidden"); onOpen && onOpen($("#modalBody"));
}
const tutupModal = () => $("#modal").classList.add("hidden");
const fd = (form) => Object.fromEntries(new FormData(form).entries());
function q(table, cols = "*", opt) { let x = sb.from(table).select(cols, opt); if (isAdmin() && S.fc) x = x.eq("cabang_id", +S.fc); return x; }
function cabangSelect(name = "cabang_id", val = "") {
  if (!isAdmin()) return `<input type="hidden" name="${name}" value="${S.profil.cabang_id}">`;
  return `<label>Cabang<select name="${name}" required><option value="">Pilih cabang</option>${S.cabang.map((c) => `<option value="${c.id}" ${+val === c.id || (!val && +S.fc === c.id) ? "selected" : ""}>${esc(c.nama)}</option>`).join("")}</select></label>`;
}
function waLink(no, text) {
  let n = String(no || "").replace(/\D/g, ""); if (n.startsWith("0")) n = "62" + n.slice(1);
  return n ? `https://wa.me/${n}?text=${encodeURIComponent(text)}` : "";
}
async function upload(path, blob, type) {
  cek(await sb.storage.from("dokumen").upload(path, blob, { upsert: true, contentType: type }));
  return path;
}
async function signedUrl(path) {
  if (!path) return "";
  const { data } = await sb.storage.from("dokumen").createSignedUrl(path, 3600);
  return data?.signedUrl || "";
}
const dataUrlToBlob = async (u) => (await fetch(u)).blob();
function hariBadge(h) {
  if (h < 0) return `<span class="badge b-bad">Terlambat ${-h} hari</span>`;
  if (h === 0) return `<span class="badge b-warn">Hari ini</span>`;
  return `<span class="badge ${h <= 3 ? "b-warn" : "b-info"}">H-${h}</span>`;
}
const STATUS = {
  aktif: "b-good", lunas: "b-good", selesai: "b-good", dipenuhi: "b-good",
  menunggu_ttd: "b-warn", belum_bayar: "b-warn", terjadwal: "b-info", dijadwal_ulang: "b-info", belum: "b-warn", draft: "b-mute",
  terlewat: "b-bad", ditangguhkan: "b-bad", batal: "b-mute", berakhir: "b-mute",
};
const stBadge = (s) => `<span class="badge ${STATUS[s] || "b-mute"}">${esc(String(s).replace(/_/g, " "))}</span>`;
function sigPad(canvas) {
  const r = Math.max(window.devicePixelRatio || 1, 1);
  canvas.width = canvas.offsetWidth * r; canvas.height = canvas.offsetHeight * r;
  canvas.getContext("2d").scale(r, r);
  return new SignaturePad(canvas, { penColor: "#0b1f44", backgroundColor: "rgba(255,255,255,0)" });
}

/* ---------- pesan WhatsApp ---------- */
function pesanWA(jenis, r) {
  const pt = setting("nama_perusahaan", "MFlash");
  const sapa = `Halo ${r.nama_pic || "Bapak/Ibu"} (${r.pelanggan}),`;
  if (jenis === "tagihan") {
    const telat = r.sisa_hari < 0;
    return `${sapa}\n\n${telat ? `Tagihan langganan maintenance Anda sudah *terlambat ${-r.sisa_hari} hari*.` : "Kami mengingatkan tagihan langganan maintenance Anda:"}\n\nNo. Akad: ${r.nomor_akad}\nJumlah: *${rp(r.nominal)}*\nJatuh tempo: ${tglP(r.tanggal)}\n\nPembayaran ke: ${setting("rekening_pembayaran", "-")}\nMohon kirim bukti transfer ke nomor ini. Abaikan pesan ini bila sudah membayar.\n\nTerima kasih,\n${pt} Maintenance — Cabang ${r.cabang}`;
  }
  if (jenis === "kunjungan") return `${sapa}\n\nTeknisi ${pt} dijadwalkan melakukan *kunjungan maintenance rutin* pada *${tglP(r.tanggal)}* (akad ${r.nomor_akad}).\n\nMohon konfirmasi apakah jadwal ini sesuai, atau beri tahu kami waktu yang lebih cocok.\n\nTerima kasih,\n${pt} Maintenance — Cabang ${r.cabang}`;
  if (jenis === "benefit") return `${sapa}\n\nSebagai pelanggan langganan maintenance ${pt} (akad ${r.nomor_akad}), Anda berhak atas benefit *${r.benefit || "langganan"}* yang akan kami penuhi paling lambat ${tglP(r.tanggal)}.\n\nKapan waktu yang cocok untuk pelaksanaannya?\n\nTerima kasih,\n${pt} Maintenance — Cabang ${r.cabang}`;
  return `${sapa}\n\nAkad langganan maintenance *${r.nomor_akad}* akan berakhir pada *${tglP(r.tanggal)}*. Agar layanan tidak terputus, kami siap membantu proses perpanjangan.\n\nTerima kasih,\n${pt} Maintenance — Cabang ${r.cabang}`;
}
async function kirimWA(jenis, r) {
  const url = waLink(r.no_wa, pesanWA(jenis, r));
  if (!url) return toast("Nomor WA pelanggan belum diisi", true);
  window.open(url, "_blank");
  const tahap = r.sisa_hari === 0 ? "H-0" : r.sisa_hari > 0 ? `H-${r.sisa_hari}` : `H+${-r.sisa_hari}`;
  await sb.from("log_pengingat").insert({ jenis, ref_id: r.ref_id, channel: "whatsapp", tahap, dikirim_oleh: S.user.id });
}

/* ---------- navigasi ---------- */
const ROUTES = [
  ["dashboard", "Dashboard"], ["pengingat", "Pengingat"], ["akad", "Akad"], ["tagihan", "Tagihan"],
  ["kunjungan", "Kunjungan"], ["benefit", "Benefit"], ["pelanggan", "Pelanggan"], ["care", "MFlash CARE"], ["accurate", "Dashboard Accurate"], ["pengaturan", "Pengaturan", true],
];
function renderNav(active, count) {
  $("#nav").innerHTML = ROUTES.filter((r) => !r[2] || isAdmin())
    .map(([k, l]) => `<a href="#/${k}" class="${active === k ? "on" : ""}">${l}${k === "pengingat" && count ? `<span class="count">${count}</span>` : ""}</a>`).join("");
}
async function router() {
  charts.splice(0).forEach((c) => c.destroy());
  const [route, id] = (location.hash.replace(/^#\//, "") || "dashboard").split("/");
  const r = ROUTES.find((x) => x[0] === route) || ROUTES[0];
  if (r[2] && !isAdmin()) { location.hash = "#/dashboard"; return; }
  $("#side").classList.remove("open");
  window.scrollTo(0, 0);
  $("#pageTitle").textContent = r[1];
  renderNav(r[0], S.jumlahPengingat);
  $("#view").innerHTML = `<div class="empty">Memuat…</div>`;
  try { await VIEWS[r[0]](id); } catch (e) { console.error(e); $("#view").innerHTML = `<div class="card err">Gagal memuat: ${esc(e.message)}</div>`; }
}
async function hitungPengingat() {
  const { count } = await q("v_pengingat", "ref_id", { count: "exact", head: true }).lte("sisa_hari", 0);
  S.jumlahPengingat = count || 0;
}

/* ---------- boot ---------- */
async function boot() {
  const { data: { session } } = await sb.auth.getSession();
  if (!session) { $("#login").classList.remove("hidden"); $("#app").classList.add("hidden"); return; }
  S.user = session.user;
  const { data: prof } = await sb.from("profil").select("*").eq("user_id", S.user.id).maybeSingle();
  if (!prof) { await sb.auth.signOut(); $("#loginErr").textContent = "Akun belum diatur oleh Super Admin."; $("#login").classList.remove("hidden"); return; }
  S.profil = prof;
  await muatMaster();
  $("#login").classList.add("hidden"); $("#app").classList.remove("hidden");
  $("#whoami").innerHTML = `<b>${esc(prof.nama)}</b><small>${isAdmin() ? "Super Admin" : "Cabang " + esc(cabangNama(prof.cabang_id))}</small>`;
  const cf = $("#cabangFilter");
  if (isAdmin()) {
    cf.classList.remove("hidden");
    cf.innerHTML = `<option value="">Semua cabang</option>` + S.cabang.map((c) => `<option value="${c.id}">${esc(c.nama)}</option>`).join("");
    cf.onchange = async () => { S.fc = cf.value; await hitungPengingat(); router(); };
  }
  await hitungPengingat();
  window.onhashchange = router; router();
}
async function muatMaster() {
  const [c, p, b, s] = await Promise.all([
    sb.from("cabang").select("*").order("nama"), sb.from("paket").select("*").order("urutan").order("id"),
    sb.from("benefit").select("*").order("id"), sb.from("pengaturan").select("*"),
  ]);
  S.cabang = c.data || []; S.pakets = p.data || []; S.paket = paketTier()[0] || S.pakets.find((x) => x.aktif) || null; S.benefit = b.data || [];
  S.set = Object.fromEntries((s.data || []).map((r) => [r.kunci, r.nilai]));
}
$("#loginForm").onsubmit = async (e) => {
  e.preventDefault(); $("#loginErr").textContent = "";
  let { email, password } = fd(e.target);
  email = email.trim().toLowerCase();
  if (!email.includes("@")) email = email.replace(/\s+/g, "") + "@cabang.mflash.id"; // login cabang pakai username
  const { error } = await sb.auth.signInWithPassword({ email, password });
  if (error) { $("#loginErr").textContent = /fetch|network/i.test(error.message) ? "Tidak bisa terhubung ke server. Cek koneksi atau config.js." : "Username/email atau password salah."; return; }
  boot();
};
$("#logout").onclick = async () => { await sb.auth.signOut(); location.hash = ""; location.reload(); };
$("#modalX").onclick = tutupModal;
$("#modal").onclick = (e) => { if (e.target.id === "modal") tutupModal(); };
$("#menuBtn").onclick = () => $("#side").classList.toggle("open");

/* =====================================================================
   VIEWS
   ===================================================================== */
const VIEWS = {};

/* ---------- DASHBOARD ---------- */
VIEWS.dashboard = async () => {
  const p0 = bulanIni(), p6 = addMonth(p0, -5);
  const [kpi, bul, kun, ping, pk] = await Promise.all([
    q("v_kpi_cabang"), q("v_bulanan").gte("periode", p6).lte("periode", p0),
    q("kunjungan", "status").eq("periode", p0), q("v_pengingat").order("sisa_hari").limit(8),
    q("v_paket_ringkas"),
  ]);
  const K = cek(kpi), B = cek(bul), KU = cek(kun), P = cek(ping);
  const PK = (pk.data || []).reduce((m, r) => { const x = m[r.paket_id] || (m[r.paket_id] = { akad: 0, unit: 0, mrr: 0 }); x.akad += +r.akad_aktif; x.unit += +r.unit_aktif; x.mrr += +r.mrr; return m; }, {});
  const paketRows = S.pakets.filter((p) => p.aktif || PK[p.id]?.akad);
  const sum = (arr, k) => arr.reduce((a, r) => a + Number(r[k] || 0), 0);
  const mitra = sum(K, "mitra_aktif");
  const target = isAdmin() && !S.fc ? Number(setting("target_mitra_aktif", 162)) : null;
  const bIni = B.filter((r) => r.periode === p0);
  const ditagih = sum(bIni, "ditagih"), terbayar = sum(bIni, "terbayar"), gp = sum(bIni, "gross_profit");
  const kunAktif = KU.filter((r) => r.status !== "batal");
  const kunSelesai = kunAktif.filter((r) => r.status === "selesai").length;
  const pct = (a, b) => (b ? Math.round((100 * a) / b) : 0);

  // seri 6 bulan
  const bulan = [...Array(6)].map((_, i) => addMonth(p6, i));
  const agg = (k) => bulan.map((m) => sum(B.filter((r) => r.periode === m), k));

  $("#view").innerHTML = `
  <div class="kpis">
    <div class="kpi"><div class="lbl">Mitra aktif</div><div class="val">${mitra}${target ? `<span class="muted" style="font-size:14px"> / ${target}</span>` : ""}</div>
      ${target ? `<div class="bar"><i style="width:${Math.min(100, pct(mitra, target))}%"></i></div><div class="sub">${pct(mitra, target)}% dari target</div>` : `<div class="sub">${sum(K, "akad_aktif")} akad aktif</div>`}</div>
    <div class="kpi"><div class="lbl">Pendapatan berulang / bulan</div><div class="val">${rpJt(sum(K, "mrr"))}</div><div class="sub">${sum(K, "unit_dimaintain")} unit di-maintain</div></div>
    <div class="kpi"><div class="lbl">Gross profit ${BULAN_P[+p0.slice(5, 7) - 1]}</div><div class="val">${rpJt(gp)}</div><div class="sub">Tagihan ${rpJt(ditagih)} dikurangi biaya</div></div>
    <div class="kpi"><div class="lbl">Tagihan terbayar bulan ini</div><div class="val">${pct(terbayar, ditagih)}%</div><div class="bar"><i style="width:${pct(terbayar, ditagih)}%"></i></div><div class="sub">${rpJt(terbayar)} dari ${rpJt(ditagih)}</div></div>
    <div class="kpi"><div class="lbl">Piutang terlambat</div><div class="val" style="color:${sum(K, "piutang_terlambat") ? "var(--bad)" : "inherit"}">${rpJt(sum(K, "piutang_terlambat"))}</div><div class="sub">Lewat jatuh tempo</div></div>
    <div class="kpi"><div class="lbl">Kunjungan bulan ini</div><div class="val">${kunSelesai}<span class="muted" style="font-size:14px"> / ${kunAktif.length}</span></div><div class="bar"><i style="width:${pct(kunSelesai, kunAktif.length)}%"></i></div><div class="sub">${sum(K, "benefit_terlambat")} benefit terlambat</div></div>
  </div>
  <div class="grid2">
    <div class="card"><h3>Tagihan vs terbayar, 6 bulan</h3>
      <div class="legend"><span><i style="background:var(--s1)"></i>Ditagih</span><span><i style="background:var(--s2)"></i>Terbayar</span></div>
      <div class="chart-box"><canvas id="c1" aria-label="Grafik tagihan dan pembayaran 6 bulan"></canvas></div></div>
    <div class="card"><h3>Gross profit, 6 bulan</h3><div class="legend">&nbsp;</div>
      <div class="chart-box"><canvas id="c2" aria-label="Grafik gross profit 6 bulan"></canvas></div></div>
  </div>
  <div class="card"><h3>Akad aktif per paket</h3><div class="paket-grid">${paketRows.map((p) => { const x = PK[p.id] || { akad: 0, unit: 0, mrr: 0 }; return `<div class="paket-cell">${paketBadge(p)}<div class="val">${x.akad}<span class="muted"> akad</span></div><small class="muted">${x.unit} unit · ${rpJt(x.mrr)} / bln</small></div>`; }).join("")}</div></div>
  <div class="card"><div class="card-head"><h3>Perlu tindakan</h3><a class="btn sm" href="#/pengingat">Lihat semua</a></div>
    ${P.length ? `<div class="tbl-wrap"><table><thead><tr><th>Jenis</th><th>Pelanggan</th><th>Tanggal</th><th>Status</th><th></th></tr></thead><tbody>
    ${P.map((r) => `<tr><td>${labelJenis(r.jenis)}</td><td>${esc(r.pelanggan)}<small>${esc(r.cabang)} · ${esc(r.nomor_akad)}</small></td><td>${tgl(r.tanggal)}</td><td>${hariBadge(r.sisa_hari)}</td><td class="act"><button class="btn wa sm" data-wa='${esc(JSON.stringify(r))}'>WhatsApp</button></td></tr>`).join("")}
    </tbody></table></div>` : `<div class="empty">Tidak ada tagihan, kunjungan, atau benefit yang jatuh tempo dalam 7 hari.</div>`}
  </div>
  ${isAdmin() && !S.fc ? `<div class="card"><h3>Per cabang</h3><div class="tbl-wrap"><table><thead><tr><th>Cabang</th><th class="num">Mitra aktif</th><th class="num">Pendapatan / bln</th><th class="num">Unit</th><th class="num">Terbayar bln ini</th><th class="num">Piutang terlambat</th><th class="num">Kunjungan tercapai</th><th class="num">Benefit terlambat</th></tr></thead><tbody>
    ${K.sort((a, b) => b.mrr - a.mrr).map((r) => `<tr><td>${esc(r.cabang)}</td><td class="num">${r.mitra_aktif}</td><td class="num">${rp(r.mrr)}</td><td class="num">${r.unit_dimaintain}</td><td class="num">${r.collection_rate_bulan_ini ?? "-"}${r.collection_rate_bulan_ini != null ? "%" : ""}</td><td class="num" style="color:${+r.piutang_terlambat ? "var(--bad)" : "inherit"}">${rp(r.piutang_terlambat)}</td><td class="num">${r.kunjungan_tercapai_pct ?? "-"}${r.kunjungan_tercapai_pct != null ? "%" : ""}</td><td class="num">${r.benefit_terlambat}</td></tr>`).join("")}
  </tbody></table></div></div>` : ""}`;

  $$("[data-wa]").forEach((b) => (b.onclick = () => { const r = JSON.parse(b.dataset.wa); kirimWA(r.jenis, r); }));

  const css = getComputedStyle(document.documentElement);
  const c1 = css.getPropertyValue("--s1").trim(), c2 = css.getPropertyValue("--s2").trim();
  const grid = css.getPropertyValue("--line").trim(), ink = css.getPropertyValue("--ink-2").trim();
  const base = {
    responsive: true, maintainAspectRatio: false, interaction: { mode: "index", intersect: false },
    plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => ` ${c.dataset.label}: ${rp(c.parsed.y)}` } } },
    scales: { x: { grid: { display: false }, ticks: { color: ink } }, y: { beginAtZero: true, grid: { color: grid }, border: { display: false }, ticks: { color: ink, callback: (v) => rpJt(v).replace("Rp ", "") } } },
  };
  const labels = bulan.map(blnLabel);
  charts.push(new Chart($("#c1"), { type: "bar", data: { labels, datasets: [
    { label: "Ditagih", data: agg("ditagih"), backgroundColor: c1, borderRadius: 4, borderSkipped: "start", maxBarThickness: 22 },
    { label: "Terbayar", data: agg("terbayar"), backgroundColor: c2, borderRadius: 4, borderSkipped: "start", maxBarThickness: 22 },
  ] }, options: { ...base, datasets: { bar: { categoryPercentage: 0.6, barPercentage: 0.9 } } } }));
  charts.push(new Chart($("#c2"), { type: "line", data: { labels, datasets: [
    { label: "Gross profit", data: agg("gross_profit"), borderColor: c1, backgroundColor: c1, borderWidth: 2, pointRadius: 4, pointHoverRadius: 6, tension: 0.25 },
  ] }, options: base }));
};
const labelJenis = (j) => ({ tagihan: "Tagihan", kunjungan: "Kunjungan", benefit: "Benefit", akad_habis: "Akad berakhir" }[j] || j);

/* ---------- PENGINGAT ---------- */
VIEWS.pengingat = async () => {
  const rows = cek(await q("v_pengingat").order("sisa_hari"));
  const ids = rows.map((r) => r.ref_id);
  const logs = ids.length ? cek(await sb.from("log_pengingat").select("ref_id,channel,dikirim_at").in("ref_id", ids).order("dikirim_at", { ascending: false })) : [];
  const terakhir = {}; logs.forEach((l) => { terakhir[l.ref_id] ??= l; });
  let tab = "semua";
  const draw = () => {
    const list = rows.filter((r) => tab === "semua" || r.jenis === tab);
    const n = (j) => rows.filter((r) => j === "semua" || r.jenis === j).length;
    $("#view").innerHTML = `
    <div class="tabs">${["semua", "tagihan", "kunjungan", "benefit", "akad_habis"].map((j) => `<button data-t="${j}" class="${tab === j ? "on" : ""}">${j === "semua" ? "Semua" : labelJenis(j)} (${n(j)})</button>`).join("")}</div>
    <p class="muted" style="margin:0">Menampilkan semua yang jatuh tempo dalam 7 hari ke depan dan yang sudah terlambat. Email terkirim otomatis tiap pagi; tombol WhatsApp membuka pesan yang sudah terisi.</p>
    <div class="tbl-wrap">${list.length ? `<table><thead><tr><th>Jenis</th><th>Pelanggan</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Tanggal</th><th class="num">Nominal</th><th>Status</th><th>Terakhir diingatkan</th><th></th></tr></thead><tbody>
      ${list.map((r, i) => { const l = terakhir[r.ref_id]; return `<tr><td>${labelJenis(r.jenis)}</td><td>${esc(r.pelanggan)}<small>${esc(r.nama_pic || "")} · ${esc(r.no_wa || "tanpa WA")}</small></td>${isAdmin() ? `<td>${esc(r.cabang)}</td>` : ""}<td>${tgl(r.tanggal)}<small>${esc(r.nomor_akad)}</small></td><td class="num">${r.nominal ? rp(r.nominal) : "-"}</td><td>${hariBadge(r.sisa_hari)}</td><td>${l ? `${l.channel === "email" ? "Email" : "WA"} · ${tgl(l.dikirim_at)}` : `<span class="muted">Belum</span>`}</td>
      <td class="act"><button class="btn wa sm" data-i="${i}">WhatsApp</button> <a class="btn sm" href="#/${r.jenis === "akad_habis" ? "akad/" + r.ref_id : r.jenis}">Buka</a></td></tr>`; }).join("")}
    </tbody></table>` : `<div class="empty">Tidak ada pengingat.</div>`}</div>`;
    $$(".tabs button").forEach((b) => (b.onclick = () => { tab = b.dataset.t; draw(); }));
    $$("[data-i]").forEach((b) => (b.onclick = async () => { const r = list[+b.dataset.i]; await kirimWA(r.jenis, r); terakhir[r.ref_id] = { channel: "whatsapp", dikirim_at: new Date().toISOString() }; draw(); }));
  };
  draw();
};

/* ---------- PELANGGAN ---------- */
VIEWS.pelanggan = async () => {
  const rows = cek(await q("pelanggan", "*, akad(status)").order("nama"));
  let cari = "";
  const draw = () => {
    const list = rows.filter((r) => !cari || (r.nama + r.nama_pic + r.no_wa).toLowerCase().includes(cari));
    $("#view").innerHTML = `<div class="toolbar"><input class="grow" id="cari" placeholder="Cari nama, PIC, atau WA" value="${esc(cari)}"><button class="btn primary" id="baru">+ Pelanggan</button></div>
    <div class="tbl-wrap">${list.length ? `<table><thead><tr><th>Pelanggan</th><th>PIC</th><th>Kontak</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Akad aktif</th><th></th></tr></thead><tbody>
    ${list.map((r) => `<tr><td><b>${esc(r.nama)}</b><small>${esc(r.alamat || "")}</small></td><td>${esc(r.nama_pic || "-")}<small>${esc(r.jabatan_pic || "")}</small></td><td>${esc(r.no_wa || "-")}<small>${esc(r.email || "")}</small></td>${isAdmin() ? `<td>${esc(cabangNama(r.cabang_id))}</td>` : ""}<td>${r.akad.filter((a) => a.status === "aktif").length}</td>
    <td class="act"><button class="btn sm" data-e="${r.id}">Ubah</button> <a class="btn sm primary" href="#/akad" data-akad="${r.id}">+ Akad</a>${btnHapus("pelanggan", r.id, "pelanggan " + r.nama)}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">Belum ada pelanggan.</div>`}</div>`;
    const c = $("#cari"); c.oninput = () => { cari = c.value.toLowerCase(); draw(); $("#cari").focus(); $("#cari").setSelectionRange(99, 99); };
    $("#baru").onclick = () => formPelanggan();
    $$("[data-e]").forEach((b) => (b.onclick = () => formPelanggan(rows.find((r) => r.id === b.dataset.e))));
    pasangHapus(router);
    $$("[data-akad]").forEach((b) => (b.onclick = (e) => { e.preventDefault(); formAkad(b.dataset.akad); }));
  };
  draw();
};
function formPelanggan(r = {}, after) {
  modal(r.id ? "Ubah pelanggan" : "Pelanggan baru", `<form class="form" id="f">
    ${cabangSelect("cabang_id", r.cabang_id)}
    <label>Nama perusahaan / pelanggan<input name="nama" required value="${esc(r.nama)}"></label>
    <label>Nama PIC<input name="nama_pic" value="${esc(r.nama_pic)}"></label>
    <label>Jabatan PIC<input name="jabatan_pic" value="${esc(r.jabatan_pic)}"></label>
    <label>No. WhatsApp<input name="no_wa" placeholder="0812xxxx" value="${esc(r.no_wa)}"></label>
    <label>Email (untuk pengingat otomatis)<input type="email" name="email" value="${esc(r.email)}"></label>
    <label>NPWP<input name="npwp" value="${esc(r.npwp)}"></label>
    <label class="full">Alamat<textarea name="alamat" rows="2">${esc(r.alamat)}</textarea></label>
    <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan</button></div></form>`, (el) => {
    $("#f", el).onsubmit = async (e) => {
      e.preventDefault(); const v = fd(e.target); v.cabang_id = +v.cabang_id;
      const res = r.id ? await sb.from("pelanggan").update(v).eq("id", r.id).select().single() : await sb.from("pelanggan").insert(v).select().single();
      const row = cek(res); tutupModal(); toast("Pelanggan tersimpan");
      after ? after(row) : router();
    };
  });
}

/* ---------- AKAD ---------- */
VIEWS.akad = async (id) => {
  if (id) return detailAkad(id);
  const rows = cek(await q("akad", "*, pelanggan(nama,nama_pic)").order("created_at", { ascending: false }));
  let st = "";
  const draw = () => {
    const list = rows.filter((r) => !st || r.status === st);
    $("#view").innerHTML = `<div class="toolbar"><select id="st"><option value="">Semua status</option>${["menunggu_ttd", "aktif", "ditangguhkan", "berakhir", "batal"].map((s) => `<option ${s === st ? "selected" : ""} value="${s}">${s.replace("_", " ")}</option>`).join("")}</select><span class="spacer"></span><button class="btn primary" id="baru">+ Akad baru</button></div>
    <div class="tbl-wrap">${list.length ? `<table><thead><tr><th>No. Akad</th><th>Pelanggan</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Paket</th><th class="num">Unit</th><th class="num">Per bulan</th><th>Masa berlaku</th><th>Status</th><th></th></tr></thead><tbody>
    ${list.map((r) => `<tr><td><b>${esc(r.nomor)}</b></td><td>${esc(r.pelanggan?.nama)}<small>${esc(r.pelanggan?.nama_pic || "")}</small></td>${isAdmin() ? `<td>${esc(cabangNama(r.cabang_id))}</td>` : ""}<td>${paketBadge(paketById(r.paket_id))}</td><td class="num">${r.jumlah_unit}</td><td class="num">${rp(r.harga_bulanan)}</td><td>${tgl(r.tgl_mulai)} – ${tgl(r.tgl_selesai)}<small>${r.durasi_bulan} bulan${r.perpanjang_otomatis ? " · perpanjang otomatis" : ""}</small></td><td>${stBadge(r.status)}</td><td class="act"><a class="btn sm" href="#/akad/${r.id}">${r.status === "menunggu_ttd" ? "Tanda tangan" : "Buka"}</a>${btnHapus("akad", r.id, "akad " + r.nomor + " (" + (r.pelanggan?.nama || "") + ")")}</td></tr>`).join("")}
    </tbody></table>` : `<div class="empty">Belum ada akad.</div>`}</div>`;
    $("#st").onchange = (e) => { st = e.target.value; draw(); };
    $("#baru").onclick = () => formAkad();
    pasangHapus(router);
  };
  draw();
};

async function formAkad(pelangganId = "") {
  if (!S.paket) return toast("Super Admin perlu mengisi paket di Pengaturan dulu.", true);
  const pel = cek(await q("pelanggan", "id,nama,cabang_id").order("nama"));
  let P = paketUntuk(1);
  modal("Akad langganan baru", `<form class="form" id="f">
    <label class="full">Pelanggan<div class="row"><select name="pelanggan_id" required style="flex:1"><option value="">Pilih pelanggan</option>${pel.map((p) => `<option value="${p.id}" data-c="${p.cabang_id}" ${p.id === pelangganId ? "selected" : ""}>${esc(p.nama)}${isAdmin() ? " — " + esc(cabangNama(p.cabang_id)) : ""}</option>`).join("")}</select><button type="button" class="btn" id="pelBaru">+ Baru</button></div></label>
    <label>Jumlah unit (PC, laptop, HP)<input type="number" name="jumlah_unit" id="jml" min="1" value="5" required></label>
    <label>Tanggal mulai<input type="date" name="tgl_mulai" required value="${today()}"></label>
    <div class="full paket-box" id="paketInfo"></div>
    <label>Durasi (bulan)<input type="number" name="durasi_bulan" id="durasi" min="1" value="${P.durasi_min_bulan}" required></label>
    <label>Tanggal jatuh tempo tiap bulan<input type="number" name="tgl_tagih" min="1" max="28" value="10" required></label>
    <label class="full">Biaya langganan / bulan (Rp)<input type="number" name="harga_bulanan" id="harga" min="0" step="1000" required><small class="muted" id="hargaKet"></small></label>
    <label class="chk full"><input type="checkbox" name="perpanjang_otomatis" checked> Perpanjang otomatis 12 bulan bila tidak dihentikan</label>
    <div class="full units-edit"><div class="row" style="justify-content:space-between;margin-bottom:6px"><b>Rincian unit (lampiran akad)</b><span><button type="button" class="btn sm" id="addU">+ Unit</button> <button type="button" class="btn sm" id="addU10">+ 10</button></span></div><div id="units"></div>
      <small class="muted">Boleh diisi sebagian dulu; jumlah unit untuk paket &amp; tagihan mengikuti kolom "Jumlah unit".</small></div>
    <label class="full">Catatan<textarea name="catatan" rows="2"></textarea></label>
    <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Buat akad &amp; lanjut tanda tangan</button></div></form>`, (el) => {
    const units = $("#units", el), harga = $("#harga", el), jml = $("#jml", el), info = $("#paketInfo", el);
    let hargaDiubah = false; harga.oninput = () => { hargaDiubah = true; ketHarga(); };
    const ketHarga = () => {
      const n = +jml.value || 0, std = P.harga_bulanan * n;
      $("#hargaKet", el).textContent = +harga.value === std ? `${rp(P.harga_bulanan)} × ${n} unit (harga paket ${P.nama})` : `Harga paket ${P.nama}: ${rp(std)} — harga diubah manual`;
    };
    const upd = () => {
      const n = Math.max(1, +jml.value || 1); P = paketUntuk(n);
      const kurang = P.kode && n < P.unit_min;
      info.innerHTML = `<div class="row" style="gap:10px;align-items:center">${paketBadge(P)}<b>${rp(P.harga_bulanan)}</b><span class="muted">/ unit / bulan · ${esc(rentangUnit(P))}</span></div>
        ${kurang ? `<p class="err" style="margin:6px 0 0">Paket ${esc(P.nama)} minimal ${P.unit_min} unit. Akad tetap bisa dibuat dengan harga ${esc(P.nama)}.</p>` : ""}
        <ul>${ketPaket(P).map((x) => `<li>${esc(x)}</li>`).join("")}</ul>`;
      const d = $("#durasi", el); d.min = P.durasi_min_bulan; if (+d.value < P.durasi_min_bulan) d.value = P.durasi_min_bulan;
      if (!hargaDiubah) harga.value = P.harga_bulanan * n;
      ketHarga();
    };
    const addU = () => {
      const d = document.createElement("div"); d.className = "u";
      d.innerHTML = `<input placeholder="Merk" name="u_merk"><input placeholder="Tipe" name="u_tipe"><input placeholder="No. seri" name="u_seri"><input placeholder="Lokasi" name="u_lokasi"><button type="button" class="btn sm danger" aria-label="Hapus unit">×</button>`;
      d.querySelector("button").onclick = () => d.remove();
      units.append(d);
      if (units.children.length > (+jml.value || 0)) { jml.value = units.children.length; upd(); }
    };
    jml.oninput = upd;
    $("#addU", el).onclick = addU; $("#addU10", el).onclick = () => { for (let i = 0; i < 10; i++) addU(); };
    upd();
    $("#pelBaru", el).onclick = () => formPelanggan({}, (row) => formAkad(row.id));
    $("#f", el).onsubmit = async (e) => {
      e.preventDefault(); const f = e.target; const v = fd(f);
      const sel = f.pelanggan_id.selectedOptions[0];
      const unitRows = $$(".u", units).map((u) => ({ merk: u.children[0].value.trim(), tipe: u.children[1].value.trim(), no_seri: u.children[2].value.trim(), lokasi: u.children[3].value.trim() }))
        .filter((u) => u.merk || u.tipe || u.no_seri || u.lokasi);
      const n = Math.max(+v.jumlah_unit || 1, unitRows.length);
      const ak = cek(await sb.from("akad").insert({
        pelanggan_id: v.pelanggan_id, cabang_id: +sel.dataset.c, paket_id: paketUntuk(n).id, jumlah_unit: n,
        harga_bulanan: +v.harga_bulanan, tgl_mulai: v.tgl_mulai, durasi_bulan: +v.durasi_bulan, tgl_tagih: +v.tgl_tagih,
        perpanjang_otomatis: !!v.perpanjang_otomatis, status: "menunggu_ttd", catatan: v.catatan || null,
      }).select().single());
      if (unitRows.length) cek(await sb.from("akad_unit").insert(unitRows.map((u) => ({ ...u, akad_id: ak.id }))));
      tutupModal(); location.hash = "#/akad/" + ak.id;
    };
  });
}

/* isi pasal akad — dipakai untuk tampilan layar & PDF */
function pasalAkad(ak, pl, units) {
  const pt = setting("nama_perusahaan", "MFlash");
  const P = paketById(ak.paket_id) || S.paket || {};
  const ben = benefitUntuk(P);
  const ket = ketPaket(P);
  const frek = { bulanan: "setiap bulan", triwulan: "setiap 3 bulan", semester: "setiap 6 bulan", tahunan: "setiap tahun", sekali: "satu kali di awal masa langganan" };
  return [
    ["Pasal 1 — Objek Perjanjian", [`${pt} ("Penyedia") memberikan layanan maintenance dan service berkala atas ${ak.jumlah_unit} unit milik ${pl.nama} ("Pelanggan") sebagaimana tercantum dalam Lampiran Unit.`]],
    ["Pasal 2 — Biaya Langganan dan Pembayaran", [
      P.kode ? `Pelanggan berlangganan Paket ${P.nama} (${rentangUnit(P)}) untuk ${ak.jumlah_unit} unit dengan biaya langganan sebesar ${rp(ak.harga_bulanan)} per bulan.` : `Biaya langganan sebesar ${rp(ak.harga_bulanan)} per bulan.`,
      `Tagihan diterbitkan setiap bulan dan wajib dibayar paling lambat tanggal ${ak.tgl_tagih} bulan berjalan ke rekening ${setting("rekening_pembayaran", "yang ditunjuk Penyedia")}.`,
      `Keterlambatan pembayaran lebih dari 14 hari memberi hak kepada Penyedia untuk menangguhkan layanan sampai tagihan dilunasi.`]],
    ["Pasal 3 — Kunjungan Maintenance", [
      `Penyedia melakukan ${P.kunjungan_per_bulan || 1} kali kunjungan maintenance setiap bulan pada jadwal yang disepakati.`,
      `Setiap kunjungan dituangkan dalam berita acara yang ditandatangani Pelanggan.`,
      `Penggantian suku cadang di luar cakupan paket ditagihkan terpisah setelah disetujui Pelanggan.`]],
    ["Pasal 4 — Benefit Pelanggan (Kewajiban Penyedia)", (() => { const isi = ket.map((x) => x + ".").concat(ben.map((b) => `${b.nama}${b.deskripsi ? " — " + b.deskripsi : ""} (${frek[b.frekuensi]}).`)); return isi.length ? isi : ["Sesuai ketentuan paket yang berlaku."]; })()],
    ["Pasal 5 — Jangka Waktu", [
      `Perjanjian berlaku ${ak.durasi_bulan} bulan, terhitung ${tglP(ak.tgl_mulai)} sampai ${tglP(ak.tgl_selesai)}.`,
      ak.perpanjang_otomatis ? `Perjanjian diperpanjang otomatis masing-masing 12 bulan, kecuali salah satu pihak memberitahukan penghentian secara tertulis paling lambat 30 hari sebelum berakhir.` : `Perjanjian berakhir pada tanggal tersebut dan dapat diperpanjang dengan akad baru.`]],
    ["Pasal 6 — Pengakhiran", [`Masing-masing pihak dapat mengakhiri perjanjian dengan pemberitahuan tertulis 30 hari sebelumnya. Kewajiban pembayaran yang telah jatuh tempo tetap harus diselesaikan.`]],
    ["Pasal 7 — Tanda Tangan Elektronik", [`Para pihak sepakat bahwa perjanjian ini ditandatangani secara elektronik dan memiliki kekuatan hukum yang sama dengan tanda tangan basah.`]],
  ];
}

async function detailAkad(id) {
  const ak = cek(await sb.from("akad").select("*, pelanggan(*), akad_unit(*)").eq("id", id).single());
  const pl = ak.pelanggan, units = ak.akad_unit;
  const pasal = pasalAkad(ak, pl, units);
  const [tg, ku, kb] = await Promise.all([
    sb.from("tagihan").select("*").eq("akad_id", id).order("periode"),
    sb.from("kunjungan").select("*").eq("akad_id", id).order("jadwal"),
    sb.from("kewajiban_benefit").select("*, benefit(nama)").eq("akad_id", id).order("periode"),
  ]);
  const [urlP, urlM, urlPdf] = await Promise.all([signedUrl(ak.ttd_pelanggan_url), signedUrl(ak.ttd_mflash_url), signedUrl(ak.pdf_url)]);
  const perluTtd = ak.status === "menunggu_ttd" || ak.status === "draft";
  $("#pageTitle").textContent = "Akad " + ak.nomor;
  $("#view").innerHTML = `
  <div class="row"><a class="btn sm" href="#/akad">← Semua akad</a><span class="spacer"></span>${stBadge(ak.status)}
    ${urlPdf ? `<a class="btn sm" href="${urlPdf}" target="_blank">Unduh PDF akad</a>` : ""}
    ${ak.status === "aktif" ? `<button class="btn sm" data-s="ditangguhkan">Tangguhkan</button><button class="btn sm danger" data-s="berakhir">Akhiri</button>` : ""}
    ${ak.status === "ditangguhkan" ? `<button class="btn sm primary" data-s="aktif">Aktifkan kembali</button><button class="btn sm danger" data-s="berakhir">Akhiri</button>` : ""}
    ${perluTtd ? `<button class="btn sm danger" data-s="batal">Batalkan</button>` : ""}${btnHapus("akad", ak.id, "akad " + ak.nomor + " (" + pl.nama + ")")}
  </div>
  <div class="doc">
    <h1>PERJANJIAN BERLANGGANAN MAINTENANCE &amp; SERVICE</h1><div class="nomor">No. ${esc(ak.nomor)}</div>
    <dl class="kv"><dt>Penyedia</dt><dd>${esc(setting("nama_perusahaan", "MFlash"))} — Cabang ${esc(cabangNama(ak.cabang_id))}</dd>
      <dt>Pelanggan</dt><dd>${esc(pl.nama)}</dd><dt>Diwakili</dt><dd>${esc(pl.nama_pic || "-")}${pl.jabatan_pic ? ", " + esc(pl.jabatan_pic) : ""}</dd>
      <dt>Alamat</dt><dd>${esc(pl.alamat || "-")}</dd><dt>NPWP</dt><dd>${esc(pl.npwp || "-")}</dd>
      <dt>Paket</dt><dd>${paketBadge(paketById(ak.paket_id))} ${ak.jumlah_unit} unit · ${rp(ak.harga_bulanan)} / bulan</dd></dl>
    ${pasal.map(([j, isi]) => `<h4>${esc(j)}</h4>${isi.length > 1 ? `<ol>${isi.map((x) => `<li>${esc(x)}</li>`).join("")}</ol>` : `<p>${esc(isi[0])}</p>`}`).join("")}
    <div class="row" style="justify-content:space-between;align-items:center"><h4>Lampiran Unit <span class="muted" style="font-weight:400">(${units.length} dari ${ak.jumlah_unit} unit terinci)</span></h4>${units.length < ak.jumlah_unit ? `<button class="btn sm" id="tambahUnit" type="button">+ Tambah rincian unit</button>` : ""}</div>
    <div class="tbl-wrap"><table><thead><tr><th>#</th><th>Merk</th><th>Tipe</th><th>No. seri</th><th>Lokasi</th></tr></thead><tbody>${units.length ? "" : `<tr><td colspan="5" class="muted">Rincian ${ak.jumlah_unit} unit menyusul.</td></tr>`}${units.map((u, i) => `<tr><td>${i + 1}</td><td>${esc(u.merk || "-")}</td><td>${esc(u.tipe || "-")}</td><td>${esc(u.no_seri || "-")}</td><td>${esc(u.lokasi || "-")}</td></tr>`).join("")}</tbody></table></div>
    <div class="sig-row">
      <div class="sig"><b>Pelanggan</b>${perluTtd ? `<input id="namaTtd" placeholder="Nama penanda tangan" value="${esc(pl.nama_pic || "")}"><canvas id="padP"></canvas><button class="btn sm" id="clrP" type="button">Ulangi</button>` : `${urlP ? `<img src="${urlP}" alt="Tanda tangan pelanggan">` : ""}<div>${esc(ak.ttd_nama_penanda || "")}<small class="muted" style="display:block">${ak.ttd_pelanggan_at ? new Date(ak.ttd_pelanggan_at).toLocaleString("id-ID") : ""}</small></div>`}</div>
      <div class="sig"><b>${esc(setting("nama_perusahaan", "MFlash"))}</b>${perluTtd ? `<input disabled value="${esc(S.profil.nama)}"><canvas id="padM"></canvas><button class="btn sm" id="clrM" type="button">Ulangi</button>` : `${urlM ? `<img src="${urlM}" alt="Tanda tangan MFlash">` : ""}<div>${ak.ttd_mflash_at ? new Date(ak.ttd_mflash_at).toLocaleString("id-ID") : ""}</div>`}</div>
    </div>
    ${perluTtd ? `<label class="chk" style="margin-top:14px"><input type="checkbox" id="setuju"> Pelanggan telah membaca dan menyetujui seluruh isi perjanjian ini.</label>
      <div class="row" style="margin-top:12px"><span class="spacer"></span><button class="btn primary" id="ttdBtn">Tandatangani &amp; aktifkan langganan</button></div>` : ""}
  </div>
  ${!perluTtd ? `<div class="grid2">
    <div class="card"><h3>Tagihan</h3>${miniTable(tg.data, ["periode", "jatuh_tempo", "nominal", "status"])}</div>
    <div class="card"><h3>Kunjungan</h3>${miniTable(ku.data, ["jadwal", "teknisi", "status"])}</div>
  </div><div class="card"><h3>Benefit</h3>${miniTable((kb.data || []).map((r) => ({ ...r, nama: r.benefit?.nama })), ["periode", "nama", "batas_waktu", "status"])}</div>` : ""}`;

  pasangHapus(() => (location.hash = "#/akad"));
  if ($("#tambahUnit")) $("#tambahUnit").onclick = () => modal("Tambah rincian unit", `<form class="form" id="fu">
      <label class="full">Satu unit per baris: Merk, Tipe, No. seri, Lokasi<textarea name="baris" rows="10" placeholder="Lenovo, ThinkPad E14, PF3ABC12, Ruang Guru&#10;Asus, Vivobook 14, N4XYZ98, Lab Komputer" required></textarea></label>
      <small class="muted full">Bisa ditempel langsung dari Excel (kolom dipisah tab atau koma). Maksimal ${ak.jumlah_unit - units.length} unit lagi.</small>
      <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan</button></div></form>`, (el) => {
    $("#fu", el).onsubmit = async (e) => {
      e.preventDefault();
      const rows = fd(e.target).baris.split(/\r?\n/).map((l) => l.trim()).filter(Boolean).slice(0, ak.jumlah_unit - units.length)
        .map((l) => { const c = l.split(/\t|,/).map((x) => x.trim()); return { akad_id: ak.id, merk: c[0] || null, tipe: c[1] || null, no_seri: c[2] || null, lokasi: c.slice(3).join(", ") || null }; });
      if (!rows.length) return toast("Belum ada baris unit", true);
      cek(await sb.from("akad_unit").insert(rows)); tutupModal(); toast(rows.length + " unit tersimpan"); router();
    };
  });
  $$("[data-s]").forEach((b) => (b.onclick = async () => {
    const s = b.dataset.s;
    if (!confirm(`Ubah status akad menjadi "${s}"? ${s !== "aktif" ? "Tagihan, kunjungan, dan benefit ke depan yang belum berjalan akan dibatalkan." : ""}`)) return;
    cek(await sb.from("akad").update({ status: s }).eq("id", id)); toast("Status akad diperbarui"); router();
  }));

  if (perluTtd) {
    const pP = sigPad($("#padP")), pM = sigPad($("#padM"));
    $("#clrP").onclick = () => pP.clear(); $("#clrM").onclick = () => pM.clear();
    $("#ttdBtn").onclick = async () => {
      const nama = $("#namaTtd").value.trim();
      if (!nama) return toast("Isi nama penanda tangan pelanggan", true);
      if (pP.isEmpty() || pM.isEmpty()) return toast("Kedua tanda tangan wajib diisi", true);
      if (!$("#setuju").checked) return toast("Centang persetujuan pelanggan dulu", true);
      const btn = $("#ttdBtn"); btn.disabled = true; btn.textContent = "Menyimpan…";
      try {
        const now = new Date().toISOString();
        const imgP = pP.toDataURL("image/png"), imgM = pM.toDataURL("image/png");
        const dir = `${ak.cabang_id}/akad/${ak.id}`;
        const [fp, fm] = await Promise.all([
          upload(`${dir}/ttd_pelanggan.png`, await dataUrlToBlob(imgP), "image/png"),
          upload(`${dir}/ttd_mflash.png`, await dataUrlToBlob(imgM), "image/png"),
        ]);
        const final = { ...ak, ttd_nama_penanda: nama, ttd_pelanggan_at: now, ttd_mflash_at: now };
        const pdf = buatPdfAkad(final, pl, units, pasal, imgP, imgM);
        const fpdf = await upload(`${dir}/akad_${ak.nomor.replace(/\//g, "-")}.pdf`, pdf, "application/pdf");
        cek(await sb.from("akad").update({
          ttd_pelanggan_url: fp, ttd_nama_penanda: nama, ttd_pelanggan_at: now,
          ttd_mflash_url: fm, ttd_mflash_oleh: S.user.id, ttd_mflash_at: now, pdf_url: fpdf, status: "aktif",
        }).eq("id", id));
        toast("Akad aktif. Tagihan dan jadwal kunjungan sudah dibuat."); router();
      } catch (e) { btn.disabled = false; btn.textContent = "Tandatangani & aktifkan langganan"; }
    };
  }
}
/* tombol Hapus per transaksi — hanya tampil untuk Super Admin (database juga menolak selain Super Admin) */
const HAPUS_INFO = {
  pelanggan: "Semua akad, tagihan, kunjungan, dan benefit milik pelanggan ini IKUT TERHAPUS.",
  akad: "Semua tagihan, kunjungan, dan benefit dari akad ini IKUT TERHAPUS.",
};
const btnHapus = (tabel, id, nama) => (isAdmin() ? ` <button class="btn sm danger" data-del="${tabel}" data-id="${id}" data-nm="${esc(nama)}">Hapus</button>` : "");
function pasangHapus(after) {
  $$("[data-del]").forEach((b) => (b.onclick = async () => {
    const t = b.dataset.del, info = HAPUS_INFO[t] ? "\n\n" + HAPUS_INFO[t] : "";
    if (!confirm(`Hapus ${b.dataset.nm}?${info}\n\nData yang dihapus tidak bisa dikembalikan.`)) return;
    b.disabled = true;
    const { data, error } = await sb.from(t).delete().eq("id", b.dataset.id).select("id");
    if (error || !data?.length) { b.disabled = false; return toast(error ? error.message : "Gagal menghapus: hanya Super Admin yang boleh menghapus.", true); }
    toast("Data terhapus"); await hitungPengingat(); renderNav(location.hash.replace(/^#\//, "").split("/")[0] || "dashboard", S.jumlahPengingat);
    after();
  }));
}
function miniTable(rows, cols) {
  if (!rows?.length) return `<div class="empty">Belum ada data.</div>`;
  const fmt = (k, v) => (k === "status" ? stBadge(v) : k === "nominal" ? rp(v) : /periode/.test(k) ? blnLabel(v) : /jadwal|jatuh|batas/.test(k) ? tgl(v) : esc(v ?? "-"));
  const lbl = { periode: "Periode", jatuh_tempo: "Jatuh tempo", nominal: "Nominal", status: "Status", jadwal: "Jadwal", teknisi: "Teknisi", nama: "Benefit", batas_waktu: "Batas" };
  return `<div class="tbl-wrap"><table><thead><tr>${cols.map((c) => `<th class="${c === "nominal" ? "num" : ""}">${lbl[c]}</th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr>${cols.map((c) => `<td class="${c === "nominal" ? "num" : ""}">${fmt(c, r[c])}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}
function buatPdfAkad(ak, pl, units, pasal, imgP, imgM) {
  const { jsPDF } = window.jspdf; const d = new jsPDF({ unit: "mm", format: "a4" });
  const W = 210, M = 20, CW = W - 2 * M; let y = 20;
  const need = (h) => { if (y + h > 280) { d.addPage(); y = 20; } };
  const para = (t, size = 10, style = "normal", indent = 0) => {
    d.setFont("helvetica", style); d.setFontSize(size);
    d.splitTextToSize(t, CW - indent).forEach((ln) => { need(5); d.text(ln, M + indent, y); y += size * 0.45 + 1; });
  };
  d.setFont("helvetica", "bold"); d.setFontSize(13);
  d.text("PERJANJIAN BERLANGGANAN MAINTENANCE & SERVICE", W / 2, y, { align: "center" }); y += 6;
  d.setFont("helvetica", "normal"); d.setFontSize(10); d.text("No. " + ak.nomor, W / 2, y, { align: "center" }); y += 10;
  [["Penyedia", `${setting("nama_perusahaan", "MFlash")} — Cabang ${cabangNama(ak.cabang_id)}`], ["Pelanggan", pl.nama], ["Diwakili", `${ak.ttd_nama_penanda}${pl.jabatan_pic ? ", " + pl.jabatan_pic : ""}`], ["Alamat", pl.alamat || "-"], ["NPWP", pl.npwp || "-"], ["Paket", `${paketById(ak.paket_id)?.nama || "-"} — ${ak.jumlah_unit} unit — ${rp(ak.harga_bulanan)} / bulan`]]
    .forEach(([k, v]) => { d.setFont("helvetica", "normal"); d.text(k, M, y); d.setFont("helvetica", "bold"); const l = d.splitTextToSize(v, CW - 35); d.text(l, M + 35, y); y += 5 * l.length; });
  y += 3;
  pasal.forEach(([j, isi]) => { y += 2; need(12); para(j, 10.5, "bold"); isi.forEach((x, i) => para((isi.length > 1 ? `${i + 1}. ` : "") + x, 10, "normal", isi.length > 1 ? 3 : 0)); });
  y += 3; need(12); para("Lampiran Unit", 10.5, "bold");
  if (!units.length) para(`Rincian ${ak.jumlah_unit} unit menyusul dan menjadi bagian tidak terpisahkan dari perjanjian ini.`, 9.5, "normal", 3);
  units.forEach((u, i) => para(`${i + 1}. ${[u.merk, u.tipe].filter(Boolean).join(" ") || "Unit"} — No. seri: ${u.no_seri || "-"} — Lokasi: ${u.lokasi || "-"}`, 9.5, "normal", 3));
  y += 8; need(55);
  const col = (x, judul, img, nama, waktu) => {
    d.setFont("helvetica", "bold"); d.setFontSize(10); d.text(judul, x, y);
    d.addImage(img, "PNG", x, y + 3, 60, 28);
    d.setFont("helvetica", "normal"); d.text(nama, x, y + 37); d.setFontSize(8); d.text(waktu, x, y + 42);
  };
  const w = new Date(ak.ttd_pelanggan_at).toLocaleString("id-ID");
  col(M, "Pelanggan", imgP, ak.ttd_nama_penanda, "Ditandatangani elektronik " + w);
  col(W / 2 + 5, setting("nama_perusahaan", "MFlash"), imgM, S.profil.nama, "Ditandatangani elektronik " + w);
  return d.output("blob");
}

/* ---------- TAGIHAN ---------- */
VIEWS.tagihan = async () => {
  let per = bulanIni(), st = "";
  const draw = async () => {
    let x = q("tagihan", "*, akad(nomor, pelanggan(nama,nama_pic,no_wa))").order("jatuh_tempo");
    if (per) x = x.eq("periode", per);
    if (st === "terlambat") x = x.eq("status", "belum_bayar").lt("jatuh_tempo", today()); else if (st) x = x.eq("status", st);
    const rows = cek(await x);
    const tot = (f) => rows.filter(f).reduce((a, r) => a + Number(r.nominal), 0);
    $("#view").innerHTML = `<div class="toolbar"><input type="month" id="per" value="${per.slice(0, 7)}"><button class="btn sm" id="semua">Semua bulan</button>
      <select id="st"><option value="">Semua status</option>${[["belum_bayar", "Belum bayar"], ["terlambat", "Terlambat"], ["lunas", "Lunas"], ["batal", "Batal"]].map(([v, l]) => `<option value="${v}" ${v === st ? "selected" : ""}>${l}</option>`).join("")}</select></div>
    <div class="kpis"><div class="kpi"><div class="lbl">Total ditagih</div><div class="val">${rpJt(tot((r) => r.status !== "batal"))}</div></div>
      <div class="kpi"><div class="lbl">Lunas</div><div class="val">${rpJt(tot((r) => r.status === "lunas"))}</div></div>
      <div class="kpi"><div class="lbl">Belum bayar</div><div class="val">${rpJt(tot((r) => r.status === "belum_bayar"))}</div></div></div>
    <div class="tbl-wrap">${rows.length ? `<table><thead><tr><th>No. tagihan</th><th>Pelanggan</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Periode</th><th>Jatuh tempo</th><th class="num">Nominal</th><th>Status</th><th></th></tr></thead><tbody>
    ${rows.map((r, i) => { const h = Math.round((new Date(r.jatuh_tempo) - new Date(today())) / 864e5); return `<tr><td>${esc(r.nomor)}<small>${esc(r.akad?.nomor)}</small></td><td>${esc(r.akad?.pelanggan?.nama)}</td>${isAdmin() ? `<td>${esc(cabangNama(r.cabang_id))}</td>` : ""}<td>${blnLabel(r.periode)}</td><td>${tgl(r.jatuh_tempo)}${r.status === "belum_bayar" && h <= 7 ? "<br>" + hariBadge(h) : ""}</td><td class="num">${rp(r.nominal)}</td><td>${stBadge(r.status)}${r.tgl_bayar ? `<small>${tgl(r.tgl_bayar)} · ${esc(r.metode_bayar || "")}</small>` : ""}</td>
      <td class="act">${r.status === "belum_bayar" ? `<button class="btn sm wa" data-wa="${i}">WA</button> <button class="btn sm primary" data-lunas="${i}">Tandai lunas</button>` : r.bukti_url ? `<button class="btn sm" data-bukti="${i}">Bukti</button>` : ""}${btnHapus("tagihan", r.id, "tagihan " + r.nomor + " (" + (r.akad?.pelanggan?.nama || "") + ")")}</td></tr>`; }).join("")}
    </tbody></table>` : `<div class="empty">Tidak ada tagihan.</div>`}</div>`;
    $("#per").onchange = (e) => { per = e.target.value ? e.target.value + "-01" : ""; draw(); };
    $("#semua").onclick = () => { per = ""; draw(); };
    $("#st").onchange = (e) => { st = e.target.value; draw(); };
    pasangHapus(draw);
    $$("[data-wa]").forEach((b) => (b.onclick = () => { const r = rows[+b.dataset.wa]; kirimWA("tagihan", { ref_id: r.id, pelanggan: r.akad.pelanggan.nama, nama_pic: r.akad.pelanggan.nama_pic, no_wa: r.akad.pelanggan.no_wa, nomor_akad: r.akad.nomor, nominal: r.nominal, tanggal: r.jatuh_tempo, cabang: cabangNama(r.cabang_id), sisa_hari: Math.round((new Date(r.jatuh_tempo) - new Date(today())) / 864e5) }); }));
    $$("[data-bukti]").forEach((b) => (b.onclick = async () => window.open(await signedUrl(rows[+b.dataset.bukti].bukti_url), "_blank")));
    $$("[data-lunas]").forEach((b) => (b.onclick = () => {
      const r = rows[+b.dataset.lunas];
      modal("Catat pembayaran", `<p><b>${esc(r.akad.pelanggan.nama)}</b> — ${esc(r.nomor)} — ${rp(r.nominal)}</p><form class="form" id="f">
        <label>Tanggal bayar<input type="date" name="tgl_bayar" value="${today()}" required></label>
        <label>Metode<select name="metode_bayar"><option>Transfer</option><option>Tunai</option><option>Giro</option><option>Lainnya</option></select></label>
        <label class="full">Bukti bayar (foto/PDF, opsional)<input type="file" name="bukti" accept="image/*,application/pdf"></label>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan lunas</button></div></form>`, (el) => {
        $("#f", el).onsubmit = async (e) => {
          e.preventDefault(); const f = e.target; const file = f.bukti.files[0];
          const upd = { status: "lunas", tgl_bayar: f.tgl_bayar.value, metode_bayar: f.metode_bayar.value };
          if (file) upd.bukti_url = await upload(`${r.cabang_id}/tagihan/${r.id}/${Date.now()}_${file.name}`, file, file.type);
          cek(await sb.from("tagihan").update(upd).eq("id", r.id)); tutupModal(); toast("Pembayaran tercatat"); hitungPengingat(); draw();
        };
      });
    }));
  };
  await draw();
};

/* ---------- KUNJUNGAN ---------- */
VIEWS.kunjungan = async () => {
  let per = bulanIni(), st = "";
  const draw = async () => {
    let x = q("kunjungan", "*, akad(nomor, pelanggan(nama,nama_pic,no_wa,alamat))").order("jadwal");
    if (per) x = x.eq("periode", per); if (st) x = x.eq("status", st);
    const rows = cek(await x);
    $("#view").innerHTML = `<div class="toolbar"><input type="month" id="per" value="${per.slice(0, 7)}"><button class="btn sm" id="semua">Semua bulan</button>
      <select id="st"><option value="">Semua status</option>${["terjadwal", "dijadwal_ulang", "selesai", "terlewat", "batal"].map((v) => `<option value="${v}" ${v === st ? "selected" : ""}>${v.replace("_", " ")}</option>`).join("")}</select></div>
    <div class="tbl-wrap">${rows.length ? `<table><thead><tr><th>Jadwal</th><th>Pelanggan</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Teknisi</th><th>Status</th><th class="num">Biaya</th><th></th></tr></thead><tbody>
    ${rows.map((r, i) => { const h = Math.round((new Date(r.jadwal) - new Date(today())) / 864e5); const open = ["terjadwal", "dijadwal_ulang", "terlewat"].includes(r.status); return `<tr><td>${tgl(r.jadwal)}${open && h <= 7 ? "<br>" + hariBadge(h) : ""}<small>Kunjungan ke-${r.ke}</small></td><td>${esc(r.akad?.pelanggan?.nama)}<small>${esc(r.akad?.pelanggan?.alamat || "")}</small></td>${isAdmin() ? `<td>${esc(cabangNama(r.cabang_id))}</td>` : ""}<td>${esc(r.teknisi || "-")}</td><td>${stBadge(r.status)}${r.tgl_realisasi ? `<small>${tgl(r.tgl_realisasi)}</small>` : ""}</td><td class="num">${r.biaya ? rp(r.biaya) : "-"}</td>
      <td class="act">${open ? `<button class="btn sm wa" data-wa="${i}">WA</button> <button class="btn sm" data-ulang="${i}">Jadwal ulang</button> <button class="btn sm primary" data-done="${i}">Selesai</button>` : r.status === "selesai" ? `<button class="btn sm" data-lihat="${i}">Laporan</button>` : ""}${btnHapus("kunjungan", r.id, "kunjungan " + tgl(r.jadwal) + " (" + (r.akad?.pelanggan?.nama || "") + ")")}</td></tr>`; }).join("")}
    </tbody></table>` : `<div class="empty">Tidak ada kunjungan.</div>`}</div>`;
    $("#per").onchange = (e) => { per = e.target.value ? e.target.value + "-01" : ""; draw(); };
    $("#semua").onclick = () => { per = ""; draw(); };
    $("#st").onchange = (e) => { st = e.target.value; draw(); };
    pasangHapus(draw);
    $$("[data-wa]").forEach((b) => (b.onclick = () => { const r = rows[+b.dataset.wa]; kirimWA("kunjungan", { ref_id: r.id, pelanggan: r.akad.pelanggan.nama, nama_pic: r.akad.pelanggan.nama_pic, no_wa: r.akad.pelanggan.no_wa, nomor_akad: r.akad.nomor, tanggal: r.jadwal, cabang: cabangNama(r.cabang_id), sisa_hari: Math.round((new Date(r.jadwal) - new Date(today())) / 864e5) }); }));
    $$("[data-ulang]").forEach((b) => (b.onclick = () => {
      const r = rows[+b.dataset.ulang];
      modal("Jadwal ulang kunjungan", `<form class="form" id="f"><label>Tanggal baru<input type="date" name="jadwal" value="${r.jadwal}" required></label><label>Teknisi<input name="teknisi" value="${esc(r.teknisi)}"></label>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan</button></div></form>`, (el) => {
        $("#f", el).onsubmit = async (e) => { e.preventDefault(); const v = fd(e.target); cek(await sb.from("kunjungan").update({ ...v, status: "dijadwal_ulang" }).eq("id", r.id)); tutupModal(); toast("Jadwal diperbarui"); draw(); };
      });
    }));
    $$("[data-done]").forEach((b) => (b.onclick = () => {
      const r = rows[+b.dataset.done];
      modal("Laporan kunjungan", `<p><b>${esc(r.akad.pelanggan.nama)}</b> — ${esc(r.akad.nomor)}</p><form class="form" id="f">
        <label>Tanggal kunjungan<input type="date" name="tgl_realisasi" value="${today()}" required></label>
        <label>Teknisi<input name="teknisi" value="${esc(r.teknisi)}" required></label>
        <label class="full">Temuan<textarea name="temuan" rows="2"></textarea></label>
        <label class="full">Tindakan<textarea name="tindakan" rows="2"></textarea></label>
        <label>Biaya teknisi + sparepart (Rp)<input type="number" name="biaya" min="0" step="1000" value="0"></label>
        <label>Foto (bisa lebih dari satu)<input type="file" name="foto" accept="image/*" multiple></label>
        <div class="sig full"><b>Tanda tangan pelanggan (berita acara)</b><canvas id="pad"></canvas><button class="btn sm" type="button" id="clr">Ulangi</button></div>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan laporan</button></div></form>`, (el) => {
        const pad = sigPad($("#pad", el)); $("#clr", el).onclick = () => pad.clear();
        $("#f", el).onsubmit = async (e) => {
          e.preventDefault(); const f = e.target; const btn = $("button.primary", f); btn.disabled = true;
          try {
            const dir = `${r.cabang_id}/kunjungan/${r.id}`;
            const foto = await Promise.all([...f.foto.files].map((file, i) => upload(`${dir}/foto_${Date.now()}_${i}.${file.name.split(".").pop()}`, file, file.type)));
            const ttd = pad.isEmpty() ? null : await upload(`${dir}/ttd.png`, await dataUrlToBlob(pad.toDataURL("image/png")), "image/png");
            cek(await sb.from("kunjungan").update({ status: "selesai", tgl_realisasi: f.tgl_realisasi.value, teknisi: f.teknisi.value, temuan: f.temuan.value, tindakan: f.tindakan.value, biaya: +f.biaya.value || 0, foto_urls: foto.length ? foto : null, ttd_pelanggan_url: ttd }).eq("id", r.id));
            tutupModal(); toast("Kunjungan selesai"); hitungPengingat(); draw();
          } catch { btn.disabled = false; }
        };
      });
    }));
    $$("[data-lihat]").forEach((b) => (b.onclick = async () => {
      const r = rows[+b.dataset.lihat];
      const foto = await Promise.all((r.foto_urls || []).map(signedUrl)); const ttd = await signedUrl(r.ttd_pelanggan_url);
      modal("Laporan kunjungan", `<dl class="kv"><dt>Pelanggan</dt><dd>${esc(r.akad.pelanggan.nama)}</dd><dt>Tanggal</dt><dd>${tgl(r.tgl_realisasi)}</dd><dt>Teknisi</dt><dd>${esc(r.teknisi)}</dd><dt>Temuan</dt><dd>${esc(r.temuan || "-")}</dd><dt>Tindakan</dt><dd>${esc(r.tindakan || "-")}</dd><dt>Biaya</dt><dd>${rp(r.biaya)}</dd></dl>
        ${foto.length ? `<div class="row" style="margin-top:12px">${foto.map((u) => `<a href="${u}" target="_blank"><img src="${u}" style="width:120px;height:90px;object-fit:cover;border-radius:8px"></a>`).join("")}</div>` : ""}
        ${ttd ? `<p style="margin-top:12px"><b>Tanda tangan pelanggan</b><br><img src="${ttd}" style="max-height:100px"></p>` : ""}`);
    }));
  };
  await draw();
};

/* ---------- BENEFIT ---------- */
VIEWS.benefit = async () => {
  let per = bulanIni(), st = "belum";
  const draw = async () => {
    let x = q("kewajiban_benefit", "*, benefit(nama,deskripsi), akad(nomor, pelanggan(nama,nama_pic,no_wa))").order("batas_waktu");
    if (per) x = x.eq("periode", per); if (st) x = x.eq("status", st);
    const rows = cek(await x);
    $("#view").innerHTML = `<div class="toolbar"><input type="month" id="per" value="${per.slice(0, 7)}"><button class="btn sm" id="semua">Semua bulan</button>
      <select id="st"><option value="">Semua status</option>${[["belum", "Belum dipenuhi"], ["dipenuhi", "Dipenuhi"], ["batal", "Batal"]].map(([v, l]) => `<option value="${v}" ${v === st ? "selected" : ""}>${l}</option>`).join("")}</select></div>
    <p class="muted" style="margin:0">Benefit adalah kewajiban MFlash ke pelanggan sesuai akad. Setiap benefit harus dicatat saat dipenuhi agar tidak ada yang terlewat.</p>
    <div class="tbl-wrap">${rows.length ? `<table><thead><tr><th>Benefit</th><th>Pelanggan</th>${isAdmin() ? "<th>Cabang</th>" : ""}<th>Batas waktu</th><th>Status</th><th></th></tr></thead><tbody>
    ${rows.map((r, i) => { const h = Math.round((new Date(r.batas_waktu) - new Date(today())) / 864e5); return `<tr><td><b>${esc(r.benefit?.nama)}</b><small>${esc(r.benefit?.deskripsi || "")}</small></td><td>${esc(r.akad?.pelanggan?.nama)}<small>${esc(r.akad?.nomor)}</small></td>${isAdmin() ? `<td>${esc(cabangNama(r.cabang_id))}</td>` : ""}<td>${tgl(r.batas_waktu)}${r.status === "belum" && h <= 7 ? "<br>" + hariBadge(h) : ""}</td><td>${stBadge(r.status)}${r.tgl_dipenuhi ? `<small>${tgl(r.tgl_dipenuhi)}</small>` : ""}</td>
      <td class="act">${r.status === "belum" ? `<button class="btn sm wa" data-wa="${i}">WA</button> <button class="btn sm primary" data-ok="${i}">Tandai dipenuhi</button>` : ""}${btnHapus("kewajiban_benefit", r.id, "benefit " + (r.benefit?.nama || "") + " (" + (r.akad?.pelanggan?.nama || "") + ")")}</td></tr>`; }).join("")}
    </tbody></table>` : `<div class="empty">Tidak ada kewajiban benefit.</div>`}</div>`;
    $("#per").onchange = (e) => { per = e.target.value ? e.target.value + "-01" : ""; draw(); };
    $("#semua").onclick = () => { per = ""; draw(); };
    $("#st").onchange = (e) => { st = e.target.value; draw(); };
    pasangHapus(draw);
    $$("[data-wa]").forEach((b) => (b.onclick = () => { const r = rows[+b.dataset.wa]; kirimWA("benefit", { ref_id: r.id, benefit: r.benefit.nama, pelanggan: r.akad.pelanggan.nama, nama_pic: r.akad.pelanggan.nama_pic, no_wa: r.akad.pelanggan.no_wa, nomor_akad: r.akad.nomor, tanggal: r.batas_waktu, cabang: cabangNama(r.cabang_id), sisa_hari: Math.round((new Date(r.batas_waktu) - new Date(today())) / 864e5) }); }));
    $$("[data-ok]").forEach((b) => (b.onclick = () => {
      const r = rows[+b.dataset.ok];
      modal("Benefit dipenuhi", `<p><b>${esc(r.benefit.nama)}</b> — ${esc(r.akad.pelanggan.nama)}</p><form class="form" id="f">
        <label>Tanggal<input type="date" name="tgl_dipenuhi" value="${today()}" required></label>
        <label>Biaya (Rp)<input type="number" name="biaya" min="0" step="1000" value="0"></label>
        <label class="full">Catatan<textarea name="catatan" rows="2"></textarea></label>
        <label class="full">Bukti (foto/PDF, opsional)<input type="file" name="bukti" accept="image/*,application/pdf"></label>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan</button></div></form>`, (el) => {
        $("#f", el).onsubmit = async (e) => {
          e.preventDefault(); const f = e.target; const file = f.bukti.files[0];
          const upd = { status: "dipenuhi", tgl_dipenuhi: f.tgl_dipenuhi.value, biaya: +f.biaya.value || 0, catatan: f.catatan.value || null };
          if (file) upd.bukti_url = await upload(`${r.cabang_id}/benefit/${r.id}/${Date.now()}_${file.name}`, file, file.type);
          cek(await sb.from("kewajiban_benefit").update(upd).eq("id", r.id)); tutupModal(); toast("Benefit tercatat"); hitungPengingat(); draw();
        };
      });
    }));
  };
  await draw();
};

/* ---------- PENGATURAN (Super Admin) ---------- */
/* ---------- MFlash CARE (tarikan harian rincian faktur Data Hub, 03.15 WIB) ---------- */
const skemaBadge = (s) => s === "Z SERIES" ? '<span class="badge" style="background:#13285C;color:#fff">Service Z Series</span>'
  : s === "CARE SERVICE" ? '<span class="badge" style="background:#F7891A;color:#fff">CARE Service</span>'
  : '<span class="badge" style="background:#E8EEF8;color:#13285C">Penjualan</span>';
const BENEFIT_LBL = { "HYDROGEL": "Pergantian hydrogel", "MOUSE WIRELESS": "Mouse wireless", "KABEL DATA TYPE C": "Kabel data Type C", "AKSESORIS": "Aksesoris (harga di bawah Jasa QC)" };
const aturanBadge = (r) => r.aturan === "BARU" ? '<span class="badge" style="background:#FFF4E8;color:#C9660A;border:1px solid #F7891A">Baru</span>' : '<span class="badge b-mute">Lama</span>';
const KUOTA_KLAIM = (r) => !r ? null : r.skema === "Z SERIES" ? 1 : r.skema === "CARE SERVICE" ? (r.perangkat === "HP" ? 3 : 1) : (r.perangkat === "HP" ? 5 : 1);
const lblKlaim = (m) => m.klaim_ke ? `Klaim ke-${m.klaim_ke}` : "Klaim";
async function detailCare(r, kembali) {
  const [{ data: rinci }, { data: mc }] = await Promise.all([
    sb.from("mflash_care_baris").select("*").eq("cabang", r.cabang).eq("no_faktur", r.no_faktur).order("baris"),
    sb.from("mflash_care_mc").select("*").eq("ref_faktur", r.no_faktur).order("tgl").order("no_faktur").order("baris"),
  ]);
  const v = (x, f) => (x === null || x === undefined || x === "" ? "–" : f ? f(x) : esc(x));
  const hariIni = today();
  const sisa = (d) => (d ? Math.round((new Date(d) - new Date(hariIni)) / 86400000) : null);
  const status = (d) => { const s = sisa(d); if (s === null) return "–"; if (s < 0) return '<span class="badge b-mute">Berakhir</span>'; if (s <= 30) return `<span class="badge b-warn">${s} hari lagi</span>`; return '<span class="badge b-good">Aktif</span>'; };
  const sn = r.sn_valid === false ? `<span style="color:#C62828;font-weight:700">${r.sn_imei ? esc(r.sn_imei) : "(kosong)"}</span><small style="color:#C62828">${esc(r.sn_catatan || "")}</small>` : v(r.sn_imei);
  const kv = (rows) => `<table class="kvt">${rows.map(([k, x]) => `<tr><th>${k}</th><td>${x}</td></tr>`).join("")}</table>`;
  const kuota = r.skema === "Z SERIES" ? "Sparepart & jasa: 1x klaim / 1 tahun"
    : r.skema === "CARE SERVICE" && r.aturan === "BARU" ? (r.perangkat === "HP" ? "Sparepart & jasa digabung: maks 3x klaim (3 nota) / 5 tahun" : "Sparepart & jasa digabung: maks 1x klaim (1 nota) / 1 tahun")
    : r.skema === "CARE SERVICE" ? (r.perangkat === "HP" ? "Jasa servis: maks 3x klaim (3 nota) / 5 tahun · sparepart ditanggung selama garansi" : "Jasa servis: maks 1x klaim (1 nota) / 1 tahun · sparepart ditanggung selama garansi")
    : (r.perangkat === "HP" ? "Jasa servis: maks 5x klaim / 5 tahun · sparepart 1x klaim / 1 tahun" : "Jasa servis: maks 1x klaim / 1 tahun · sparepart 1x klaim / 1 tahun");
  const tierSvc = (qc) => qc < 10000 ? "Jasa QC di bawah Rp 10.000: tanpa benefit barang" : qc <= 50000 ? "Jasa QC Rp 10.000–50.000: laptop mouse pad / HP aksesoris (modal maks. Rp 5.000)" : "Jasa QC di atas Rp 50.000: kabel Luna Type C (modal Rp 8.300)";
  const benBaru = () => {
    const ok = !!r.benefit_barang;
    const jud = r.skema === "CARE SERVICE" ? tierSvc(Number(r.jasa_qc_awal || 0)) : (BENEFIT_LBL[r.benefit_jenis] || r.benefit_jenis || "Tanpa benefit barang");
    return `<div style="padding:14px 16px;border-radius:12px;border:1px solid ${!r.benefit_jenis ? "var(--line)" : ok && !r.benefit_catatan ? "#2E7D32" : "#E65100"};background:${!r.benefit_jenis ? "var(--surface)" : ok && !r.benefit_catatan ? "#EDF7EE" : "#FFF3E0"}">
      <div style="margin-bottom:6px">${aturanBadge(r)} <small class="muted">benefit digabung di faktur utama</small></div>
      <div style="font-weight:700;font-size:16px">${esc(jud)}</div>
      ${kv([["Jasa QC awal", rp(r.jasa_qc_awal || 0)], ["Barang benefit di faktur", ok ? esc(r.benefit_barang) : "–"], ["Harga modal barang", ok ? rp(r.benefit_modal || 0) : "–"], ["Jasa QC setelah dikurangi", rp(r.harga_jasa_qc || 0)], ["Status", !r.benefit_jenis ? (ok ? '<span class="badge b-warn">Tidak berhak benefit</span>' : "–") : ok ? '<span class="badge b-good">Sudah diberikan</span>' : '<span class="badge b-warn">Belum ada barang benefit di faktur</span>']])}
      ${r.benefit_catatan ? `<div style="color:#C62828;font-weight:600;margin-top:6px">⚠ ${esc(r.benefit_catatan)}</div>` : ""}
      <small>Barang benefit diinput di faktur utama sesuai nama barangnya sebesar harga modal; Jasa QC dikurangi sebesar harga modal tersebut (kalkulator ARM).</small></div>`;
  };
  const ben = r.aturan === "BARU" ? benBaru() : !r.benefit_jenis ? '<p class="muted">Skema ini tidak memiliki benefit barang.</p>'
    : `<div style="padding:14px 16px;border-radius:12px;border:1px solid ${r.benefit_diambil ? "#2E7D32" : "#E65100"};background:${r.benefit_diambil ? "#EDF7EE" : "#FFF3E0"}">
        <div style="font-weight:700;font-size:16px">${BENEFIT_LBL[r.benefit_jenis] || esc(r.benefit_jenis)}${r.benefit_jenis === "HYDROGEL" && (r.skema === "Z SERIES" || /Z\s*(FOLD|FLIP)/i.test(r.nama_produk || "")) ? " layar depan" : ""}</div>
        <div style="margin-top:4px">${r.benefit_diambil ? `<span class="badge b-good">Sudah diambil</span> · faktur <b>${esc(r.benefit_faktur)}</b> · ${tgl(r.benefit_tgl)} · ${esc(r.benefit_cabang)}` : `<span class="badge b-warn">Belum diambil</span> · belum ada faktur MC-MF dengan produk ${BENEFIT_LBL[r.benefit_jenis] ? BENEFIT_LBL[r.benefit_jenis].toLowerCase() : ""} untuk nomor faktur ini`}</div>
        ${r.benefit_catatan ? `<div style="color:#C62828;font-weight:600;margin-top:6px">⚠ ${esc(r.benefit_catatan)}</div>` : ""}
        <div style="margin-bottom:6px">${aturanBadge(r)} <small class="muted">benefit di faktur terpisah MC-MF</small></div><small>Sah bila faktur bernomor MC-…${esc(r.no_faktur)}, uang masuk melalui MFlash CARE, dan memuat produk benefit. CARE Service: 1 pcs aksesoris dengan harga di bawah nilai Jasa QC faktur ini${r.skema === "CARE SERVICE" ? ` (di bawah ${rp(r.harga_jasa_qc || 0)})` : ""}. Faktur klaim memakai MC1-MF, MC2-MF, dst. sesuai urutan klaim.</small></div>`;
  const mcGrup = {};
  (mc || []).forEach((m) => { (mcGrup[m.cabang + "|" + m.no_faktur] ||= []).push(m); });
  const riw = Object.keys(mcGrup).length ? Object.values(mcGrup).map((g) => `<div style="margin-bottom:12px"><b>${esc(g[0].no_faktur)}</b> · ${tgl(g[0].tgl)} · ${esc(g[0].cabang)} · uang masuk: ${g.every(sahMCg) ? (g[0].uang_masuk ? esc(g[0].uang_masuk) : "(tidak terkirim dari Data Hub – dianggap MFlash CARE sementara)") : `<span style="color:#C62828;font-weight:700">${g[0].uang_masuk ? esc(g[0].uang_masuk) : "(kosong)"} – tidak dihitung: ${esc([...new Set(g.flatMap(alasanMC))].join("; "))}</span>`}
      <table><thead><tr><th>Produk</th><th>Jenis</th><th class="num">Qty</th><th class="num">Nilai</th></tr></thead><tbody>${g.map((m) => `<tr><td>${esc(m.nama)}</td><td>${esc(m.jenis === "KLAIM" ? lblKlaim(m) : BENEFIT_LBL[m.jenis] || m.jenis)}</td><td class="num">${v(m.qty)}</td><td class="num">${v(m.nilai, rp)}</td></tr>`).join("")}</tbody></table></div>`).join("")
    : '<p class="muted">Belum ada faktur MC-MF (klaim / benefit) untuk faktur ini.</p>';
  const tabs = {
    info: kv([["Cabang", esc(r.cabang)], ["No. faktur", `<b>${esc(r.no_faktur)}</b>`], ["Tanggal faktur", tgl(r.tgl)], ["Nama pelanggan", v(r.nama_pelanggan)], ["Kategori penjualan", esc(r.kategori)], ["Skema", skemaBadge(r.skema)], ["Perangkat", v(r.perangkat)], ["Kondisi unit", v(r.kondisi_unit)], ["Nama produk", v(r.nama_produk)], ["SN / IMEI", sn], ["Harga produk", v(r.harga_produk, rp)], ["Harga Jasa QC", v(r.harga_jasa_qc, rp)], ["Total faktur", v(r.total_faktur, rp)]]),
    rinci: (rinci || []).length ? `<table><thead><tr><th>#</th><th>Nama barang</th><th>SN / IMEI</th><th class="num">Qty</th><th class="num">@Harga</th><th class="num">Total</th></tr></thead><tbody>${rinci.map((b) => `<tr><td>${b.baris}</td><td>${esc(b.nama)}${/^JASA QC/i.test(b.nama || "") ? ' <span class="badge b-brand">CARE</span>' : ""}</td><td>${v(b.sn)}</td><td class="num">${v(b.qty)}</td><td class="num">${v(b.harga, rp)}</td><td class="num">${v(b.nilai, rp)}</td></tr>`).join("")}</tbody></table>` : '<p class="muted">Rincian barang belum tersedia, tekan "Tarik sekarang".</p>',
    proteksi: kv([["Mulai berlaku", tgl(r.tgl)], ["Proteksi berakhir", `${v(r.garansi_sd, tgl)} ${status(r.garansi_sd)}`], ["Jasa servis gratis s/d", `${v(r.jasa_sd, tgl)} ${status(r.jasa_sd)}`], ["Kuota klaim", kuota], ["Lokasi klaim", r.skema === "CARE SERVICE" && r.aturan === "BARU" ? `Wajib di cabang ${esc(r.cabang)} oleh teknisi yang mengerjakan servis pertama kali` : r.skema === "Z SERIES" ? "Teknisi Z Series yang ditunjuk" : "Seluruh cabang MFlash"]]),
    benefit: ben,
    mc: riw,
  };
  const label = { info: "Info faktur", rinci: "Rincian barang", proteksi: "Masa proteksi", benefit: "Benefit", mc: "Klaim & benefit (MC-MF)" };
  modal(`Faktur ${r.no_faktur}`, `${kembali ? '<button class="btn" id="dBack" style="margin-bottom:10px">‹ Kembali ke daftar klaim &amp; benefit</button>' : ""}<div class="tabs" id="dTabs">${Object.keys(label).map((k, i) => `<button data-t="${k}" class="${i ? "" : "on"}">${label[k]}${k === "benefit" && r.benefit_jenis ? (r.benefit_diambil && !r.benefit_catatan ? " ✓" : " •") : ""}</button>`).join("")}</div><div id="dBody" style="padding-top:14px">${tabs.info}</div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "860px";
    if (kembali) $("#dBack").onclick = kembali;
    $$("#dTabs button").forEach((b) => (b.onclick = () => { $$("#dTabs button").forEach((x) => x.classList.toggle("on", x === b)); $("#dBody").innerHTML = tabs[b.dataset.t]; }));
  });
}

// rekonsiliasi: faktur MC & faktur utama yang tidak sesuai juklak (tetap dihitung di saldo)
function unduhRekon(rekMC, rekUtama, semuaQC, jenisCatatan, rekCab) {
  const asal = {}; semuaQC.forEach((r) => { (asal[String(r.no_faktur).trim().toUpperCase()] ||= []).push(r); });
  const sh = [];
  if (rekCab) sh.push({ nama: "Per Cabang", kolom: ["CABANG", "FAKTUR MC TIDAK SESUAI", "NILAI FAKTUR MC", "FAKTUR UTAMA BENEFIT TIDAK SESUAI", "ALASAN"], baris: rekCab.map((x) => [x.cabang, x.n, x.nilai, x.u, [...x.al].join("; ")]) });
  sh.push({ nama: "Faktur MC", kolom: ["CABANG", "NO FAKTUR MC", "TANGGAL", "JENIS", "NAMA PRODUK", "QTY", "NILAI", "UANG MASUK", "ATAS FAKTUR", "CABANG FAKTUR ASAL", "JASA QC FAKTUR ASAL", "ALASAN"],
    baris: rekMC.map((m) => { const c = asal[String(m.ref_faktur || "").trim().toUpperCase()] || []; const a = c.find((r) => r.cabang === m.cabang) || c[0]; return [m.cabang, m.no_faktur, m.tgl, m.jenis === "KLAIM" ? "Klaim" : BENEFIT_LBL[m.jenis] || m.jenis, m.nama, Number(m.qty || 0), Number(m.nilai || 0), m.uang_masuk || "(kosong)", m.ref_faktur, a ? a.cabang : "TIDAK DITEMUKAN", a ? Number(a.harga_jasa_qc || 0) : "", alasanMC(m).join("; ")]; }) });
  sh.push({ nama: "Faktur Utama", kolom: ["CABANG", "NO FAKTUR", "TANGGAL", "NAMA PELANGGAN", "SKEMA", "ATURAN", "JASA QC DI FAKTUR", "JASA QC AWAL", "BARANG BENEFIT", "MODAL BENEFIT", "FAKTUR BENEFIT", "JENIS MASALAH", "CATATAN"],
    baris: rekUtama.map((r) => [r.cabang, r.no_faktur, r.tgl, r.nama_pelanggan, r.skema, r.aturan === "BARU" ? "Baru" : "Lama", Number(r.harga_jasa_qc || 0), r.jasa_qc_awal != null ? Number(r.jasa_qc_awal) : "", r.benefit_barang || "", r.benefit_modal != null ? Number(r.benefit_modal) : "", r.benefit_faktur || "", jenisCatatan(r.benefit_catatan), r.benefit_catatan]) });
  unduhExcel("MFlash_CARE_Rekonsiliasi.xlsx", sh);
}
function rekonsiliasi(rekMC, rekUtama, semuaQC, judul, jenisCatatan) {
  const nMC = new Set(rekMC.map((m) => m.cabang + "|" + m.no_faktur)).size;
  let tab = rekUtama.length ? "utama" : "mc";
  const gambar = () => {
    if (tab === "mc") {
      const g = {}; rekMC.forEach((m) => { (g[m.cabang + "|" + m.no_faktur] ||= []).push(m); });
      const G = Object.values(g);
      const asal = {}; semuaQC.forEach((r) => { (asal[String(r.no_faktur).trim().toUpperCase()] ||= []).push(r); });
      $("#rkBody").innerHTML = !G.length ? '<p class="muted">Tidak ada.</p>' : `<p class="muted" style="margin:0 0 8px">${G.length} faktur MC (tetap dihitung di saldo). Klik baris untuk membuka faktur asal.</p>
      <div class="tbl-wrap" style="max-height:60vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>Cabang</th><th>No. faktur MC</th><th>Tgl</th><th>Jenis</th><th>Produk</th><th class="num">Nilai</th><th>Uang masuk</th><th>Atas faktur</th><th>Alasan</th></tr></thead><tbody>
      ${G.map((x, i) => { const m = x[0]; const c = asal[String(m.ref_faktur || "").trim().toUpperCase()] || []; const a = c.find((r) => r.cabang === m.cabang) || c[0];
        return `<tr data-i="${i}" style="${a ? "cursor:pointer" : ""}"><td>${esc(m.cabang)}</td><td><b>${esc(m.no_faktur)}</b></td><td>${tgl(m.tgl)}</td><td>${m.jenis === "KLAIM" ? "Klaim" : esc(BENEFIT_LBL[m.jenis] || m.jenis)}</td><td>${x.map((b) => esc(b.nama)).join("<br>")}</td><td class="num">${rp(x.reduce((t, b) => t + Number(b.nilai || 0), 0))}</td><td>${esc(m.uang_masuk || "(kosong)")}</td><td>${a ? `<b style="color:var(--brand)">${esc(m.ref_faktur)}</b>` : `<span style="color:#C62828">${esc(m.ref_faktur || "–")} (tidak ditemukan)</span>`}</td><td>${[...new Set(x.flatMap(alasanMC))].map((t) => `<small style="color:#C62828;font-weight:600">⚠ ${esc(t)}</small>`).join("")}</td></tr>`; }).join("")}
      </tbody></table></div>`;
      $$("#rkBody tbody tr").forEach((tr) => (tr.onclick = async () => {
        const m = G[+tr.dataset.i][0]; const ref = String(m.ref_faktur || "").trim(); if (!ref) return;
        const { data } = await sb.from("mflash_care").select("*").ilike("no_faktur", ref);
        if (data && data.length) detailCare(data.find((r) => r.cabang === m.cabang) || data[0], () => rekonsiliasi(rekMC, rekUtama, semuaQC, judul, jenisCatatan));
      }));
      return;
    }
    $("#rkBody").innerHTML = !rekUtama.length ? '<p class="muted">Tidak ada.</p>' : `<p class="muted" style="margin:0 0 8px">${rekUtama.length} faktur utama dengan benefit tidak sesuai tier / ketentuan. Klik baris untuk membuka faktur.</p>
      <div class="tbl-wrap" style="max-height:60vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>#</th><th>Cabang</th><th>No. faktur</th><th>Tgl</th><th>Aturan</th><th class="num">Jasa QC awal</th><th>Barang benefit</th><th class="num">Modal</th><th>Masalah</th></tr></thead><tbody>
      ${rekUtama.map((r, i) => `<tr data-i="${i}" style="cursor:pointer"><td>${i + 1}</td><td>${esc(r.cabang)}</td><td><b style="color:var(--brand)">${esc(r.no_faktur)}</b></td><td>${tgl(r.tgl)}</td><td>${aturanBadge(r)}</td><td class="num">${rp(r.aturan === "BARU" ? r.jasa_qc_awal : r.harga_jasa_qc)}</td><td>${esc(r.benefit_barang || r.benefit_faktur || "–")}</td><td class="num">${r.benefit_modal != null ? rp(r.benefit_modal) : "–"}</td><td><small style="color:#C62828;font-weight:600">⚠ ${esc(jenisCatatan(r.benefit_catatan))}</small></td></tr>`).join("")}
      </tbody></table></div>`;
    $$("#rkBody tbody tr").forEach((tr) => (tr.onclick = async () => {
      const r = rekUtama[+tr.dataset.i];
      const { data } = await sb.from("mflash_care").select("*").eq("cabang", r.cabang).eq("no_faktur", r.no_faktur).limit(1);
      if (data && data[0]) detailCare(data[0], () => rekonsiliasi(rekMC, rekUtama, semuaQC, judul, jenisCatatan));
    }));
  };
  modal(judul, `<div style="display:flex;align-items:flex-end;gap:10px"><div class="tabs" id="rkTabs" style="flex:1"><button data-t="utama" class="${tab === "utama" ? "on" : ""}">Benefit tidak sesuai (${rekUtama.length})</button><button data-t="mc" class="${tab === "mc" ? "on" : ""}">Faktur MC tidak sesuai (${nMC})</button></div><button class="btn" id="rkXls">Unduh Excel</button></div><div id="rkBody" style="padding-top:14px"></div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "1100px";
    $("#rkXls").onclick = () => unduhRekon(rekMC, rekUtama, semuaQC, jenisCatatan);
    $$("#rkTabs button").forEach((b) => (b.onclick = () => { tab = b.dataset.t; $$("#rkTabs button").forEach((x) => x.classList.toggle("on", x === b)); gambar(); }));
    gambar();
  });
}

// rincian kartu dashboard: daftar faktur, bisa dicari, diurutkan, diklik dan diunduh Excel
function daftarRekap(judul, rows, kolNilai) {
  const st = { cari: "", urut: "nilai" };
  const nilai = (r) => Number(r[kolNilai] || 0);
  const lbl = kolNilai === "total_faktur" ? "Total faktur" : kolNilai === "benefit_modal" ? "Modal benefit" : "Jasa QC";
  const tampil = () => {
    const k = st.cari.trim().toUpperCase();
    let L = k ? rows.filter((r) => [r.cabang, r.no_faktur, r.nama_pelanggan, r.kategori].some((v) => String(v || "").toUpperCase().includes(k))) : rows.slice();
    L.sort(st.urut === "nilai" ? (a, b) => nilai(b) - nilai(a) : st.urut === "tgl" ? (a, b) => String(b.tgl).localeCompare(String(a.tgl)) : (a, b) => String(a.cabang).localeCompare(String(b.cabang)) || String(a.no_faktur).localeCompare(String(b.no_faktur)));
    return L;
  };
  const gambar = () => {
    const L = tampil();
    $("#rkBody").innerHTML = `<p class="muted" style="margin:0 0 8px">${L.length} faktur · total ${lbl} <b>${rp(L.reduce((a, r) => a + nilai(r), 0))}</b>. Klik baris untuk membuka rincian faktur.</p>
    <div class="tbl-wrap" style="max-height:60vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>#</th><th>Cabang</th><th>No. faktur</th><th>Tgl</th><th>Nama pelanggan</th><th>Skema</th>${kolNilai === "benefit_modal" ? "<th>Barang benefit</th><th class=\"num\">Modal</th>" : ""}<th class="num">Jasa QC</th><th class="num">Total faktur</th></tr></thead><tbody>
    ${L.map((r, i) => `<tr data-i="${i}" style="cursor:pointer"><td>${i + 1}</td><td>${esc(r.cabang)}</td><td><b style="color:var(--brand)">${esc(r.no_faktur)}</b></td><td>${tgl(r.tgl)}</td><td>${esc(r.nama_pelanggan || "–")}</td><td>${skemaBadge(r.skema)}</td>${kolNilai === "benefit_modal" ? `<td>${esc(r.benefit_barang || "–")}${r.benefit_catatan ? `<small style="color:#C62828">⚠ ${esc(r.benefit_catatan)}</small>` : ""}</td><td class="num">${rp(r.benefit_modal || 0)}</td>` : ""}<td class="num">${rp(r.harga_jasa_qc || 0)}</td><td class="num">${rp(r.total_faktur || 0)}</td></tr>`).join("")}
    </tbody></table></div>`;
    $$("#rkBody tbody tr").forEach((tr) => (tr.onclick = async () => {
      const r = L[+tr.dataset.i];
      const { data } = await sb.from("mflash_care").select("*").eq("cabang", r.cabang).eq("no_faktur", r.no_faktur).limit(1);
      if (data && data[0]) detailCare(data[0], () => daftarRekap(judul, rows, kolNilai));
    }));
  };
  modal(judul, `<div class="toolbar" style="margin-bottom:10px"><input type="search" id="rkCari" placeholder="Cari cabang, faktur, pelanggan…" style="flex:1">
    <select id="rkUrut"><option value="nilai">Urut: ${lbl} terbesar</option><option value="tgl">Urut: tanggal terbaru</option><option value="cabang">Urut: cabang</option></select>
    <button class="btn" id="rkXls">Unduh Excel</button></div><div id="rkBody"></div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "1100px";
    $("#rkCari").oninput = (e) => { st.cari = e.target.value; gambar(); };
    $("#rkUrut").onchange = (e) => { st.urut = e.target.value; gambar(); };
    $("#rkXls").onclick = () => unduhExcel(`${judul.replace(/[^\w\s-]/g, "").trim().replace(/\s+/g, "_")}.xlsx`, [{ nama: "Rincian", kolom: ["CABANG", "NO FAKTUR", "TANGGAL", "NAMA PELANGGAN", "KATEGORI", "SKEMA", "JASA QC", "TOTAL FAKTUR"], baris: tampil().map((r) => [r.cabang, r.no_faktur, r.tgl, r.nama_pelanggan, r.kategori, r.skema, Number(r.harga_jasa_qc || 0), Number(r.total_faktur || 0)]) }]);
    gambar();
  });
}

// daftar faktur MC-MF (klaim / benefit) beserta faktur asal dan Jasa QC-nya
// faktur MC yang tidak dihitung: alasan per faktur
// KLAIM sah: wajib bernomor urut MC1-MF / MC2-MF / MC3-MF … DAN uang masuk MFlash CARE (SEMENTARA: kosong di hub dianggap sah)
// BENEFIT sah: nomor MC-MF ATAU uang masuk melalui MFlash CARE
const umCare = (m) => /mflash\s*care/i.test(m.uang_masuk || "");
const sahMCg = (m) => m.jenis === "KLAIM"
  ? /^MC\d+[\s.\-]/i.test(m.no_faktur || "") && (!m.uang_masuk || umCare(m))
  : /^MC[\s.\-]/i.test(m.no_faktur || "") || umCare(m);
const alasanMC = (m) => {
  const a = [];
  if (m.jenis === "KLAIM") {
    if (!/^MC\d+[\s.\-]/i.test(m.no_faktur || "")) a.push("Faktur klaim wajib bernomor urut MC1-MF, MC2-MF, MC3-MF (sesuai juklak)");
    if (m.uang_masuk && !umCare(m)) a.push(`Uang masuk "${m.uang_masuk}" (klaim harus melalui MFlash CARE)`);
  } else if (!/^MC[\s.\-]/i.test(m.no_faktur || "") && !umCare(m)) a.push(`Faktur benefit harus bernomor MC-MF atau uang masuk melalui MFlash CARE${m.uang_masuk ? ` (tercatat: ${m.uang_masuk})` : ""}`);
  if (/^MC\d*[\s.\-]/i.test(m.no_faktur || "") && !/^MC\d*-MF[\s.\-]/i.test(m.no_faktur || "")) a.push("Penulisan nomor salah (harus MC-MF / MC1-MF, bukan MC.MF / MC MF / MC-FP)");
  return a;
};
function daftarMC(awal, mcSah, mcSalah, semuaQC, judul) {
  const asal = {};
  semuaQC.forEach((r) => { (asal[String(r.no_faktur).trim().toUpperCase()] ||= []).push(r); });
  const grup = (rows) => {
    const g = {};
    rows.forEach((m) => { (g[m.cabang + "|" + m.no_faktur] ||= []).push(m); });
    return Object.values(g);
  };
  const tabel = (rows, kosong) => {
    const G = grup(rows);
    if (!G.length) return `<p class="muted">${kosong}</p>`;
    const total = rows.reduce((a, m) => a + Number(m.nilai || 0), 0);
    return `<p class="muted" style="margin:0 0 8px">${G.length} faktur · total ${rp(total)}. Klik baris yang faktur asalnya ditemukan untuk membuka faktur asal.</p>
    <div class="tbl-wrap"><table class="mc-tbl"><thead><tr><th>Cabang klaim</th><th>No. faktur MC-MF</th><th>Tgl</th><th>Jenis</th><th>Produk</th><th class="num">Nilai</th><th>Atas faktur</th><th>Jasa QC faktur asal</th></tr></thead><tbody>${G.map((g, ix) => {
      const m = g[0];
      const ref = String(m.ref_faktur || "").trim().toUpperCase();
      const cocok = asal[ref] || [];
      const a = cocok.find((r) => r.cabang === m.cabang) || cocok[0];
      const nilai = g.reduce((x, b) => x + Number(b.nilai || 0), 0);
      const kuota = KUOTA_KLAIM(a);
      const jenis = m.jenis !== "KLAIM" ? esc(BENEFIT_LBL[m.jenis] || m.jenis)
        : !m.klaim_ke ? `Klaim<small style="color:#C62828">tanpa nomor urut (harus MC1-MF, MC2-MF, …)</small>`
        : kuota && m.klaim_ke > kuota ? `<span style="color:#C62828;font-weight:700">Klaim ke-${m.klaim_ke}</span><small style="color:#C62828">melebihi kuota ${kuota}x</small>`
        : `Klaim ke-${m.klaim_ke}${kuota ? `<small>dari kuota ${kuota}x</small>` : ""}`;
      const lebih = m.jenis !== "KLAIM" && a && a.skema === "CARE SERVICE" && a.aturan !== "BARU" && nilai >= Number(a.harga_jasa_qc || 0);
      const salahCab = m.jenis === "KLAIM" && a && a.skema === "CARE SERVICE" && a.aturan === "BARU" && a.cabang !== m.cabang;
      const qc = a ? `<span class="badge b-good">Ada</span> ${rp(a.harga_jasa_qc)}<small>${esc(a.cabang)} · ${tgl(a.tgl)}${a.nama_pelanggan ? " · " + esc(a.nama_pelanggan) : ""}</small>`
        : `<span style="color:#C62828;font-weight:700">Tidak ada</span><small style="color:#C62828">faktur asal tidak ditemukan / tidak memuat Jasa QC</small>`;
      return `<tr data-g="${ix}" style="${a ? "cursor:pointer" : ""}">
        <td>${salahCab ? `<span style="color:#C62828;font-weight:700">${esc(m.cabang)}</span><small style="color:#C62828">klaim CARE Service wajib di cabang servis awal (${esc(a.cabang)})</small>` : esc(m.cabang)}</td><td><b>${esc(m.no_faktur)}</b>${!sahMCg(m) ? alasanMC(m).map((x) => `<small style="color:#C62828;font-weight:600">⚠ ${esc(x)}</small>`).join("") : m.uang_masuk ? `<small>uang masuk: ${esc(m.uang_masuk)}</small>` : ""}</td><td>${tgl(m.tgl)}</td><td>${jenis}</td>
        <td>${g.map((b) => esc(b.nama)).join("<br>")}</td>
        <td class="num">${lebih ? `<span style="color:#C62828;font-weight:700" title="Nilai benefit harus di bawah Jasa QC">${rp(nilai)}</span><small style="color:#C62828">tidak di bawah Jasa QC</small>` : rp(nilai)}</td><td>${a ? `<b style="color:var(--brand)">${esc(m.ref_faktur)}</b>` : esc(m.ref_faktur || "–")}</td><td>${qc}</td></tr>`;
    }).join("")}</tbody></table></div>`;
  };
  const isi = {
    klaim: () => tabel(mcSah.filter((m) => m.jenis === "KLAIM"), "Belum ada faktur klaim MC-MF."),
    benefit: () => tabel(mcSah.filter((m) => m.jenis !== "KLAIM"), "Belum ada faktur benefit MC-MF."),
    salah: () => tabel(mcSalah, "Tidak ada faktur yang tidak sesuai juklak."),
  };
  const label = { klaim: "Klaim", benefit: "Benefit", salah: `Tidak sesuai juklak (${grup(mcSalah).length})` };
  const barisTab = (t) => t === "klaim" ? mcSah.filter((m) => m.jenis === "KLAIM") : t === "benefit" ? mcSah.filter((m) => m.jenis !== "KLAIM") : mcSalah;
  let tabAktif = awal;
  const unduh = () => {
    const nm = { klaim: "Klaim", benefit: "Benefit", salah: "Tidak_Dihitung" }[tabAktif];
    unduhExcel(`MFlash_CARE_MC_${nm}.xlsx`, [{ nama: nm.replace("_", " "), kolom: ["CABANG", "NO FAKTUR MC", "TANGGAL", "JENIS", "KLAIM KE", "NAMA PRODUK", "QTY", "NILAI", "UANG MASUK", "ATAS FAKTUR", "CABANG FAKTUR ASAL", "JASA QC FAKTUR ASAL", "DIHITUNG", "ALASAN"],
      baris: barisTab(tabAktif).map((m) => { const c = asal[String(m.ref_faktur || "").trim().toUpperCase()] || []; const a = c.find((r) => r.cabang === m.cabang) || c[0]; return [m.cabang, m.no_faktur, m.tgl, m.jenis === "KLAIM" ? "Klaim" : BENEFIT_LBL[m.jenis] || m.jenis, m.klaim_ke || "", m.nama, Number(m.qty || 0), Number(m.nilai || 0), m.uang_masuk || "(kosong)", m.ref_faktur, a ? a.cabang : "TIDAK DITEMUKAN", a ? Number(a.harga_jasa_qc || 0) : "", sahMCg(m) ? "Ya" : "Tidak", alasanMC(m).join("; ")]; }) }]);
  };
  const pasang = (t) => {
    tabAktif = t;
    $("#mBody").innerHTML = isi[t]();
    const G = grup(t === "klaim" ? mcSah.filter((m) => m.jenis === "KLAIM") : t === "benefit" ? mcSah.filter((m) => m.jenis !== "KLAIM") : mcSalah);
    $$("#mBody .mc-tbl tbody tr").forEach((tr) => (tr.onclick = async () => {
      const m = G[+tr.dataset.g][0];
      const ref = String(m.ref_faktur || "").trim();
      if (!ref) return;
      const { data } = await sb.from("mflash_care").select("*").ilike("no_faktur", ref);
      if (!data || !data.length) return;
      detailCare(data.find((r) => r.cabang === m.cabang) || data[0], () => daftarMC(t, mcSah, mcSalah, semuaQC, judul));
    }));
  };
  modal(judul || "Faktur klaim & benefit MFlash CARE", `<div style="display:flex;align-items:flex-end;gap:10px"><div class="tabs" id="mTabs" style="flex:1">${Object.keys(label).map((k) => `<button data-t="${k}" class="${k === awal ? "on" : ""}">${label[k]}</button>`).join("")}</div><button class="btn" id="mXls">Unduh Excel</button></div><div id="mBody" style="padding-top:14px"></div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "1100px";
    $("#mXls").onclick = unduh;
    $$("#mTabs button").forEach((b) => (b.onclick = () => { $$("#mTabs button").forEach((x) => x.classList.toggle("on", x === b)); pasang(b.dataset.t); }));
    pasang(awal);
  });
}

VIEWS.care = async () => {
  const st = { dari: bulanIni(), sampai: today(), cari: "", aturan: "semua", awal: true, info: "" };
  const isi = (v, f) => (v === null || v === undefined || v === "" ? "–" : f ? f(v) : esc(v));
  const hariIni = today();
  const sisa = (d) => d ? Math.round((new Date(d) - new Date(hariIni)) / 86400000) : null;
  const statusGaransi = (r) => {
    const s = sisa(r.jasa_sd || r.garansi_sd);
    if (s === null) return "";
    if (s < 0) return `<span class="badge b-mute">Berakhir</span>`;
    if (s <= 30) return `<span class="badge b-warn">${s} hari lagi</span>`;
    return `<span class="badge b-good">Aktif</span>`;
  };
  const kolomGaransi = (r) => {
    if (!r.garansi_sd) return "–";
    const beda = r.jasa_sd && r.jasa_sd !== r.garansi_sd;
    return `${tgl(r.garansi_sd)}${beda ? `<small>Jasa servis s/d ${tgl(r.jasa_sd)}</small>` : ""}<div>${statusGaransi(r)}</div>`;
  };
  const kolomSN = (r) => r.sn_valid === false
    ? `<span style="color:#C62828;font-weight:700" title="${esc(r.sn_catatan || "SN/IMEI salah")}">${r.sn_imei ? esc(r.sn_imei) : "(kosong)"}</span>`
    : isi(r.sn_imei);
  async function draw() {
    let rows = await ambilSemua(() => q("mflash_care").gte("tgl", st.dari).lte("tgl", st.sampai).order("tgl", { ascending: false }).order("no_faktur"));
    // awal bulan: data bulan berjalan belum masuk dari Data Hub → tampilkan bulan lalu dulu
    if (st.awal && !rows.length) {
      const d = new Date(bulanIni() + "T00:00:00Z"); d.setUTCDate(0);
      st.sampai = d.toISOString().slice(0, 10); st.dari = st.sampai.slice(0, 7) + "-01";
      st.info = `Data bulan ini belum masuk dari Data Hub, jadi yang ditampilkan bulan lalu (${tgl(st.dari)} – ${tgl(st.sampai)}). Ubah tanggal di bawah untuk melihat periode lain.`;
      rows = await ambilSemua(() => q("mflash_care").gte("tgl", st.dari).lte("tgl", st.sampai).order("tgl", { ascending: false }).order("no_faktur"));
    }
    st.awal = false;
    const k = st.cari.trim().toUpperCase();
    const listCari = k ? rows.filter((r) => [r.no_faktur, r.cabang, r.nama_pelanggan, r.nama_produk, r.sn_imei].some((v) => String(v || "").toUpperCase().includes(k))) : rows;
    const isBaru = (r) => r.aturan === "BARU";
    const list = st.aturan === "semua" ? listCari : listCari.filter((r) => (st.aturan === "baru") === isBaru(r));
    // ringkasan aturan lama vs baru (mengikuti filter tanggal & pencarian, tidak terpengaruh pilihan aturan)
    const ringkas = (L) => ({ n: L.length, qc: L.reduce((a, r) => a + Number(r.harga_jasa_qc || 0), 0), berhak: L.filter((r) => r.benefit_jenis).length, diambil: L.filter((r) => r.benefit_jenis && r.benefit_diambil).length, salah: L.filter((r) => r.benefit_catatan).length, modal: L.reduce((a, r) => a + (isBaru(r) ? Number(r.benefit_modal || 0) : 0), 0) });
    const rLama = ringkas(listCari.filter((r) => !isBaru(r))), rBaru = ringkas(listCari.filter(isBaru));
    const mulaiBaru = {};
    rows.filter(isBaru).forEach((r) => { if (!mulaiBaru[r.cabang] || r.tgl < mulaiBaru[r.cabang]) mulaiBaru[r.cabang] = r.tgl; });
    const sum = (f) => list.reduce((a, r) => a + Number(r[f] || 0), 0);
    const perSkema = (sk) => { const x = list.filter((r) => (r.skema || "PENJUALAN") === sk); return { n: x.length, qc: x.reduce((a, r) => a + Number(r.harga_jasa_qc || 0), 0) }; };
    const qcJual = perSkema("PENJUALAN"), qcZ = perSkema("Z SERIES"), qcSvc = perSkema("CARE SERVICE");
    // saldo kumulatif (sejak awal program, tidak terpengaruh filter tanggal)
    const [semuaQC, semuaMC] = await Promise.all([
      ambilSemua(() => q("mflash_care", "cabang,cabang_id,no_faktur,tgl,nama_pelanggan,kategori,skema,perangkat,harga_jasa_qc,total_faktur,aturan,benefit_barang,benefit_modal,jasa_qc_awal,benefit_catatan,benefit_faktur").order("tgl", { ascending: false }).order("no_faktur")),
      ambilSemua(() => sb.from("mflash_care_mc").select("*").order("tgl", { ascending: false }).order("no_faktur").order("baris")),
    ]);
    const milikSaya = new Set((semuaQC || []).map((r) => r.no_faktur));
    // klaim wajib MC1/MC2/MC3-MF + uang masuk MFlash CARE; benefit MC-MF atau uang masuk MFlash CARE
    // SEMENTARA: uang masuk kosong di Data Hub dianggap sah (hub belum mengirim pilihan MFLASH CARE)
    const sahMC = sahMCg;
    const mcSemua = (semuaMC || []).filter((m) => isAdmin() && !S.fc ? true : milikSaya.has(m.ref_faktur));
    const mcSalah = [...new Set(mcSemua.filter((m) => !sahMC(m)).map((m) => m.no_faktur))];
    // SALDO REAL: semua faktur klaim & benefit dihitung (termasuk yang tidak sesuai juklak → hanya ditandai untuk rekonsiliasi)
    const mcList = mcSemua;
    const danaMasuk = (semuaQC || []).reduce((a, r) => a + Number(r.harga_jasa_qc || 0), 0);
    const baruBen = (semuaQC || []).filter((r) => r.aturan === "BARU" && Number(r.benefit_modal || 0) > 0);
    const benefitBaru = baruBen.reduce((a, r) => a + Number(r.benefit_modal || 0), 0);
    const danaBruto = danaMasuk + benefitBaru; // Jasa QC sebelum dikurangi modal barang benefit (aturan baru)
    const klaim = mcList.filter((m) => m.jenis === "KLAIM").reduce((a, m) => a + Number(m.nilai || 0), 0);
    const benefit = mcList.filter((m) => m.jenis !== "KLAIM").reduce((a, m) => a + Number(m.nilai || 0), 0);
    const saldo = danaBruto - klaim - benefit - benefitBaru;
    // rekonsiliasi: faktur tidak sesuai juklak (tetap dihitung di saldo)
    const rekMC = mcSemua.filter((m) => alasanMC(m).length);
    const rekUtama = (semuaQC || []).filter((r) => r.benefit_catatan);
    const nFaktur = (a) => new Set(a.map((m) => m.cabang + "|" + m.no_faktur)).size;
    // faktur MC yang tidak dihitung (kemungkinan salah input), dipisah untuk dashboard
    const salahRows = rekMC;
    const salahF = [...new Set(salahRows.map((m) => m.cabang + "|" + m.no_faktur))];
    const jenisCatatan = (t) => /^Tier Jasa QC Rp 10/.test(t) ? "Benefit tier Rp 10.000–50.000 melebihi modal Rp 5.000" : /^Tier Jasa QC di atas/.test(t) ? "Benefit tier di atas Rp 50.000 bukan kabel Luna" : /^Jasa QC awal/.test(t) ? "Jasa QC di bawah Rp 10.000 tetap diberi benefit" : /^Nilai barang benefit/.test(t) ? "Nilai benefit MC-MF tidak di bawah Jasa QC" : t;
    const rekCab = (() => {
      const C = {};
      const b = (c) => (C[c] ||= { cabang: c, f: new Set(), nilai: 0, u: 0, al: new Set() });
      rekMC.forEach((m) => { const x = b(m.cabang); x.f.add(m.no_faktur); x.nilai += Number(m.nilai || 0); alasanMC(m).forEach((t) => x.al.add(t)); });
      rekUtama.forEach((r) => { const x = b(r.cabang); x.u++; x.al.add(jenisCatatan(r.benefit_catatan)); });
      return Object.values(C).map((x) => ({ ...x, n: x.f.size })).sort((a, z) => (z.n + z.u) - (a.n + a.u));
    })();
    const salahCab = (() => {
      const C = {};
      salahRows.forEach((m) => {
        const x = (C[m.cabang] ||= { cabang: m.cabang, f: new Set(), nilai: 0, um: new Set(), format: new Set() });
        x.f.add(m.no_faktur); x.nilai += Number(m.nilai || 0); if (m.uang_masuk) x.um.add(m.uang_masuk);
        alasanMC(m).forEach((t) => x.format.add(t));
      });
      return Object.values(C).map((x) => ({ ...x, n: x.f.size })).sort((a, b) => b.n - a.n);
    })();
    // pencapaian per cabang (mengikuti filter tanggal & pencarian); semua cabang tampil termasuk yang nol
    const perCabang = (() => {
      const P = {}, idDariHub = {};
      const kunci = (id, nama) => (id ? "id" + id : "n" + String(nama || "").toUpperCase());
      const nmCab = (id, nama) => (id && (S.cabang || []).find((c) => c.id === id)?.nama) || nama || "–";
      const baru = (k, nama) => (P[k] ||= { k, nama, n: 0, jual: 0, z: 0, svc: 0, berhak: 0, diambil: 0, klaim: 0 });
      if (isAdmin() && !S.fc) (S.cabang || []).forEach((c) => baru("id" + c.id, c.nama));
      list.forEach((r) => {
        if (r.cabang_id) idDariHub[String(r.cabang).toUpperCase()] = r.cabang_id;
        const x = baru(kunci(r.cabang_id, r.cabang), nmCab(r.cabang_id, r.cabang));
        const qc = Number(r.harga_jasa_qc || 0);
        x.n++; if (r.skema === "Z SERIES") x.z += qc; else if (r.skema === "CARE SERVICE") x.svc += qc; else x.jual += qc;
        if (r.benefit_jenis) { x.berhak++; if (r.benefit_diambil) x.diambil++; }
      });
      const klaimFaktur = new Set();
      mcList.filter((m) => m.jenis === "KLAIM" && m.tgl >= st.dari && m.tgl <= st.sampai).forEach((m) => {
        const kf = m.cabang + "|" + m.no_faktur; if (klaimFaktur.has(kf)) return; klaimFaktur.add(kf);
        const id = idDariHub[String(m.cabang).toUpperCase()];
        const k = kunci(id, m.cabang); if (!P[k] && !(isAdmin() && !S.fc)) return;
        baru(k, nmCab(id, m.cabang)).klaim++;
      });
      return Object.values(P).map((x) => ({ ...x, total: x.jual + x.z + x.svc })).sort((a, b) => b.total - a.total || a.nama.localeCompare(b.nama));
    })();
    const totalQC = perCabang.reduce((a, x) => a + x.total, 0);
    const maxQC = Math.max(1, ...perCabang.map((x) => x.total));
    const log = isAdmin() ? (await sb.from("log_tarik_hub").select("*").order("waktu", { ascending: false }).limit(1)).data?.[0] : null;
    $("#view").innerHTML = `
    ${st.info ? `<div class="card" style="margin-bottom:12px;background:#FFF4E8;border:1px solid #F7891A;padding:10px 14px">ℹ️ ${esc(st.info)}</div>` : ""}
    <div style="display:flex;align-items:center;gap:16px;margin-bottom:16px"><img src="logo-care.png" alt="MFlash CARE" style="height:72px;border-radius:12px"><div class="muted" style="line-height:1.4">Proteksi penjualan unit second, service HP &amp; laptop, dan service Galaxy Z Series</div></div>
    <div class="card saldo-care" style="background:#13285C;color:#fff;border-radius:16px;padding:18px 22px;margin-bottom:16px">
      <div style="display:grid;grid-template-columns:1.2fr 1fr 1fr 1fr 1fr;gap:16px;align-items:start">
      <div><div style="font-size:13px;opacity:.8">Sisa saldo MFlash CARE (real)</div><div style="font-size:30px;font-weight:800;color:${saldo < 0 ? "#FF8A80" : "#FFB15C"}">${rp(saldo)}</div><div style="font-size:12px;opacity:.75">kumulatif sejak awal program${isAdmin() && !S.fc ? "" : " · cabang ini"} · semua klaim &amp; benefit dihitung</div>
        ${rekMC.length + rekUtama.length ? `<div class="rek-klik" style="font-size:12px;color:#FF8A80;margin-top:6px;cursor:pointer;text-decoration:underline">⚠ ${nFaktur(rekMC) + rekUtama.length} faktur tidak sesuai juklak (tetap dihitung) · rekonsiliasi ›</div>` : ""}</div>
      <div class="rk-klik" data-k="dana" style="cursor:pointer" title="Klik untuk melihat daftar faktur"><div style="font-size:13px;opacity:.8">Dana masuk (Jasa QC bruto)</div><div style="font-size:20px;font-weight:700">${rp(danaBruto)}</div><div style="font-size:11px;opacity:.75">Jasa QC di faktur ${rp(danaMasuk)}${benefitBaru ? ` + modal benefit aturan baru ${rp(benefitBaru)}` : ""}</div><div style="font-size:12px;color:#FFB15C;text-decoration:underline">${(semuaQC || []).length} faktur · lihat rincian ›</div></div>
      <div class="mc-klik" data-t="klaim" style="cursor:pointer" title="Klik untuk melihat daftar faktur klaim"><div style="font-size:13px;opacity:.8">Klaim (faktur MC)</div><div style="font-size:20px;font-weight:700">− ${rp(klaim)}</div><div style="font-size:12px;color:#FFB15C;text-decoration:underline">${nFaktur(mcList.filter((m) => m.jenis === "KLAIM"))} faktur · lihat rincian ›</div></div>
      <div class="mc-klik" data-t="benefit" style="cursor:pointer" title="Klik untuk melihat daftar faktur benefit"><div style="font-size:13px;opacity:.8">Benefit aturan lama (faktur MC-MF)</div><div style="font-size:20px;font-weight:700">− ${rp(benefit)}</div><div style="font-size:12px;color:#FFB15C;text-decoration:underline">${nFaktur(mcList.filter((m) => m.jenis !== "KLAIM"))} faktur · lihat rincian ›</div></div>
      <div class="ben-baru-klik" style="cursor:pointer" title="Klik untuk melihat daftar faktur"><div style="font-size:13px;opacity:.8">Benefit aturan baru (di faktur utama)</div><div style="font-size:20px;font-weight:700">− ${rp(benefitBaru)}</div><div style="font-size:12px;color:#FFB15C;text-decoration:underline">${baruBen.length} faktur · lihat rincian ›</div></div>
      </div>
      <div style="font-size:12px;opacity:.8;margin-top:10px">Saldo = Dana masuk bruto − Klaim − Benefit aturan lama − Benefit aturan baru. Faktur yang tidak sesuai juklak tetap dihitung agar saldo sesuai kondisi riil, dan ditandai untuk rekonsiliasi.</div>
    </div>
    ${rekMC.length + rekUtama.length ? `<div class="card" style="margin-bottom:16px;border:2px solid #E57373">
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px"><h3 style="margin:0;color:#C62828">Rekonsiliasi · faktur tidak sesuai juklak</h3><span class="spacer"></span>
        <button class="btn" id="salahLihat">Lihat rincian</button><button class="btn" id="salahXls">Unduh Excel</button></div>
      <p class="muted" style="margin:0 0 8px">Faktur di bawah <b>tetap dihitung di saldo</b> (sesuai kondisi riil), hanya ditandai untuk dicek dan dikoreksi cabang. <b style="color:#C62828">${nFaktur(rekMC)} faktur MC</b> (nomor / uang masuk tidak sesuai, nilai ${rp(rekMC.reduce((a, m) => a + Number(m.nilai || 0), 0))}) dan <b style="color:#C62828">${rekUtama.length} faktur utama</b> (benefit tidak sesuai tier / ketentuan).</p>
      <div class="tbl-wrap"><table><thead><tr><th>Cabang</th><th class="num">Faktur MC</th><th class="num">Nilai faktur MC</th><th class="num">Benefit tidak sesuai</th><th>Alasan</th></tr></thead><tbody>
      ${rekCab.map((x, i) => `<tr class="salah-cab" data-i="${i}" style="cursor:pointer"><td><b style="color:var(--brand)">${esc(x.cabang)}</b></td><td class="num">${x.n || "–"}</td><td class="num">${x.n ? rp(x.nilai) : "–"}</td><td class="num">${x.u || "–"}</td><td>${[...x.al].map((t) => `<small style="color:#C62828">• ${esc(t)}</small>`).join("")}</td></tr>`).join("")}
      </tbody></table></div><small class="muted">Klik nama cabang untuk melihat faktur cabang tersebut.</small>
    </div>` : ""}
    <div class="card" style="margin-bottom:16px">
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px"><h3 style="margin:0">Aturan lama vs aturan baru</h3>
        <span class="spacer"></span>
        <div class="tabs" id="cAturan" style="margin:0">${[["semua", "Semua"], ["lama", "Aturan lama"], ["baru", "Aturan baru"]].map(([k2, l]) => `<button data-a="${k2}" class="${st.aturan === k2 ? "on" : ""}">${l}</button>`).join("")}</div></div>
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px">
        ${[["lama", "Aturan lama", "Benefit di faktur terpisah MC-MF", rLama, "#33456E", "#E9ECF4"], ["baru", "Aturan baru", "Benefit digabung di faktur utama, Jasa QC dikurangi harga modal barang", rBaru, "#C9660A", "#FFF4E8"]].map(([k2, jud, sub, x, w, bg]) => `
        <div class="atr-klik" data-a="${k2}" style="cursor:pointer;border:2px solid ${w};background:${bg};border-radius:14px;padding:14px 16px">
          <div style="font-weight:800;color:${w}">${jud}</div><small class="muted">${sub}</small>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px 16px;margin-top:8px;font-size:14px">
            <div>Faktur<br><b style="font-size:18px">${x.n}</b></div><div>Jasa QC${k2 === "baru" ? " (setelah dikurangi)" : ""}<br><b style="font-size:18px">${rp(x.qc)}</b></div>
            <div>Benefit diberikan<br><b>${x.diambil} / ${x.berhak}</b></div>
            ${k2 === "baru" ? `<div>Modal barang benefit<br><b>${rp(x.modal)}</b></div>` : `<div>&nbsp;</div>`}
            <div style="grid-column:1/-1">${x.salah ? `<span style="color:#C62828;font-weight:700">⚠ ${x.salah} faktur ${k2 === "baru" ? "benefit tidak sesuai tier" : "benefit tidak sesuai ketentuan"}</span>` : `<span class="muted">Tidak ada catatan</span>`}</div>
          </div></div>`).join("")}
      </div>
      <small class="muted" style="display:block;margin-top:8px">Aturan baru berlaku per cabang mulai faktur CARE Service pertama yang memuat barang benefit seharga modal di faktur utama${Object.keys(mulaiBaru).length ? ": " + Object.entries(mulaiBaru).sort((a, b) => a[1].localeCompare(b[1])).map(([c, t]) => `<b>${esc(c)}</b> sejak ${tgl(t)}`).join(", ") : " (belum ada cabang pada rentang ini)"}. Cabang lain masih dihitung dengan aturan lama. Pilihan di kanan atas menyaring seluruh angka di bawahnya.</small>
    </div>
    <div class="kpis">
      <div class="kpi rk-klik" data-k="faktur" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Faktur MFlash CARE <span style="color:var(--brand)">›</span></div><div class="val">${list.length}</div><div class="sub">${tgl(st.dari)} – ${tgl(st.sampai)}</div></div>
      <div class="kpi rk-klik" data-k="qc" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Total Jasa QC <span style="color:var(--brand)">›</span></div><div class="val">${rp(sum("harga_jasa_qc"))}</div><div class="sub">porsi Dana MFlash CARE</div></div>
      <div class="kpi rk-klik" data-k="nilai" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Total nilai faktur <span style="color:var(--brand)">›</span></div><div class="val">${rp(sum("total_faktur"))}</div><div class="sub">unit + Jasa QC + bundling</div></div>
    </div>
    <div class="kpis">
      <div class="kpi rk-klik" data-k="jual" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Jasa QC Penjualan <span style="color:var(--brand)">›</span></div><div class="val">${rp(qcJual.qc)}</div><div class="sub">${qcJual.n} faktur penjualan unit</div></div>
      <div class="kpi rk-klik" data-k="z" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Jasa QC Service Z Series <span style="color:var(--brand)">›</span></div><div class="val">${rp(qcZ.qc)}</div><div class="sub">${qcZ.n} faktur servis Z Fold / Z Flip</div></div>
      <div class="kpi rk-klik" data-k="svc" style="cursor:pointer" title="Klik untuk melihat rincian"><div class="lbl">Jasa QC Service Non Z Series <span style="color:var(--brand)">›</span></div><div class="val">${rp(qcSvc.qc)}</div><div class="sub">${qcSvc.n} faktur CARE Service HP &amp; laptop</div></div>
    </div>
    <div class="card" style="margin-bottom:16px">
      <div style="display:flex;align-items:baseline;gap:10px;flex-wrap:wrap;margin-bottom:8px"><h3 style="margin:0">Pencapaian per cabang</h3><span class="muted">${tgl(st.dari)} – ${tgl(st.sampai)} · urut dari Jasa QC terbesar</span></div>
      <div class="tbl-wrap"><table><thead><tr><th>#</th><th>Cabang</th><th class="num">Faktur</th><th class="num">Jasa QC Gadget Second</th><th class="num">Jasa QC Z Series</th><th class="num">Jasa QC CARE Service</th><th class="num">Total Jasa QC</th><th style="min-width:140px">Kontribusi</th><th class="num">Benefit diambil</th><th class="num">Klaim dilayani</th></tr></thead><tbody>
      ${perCabang.map((x, i) => `<tr style="${x.n ? "" : "color:var(--ink-2)"}"><td>${i + 1}</td><td><b class="cab-klik" data-ix="${i}" style="cursor:pointer;color:var(--brand)" title="Klik untuk melihat faktur cabang ini">${esc(x.nama)}</b></td><td class="num">${x.n}</td><td class="num">${rp(x.jual)}</td><td class="num">${rp(x.z)}</td><td class="num">${rp(x.svc)}</td><td class="num"><b>${rp(x.total)}</b></td>
        <td><div style="display:flex;align-items:center;gap:8px"><div style="flex:1;height:8px;background:#E8EEF8;border-radius:4px;overflow:hidden"><div style="width:${(x.total / maxQC) * 100}%;height:100%;background:#F7891A"></div></div><small style="white-space:nowrap">${totalQC ? ((x.total / totalQC) * 100).toLocaleString("id-ID", { maximumFractionDigits: 1 }) : 0}%</small></div></td>
        <td class="num">${x.berhak ? `${x.diambil} / ${x.berhak}` : "–"}</td><td class="num">${x.klaim}</td></tr>`).join("")}
      </tbody><tfoot><tr><th></th><th>Total</th><th class="num">${perCabang.reduce((a, x) => a + x.n, 0)}</th><th class="num">${rp(perCabang.reduce((a, x) => a + x.jual, 0))}</th><th class="num">${rp(perCabang.reduce((a, x) => a + x.z, 0))}</th><th class="num">${rp(perCabang.reduce((a, x) => a + x.svc, 0))}</th><th class="num">${rp(totalQC)}</th><th></th><th class="num">${perCabang.reduce((a, x) => a + x.diambil, 0)} / ${perCabang.reduce((a, x) => a + x.berhak, 0)}</th><th class="num">${perCabang.reduce((a, x) => a + x.klaim, 0)}</th></tr></tfoot></table></div>
      <small class="muted">Benefit diambil = faktur yang benefitnya sudah diberikan / faktur yang berhak benefit. Klaim dilayani = jumlah faktur klaim (MC1-MF, MC2-MF, …) yang diinput cabang tersebut pada rentang tanggal ini.</small>
    </div>
    <div class="toolbar">
      <label>Dari <input type="date" id="cDari" value="${st.dari}"></label>
      <label>Sampai <input type="date" id="cSampai" value="${st.sampai}"></label>
      <input type="search" id="cCari" placeholder="Cari faktur, pelanggan, produk, IMEI…" value="${esc(st.cari)}">
      <span class="spacer"></span>
      <button class="btn" id="cCsv">Unduh Excel</button>
      ${isAdmin() ? `<button class="btn primary" id="cTarik">Tarik sekarang</button>` : ""}
    </div>
    <p class="muted" style="margin:-4px 0 10px">Klik baris faktur untuk melihat rincian lengkap, masa proteksi, benefit dan riwayat MC-MF. SN/IMEI berwarna <b style="color:#C62828">merah</b> berarti salah / tidak sesuai Juklak 3.1 c (arahkan kursor untuk melihat alasannya). Data ditarik otomatis dari rincian faktur Data Hub MFlash setiap hari pukul 03.15 WIB (3 hari terakhir). Yang ditampilkan hanya faktur yang memuat baris Jasa QC; faktur klaim / benefit (MC-MF) tidak termasuk.
      Garansi dihitung dari tanggal faktur sesuai juklak: penjualan laptop 1 tahun, penjualan HP 1 tahun (jasa servis s/d 5 tahun), CARE Service laptop 1 tahun / HP 5 tahun, Z Series 1 tahun.
      ${log ? `<br>Tarikan terakhir: ${new Date(log.waktu).toLocaleString("id-ID")} · ${log.ok ? "berhasil" : "gagal"} · ${log.jml_simpan ?? 0} faktur CARE dari ${log.jml_hub ?? 0} faktur${log.ok ? "" : " · " + esc(log.pesan)}` : ""}</p>
    <div class="tbl-wrap">${list.length ? `<table class="tbl-klik"><thead><tr>
      <th>Cabang</th><th>No. faktur</th><th>Tgl faktur</th><th>Nama pelanggan</th><th>Kategori penjualan</th><th>Skema</th><th>Aturan</th><th class="num">Harga Jasa QC</th>
    </tr></thead><tbody>${list.map((r, ix) => `<tr data-ix="${ix}" style="cursor:pointer" title="Klik untuk melihat rincian faktur">
      <td>${esc(r.cabang)}</td><td><b style="color:var(--brand)">${esc(r.no_faktur)}</b></td><td>${tgl(r.tgl)}</td><td>${isi(r.nama_pelanggan)}</td>
      <td>${esc(r.kategori)}</td><td>${skemaBadge(r.skema)}</td><td>${aturanBadge(r)}</td><td class="num">${isi(r.harga_jasa_qc, rp)}</td></tr>`).join("")}
    </tbody></table>` : `<div class="empty">Belum ada faktur MFlash CARE pada rentang tanggal ini.</div>`}</div>`;
    $$(".tbl-klik tbody tr").forEach((tr) => (tr.onclick = () => detailCare(list[+tr.dataset.ix])));
    const REKAP = {
      dana: ["Dana masuk Jasa QC (kumulatif sejak awal program)", semuaQC || []],
      faktur: [`Faktur MFlash CARE ${tgl(st.dari)} – ${tgl(st.sampai)}`, list],
      qc: [`Total Jasa QC ${tgl(st.dari)} – ${tgl(st.sampai)}`, list],
      nilai: [`Total nilai faktur ${tgl(st.dari)} – ${tgl(st.sampai)}`, list],
      jual: ["Jasa QC Penjualan Gadget Second", list.filter((r) => (r.skema || "PENJUALAN") === "PENJUALAN")],
      z: ["Jasa QC Service Z Series", list.filter((r) => r.skema === "Z SERIES")],
      svc: ["Jasa QC CARE Service HP & Laptop", list.filter((r) => r.skema === "CARE SERVICE")],
    };
    const bukaRek = (cab) => rekonsiliasi(cab ? rekMC.filter((m) => m.cabang === cab) : rekMC, cab ? rekUtama.filter((r) => r.cabang === cab) : rekUtama, semuaQC || [], cab ? `Rekonsiliasi – ${cab}` : "Rekonsiliasi faktur tidak sesuai juklak", jenisCatatan);
    $$(".rek-klik").forEach((d) => (d.onclick = () => bukaRek()));
    if ($("#salahLihat")) $("#salahLihat").onclick = () => bukaRek();
    $$(".ben-baru-klik").forEach((d) => (d.onclick = () => daftarRekap("Benefit aturan baru (barang benefit di faktur utama)", baruBen, "benefit_modal")));
    if ($("#salahXls")) $("#salahXls").onclick = () => unduhRekon(rekMC, rekUtama, semuaQC || [], jenisCatatan, rekCab);
    $$(".salah-cab").forEach((tr) => (tr.onclick = () => bukaRek(rekCab[+tr.dataset.i].cabang)));
    $$("#cAturan button, .atr-klik").forEach((b) => (b.onclick = () => { st.aturan = b.dataset.a; draw(); }));
    $$(".rk-klik").forEach((d) => (d.onclick = () => daftarRekap(...REKAP[d.dataset.k], d.dataset.k === "nilai" ? "total_faktur" : "harga_jasa_qc")));
    $$(".cab-klik").forEach((d) => (d.onclick = () => { const x = perCabang[+d.dataset.ix]; daftarRekap(`Faktur MFlash CARE cabang ${x.nama}`, list.filter((r) => (r.cabang_id ? "id" + r.cabang_id : "n" + String(r.cabang).toUpperCase()) === x.k), "harga_jasa_qc"); }));
    $$(".mc-klik").forEach((d) => (d.onclick = () => daftarMC(d.dataset.t, mcList, rekMC, semuaQC || [])));
    $("#cDari").onchange = (e) => { st.dari = e.target.value; st.info = ""; draw(); };
    $("#cSampai").onchange = (e) => { st.sampai = e.target.value; st.info = ""; draw(); };
    $("#cCari").onchange = (e) => { st.cari = e.target.value; draw(); };
    $("#cCsv").onclick = () => {
      unduhExcel(`MFlash_CARE_${st.dari}_sd_${st.sampai}.xlsx`, [
        { nama: "Faktur", kolom: ["CABANG", "NO FAKTUR", "TANGGAL", "NAMA PELANGGAN", "KATEGORI PENJUALAN", "SKEMA", "PERANGKAT", "KONDISI UNIT", "SN/IMEI", "STATUS SN/IMEI", "NAMA PRODUK", "HARGA PRODUK", "HARGA JASA QC", "TOTAL FAKTUR", "GARANSI BERAKHIR", "JASA SERVIS S/D", "ATURAN", "BENEFIT", "STATUS BENEFIT", "FAKTUR BENEFIT", "BARANG BENEFIT (FAKTUR UTAMA)", "MODAL BENEFIT", "JASA QC AWAL", "CATATAN BENEFIT"],
          baris: list.map((r) => [r.cabang, r.no_faktur, r.tgl, r.nama_pelanggan, r.kategori, r.skema, r.perangkat, r.kondisi_unit, r.sn_imei, r.sn_valid === false ? "TIDAK VALID: " + (r.sn_catatan || "") : "OK", r.nama_produk, Number(r.harga_produk || 0), Number(r.harga_jasa_qc || 0), Number(r.total_faktur || 0), r.garansi_sd, r.jasa_sd, r.aturan === "BARU" ? "Baru" : "Lama", BENEFIT_LBL[r.benefit_jenis] || r.benefit_jenis || "", r.benefit_jenis ? (r.benefit_diambil ? "Sudah diambil" : "Belum diambil") : "", r.benefit_faktur || "", r.benefit_barang || "", r.benefit_modal != null ? Number(r.benefit_modal) : "", r.jasa_qc_awal != null ? Number(r.jasa_qc_awal) : "", r.benefit_catatan || ""]) },
        { nama: "Per Cabang", kolom: ["CABANG", "FAKTUR", "JASA QC GADGET SECOND", "JASA QC Z SERIES", "JASA QC CARE SERVICE", "TOTAL JASA QC", "BENEFIT DIAMBIL", "BERHAK BENEFIT", "KLAIM DILAYANI"],
          baris: perCabang.map((x) => [x.nama, x.n, x.jual, x.z, x.svc, x.total, x.diambil, x.berhak, x.klaim]) },
        { nama: "Klaim & Benefit MC", kolom: ["CABANG", "NO FAKTUR MC", "TANGGAL", "JENIS", "KLAIM KE", "NAMA PRODUK", "QTY", "NILAI", "ATAS FAKTUR", "UANG MASUK", "DIHITUNG"],
          baris: mcSemua.filter((m) => m.tgl >= st.dari && m.tgl <= st.sampai).map((m) => [m.cabang, m.no_faktur, m.tgl, m.jenis === "KLAIM" ? "Klaim" : BENEFIT_LBL[m.jenis] || m.jenis, m.klaim_ke || "", m.nama, Number(m.qty || 0), Number(m.nilai || 0), m.ref_faktur, m.uang_masuk || "", sahMC(m) ? "Ya" : "Tidak (kemungkinan salah input)"]) },
      ]);
    };
    if ($("#cTarik")) $("#cTarik").onclick = async (e) => {
      e.target.disabled = true; e.target.textContent = "Menarik…";
      try {
        const { data: { session } } = await sb.auth.getSession();
        const res = await fetch(`${CONFIG.SUPABASE_URL}/functions/v1/tarik-mflash-care?dari=${st.dari}&sampai=${st.sampai}&paksa=1`, { method: "POST", headers: { Authorization: "Bearer " + session.access_token, apikey: CONFIG.SUPABASE_ANON_KEY } });
        const d = await res.json();
        if (!d.ok) throw new Error(d.pesan || "gagal");
        toast(`${d.jml_care} faktur MFlash CARE diperbarui (dari ${d.jml_hub} faktur hub)`);
      } catch (err) { toast("Tarik gagal: " + err.message, true); }
      draw();
    };
  }
  await draw();
};

/* ---------- Dashboard Accurate: pilar Service & Maintenance Corporate (Data Hub, tarik 05.00 WIB) ---------- */
const TARGET_KORPORAT = 9; // target corporate termaintenance per sales per bulan
const warnaPct = (p) => p > 100 ? "#2E7D32" : p >= 85 ? "#B7791F" : "#C62828";
const kunciKorp = (r) => (r.pelanggan_id ? "id:" + r.pelanggan_id : "nm:" + String(r.pelanggan || r.no_faktur).trim().toUpperCase());
VIEWS.accurate = async () => {
  const st = { bulan: "semua", cari: "", tab: "sales" };
  const all = await ambilSemua(() => q("mcorp_faktur").order("tgl", { ascending: false }).order("no_faktur"));
  const bulanAda = [...new Set(all.map((r) => String(r.tgl).slice(0, 7)))].sort();
  const draw = () => {
    const L0 = st.bulan === "semua" ? all : all.filter((r) => String(r.tgl).slice(0, 7) === st.bulan);
    const k = st.cari.trim().toUpperCase();
    const L = k ? L0.filter((r) => [r.no_faktur, r.cabang, r.pelanggan, r.sales, r.kategori].some((v) => String(v || "").toUpperCase().includes(k))) : L0;
    const nBulan = st.bulan === "semua" ? Math.max(1, bulanAda.length) : 1;
    const sum = (A, f) => A.reduce((a, r) => a + Number(r[f] || 0), 0);
    const korp = (A) => new Set(A.filter((r) => r.korporat).map(kunciKorp)).size;
    // untuk pencapaian: dihitung per bulan lalu dijumlah (corporate yang dimaintenance 2 bulan = 2), agar sebanding dengan target per bulan
    const korpBln = (A) => [...new Set(A.map((r) => String(r.tgl).slice(0, 7)))].reduce((t, b) => t + korp(A.filter((r) => String(r.tgl).slice(0, 7) === b)), 0);
    const omzet = sum(L, "nilai"), gp = sum(L, "laba"), modal = sum(L, "modal");
    // per bulan
    const perBln = bulanAda.map((b) => { const A = all.filter((r) => String(r.tgl).slice(0, 7) === b); return { b, n: A.length, omzet: sum(A, "nilai"), gp: sum(A, "laba"), korp: korp(A) }; });
    // per sales
    const grp = (A, kf) => { const G = {}; A.forEach((r) => { (G[kf(r)] ||= []).push(r); }); return G; };
    const perSales = Object.entries(grp(L, (r) => (r.sales && r.sales !== "N/A" ? r.sales.trim().toUpperCase() : "(TANPA SALES)"))).map(([nm, A]) => {
      const kr = korpBln(A), tg = TARGET_KORPORAT * nBulan;
      return { nm, cab: [...new Set(A.map((r) => r.cabang))].join(", "), n: A.length, omzet: sum(A, "nilai"), gp: sum(A, "laba"), korp: kr, target: tg, pct: (kr / tg) * 100, A };
    }).sort((a, b) => b.gp - a.gp);
    // per cabang (semua cabang tampil)
    const C = {};
    if (isAdmin() && !S.fc) S.cabang.forEach((c) => (C["id" + c.id] = { nm: c.nama, A: [] }));
    L.forEach((r) => { const key = r.cabang_id ? "id" + r.cabang_id : "n" + r.cabang; (C[key] ||= { nm: r.cabang_id ? cabangNama(r.cabang_id) : r.cabang, A: [] }).A.push(r); });
    const perCab = Object.values(C).map((x) => ({ nm: x.nm, n: x.A.length, omzet: sum(x.A, "nilai"), gp: sum(x.A, "laba"), korp: korpBln(x.A), sales: new Set(x.A.map((r) => r.sales)).size, A: x.A })).sort((a, b) => b.gp - a.gp || a.nm.localeCompare(b.nm));
    const blnNm = (b) => BULAN_P[+b.slice(5, 7) - 1] + " " + b.slice(0, 4);
    const kartu = (lbl, val, sub, klik) => `<div class="kpi ${klik ? "ac-klik" : ""}" ${klik ? `data-k="${klik}" style="cursor:pointer"` : ""}><div class="lbl">${lbl}${klik ? ' <span style="color:var(--brand)">›</span>' : ""}</div><div class="val">${val}</div><div class="sub">${sub}</div></div>`;
    const tabel = {
      sales: `<div class="tbl-wrap"><table><thead><tr><th>#</th><th>Sales</th><th>Cabang</th><th class="num">Faktur</th><th class="num">Omzet</th><th class="num">Gross profit</th><th class="num">Corporate termaintenance</th><th class="num">Target</th><th class="num">Pencapaian</th></tr></thead><tbody>
        ${perSales.map((x, i) => `<tr class="ac-sales" data-i="${i}" style="cursor:pointer"><td>${i + 1}</td><td><b style="color:var(--brand)">${esc(x.nm)}</b></td><td><small>${esc(x.cab)}</small></td><td class="num">${x.n}</td><td class="num">${rp(x.omzet)}</td><td class="num"><b>${rp(x.gp)}</b></td><td class="num">${x.korp}</td><td class="num">${x.target}</td><td class="num"><b style="color:${warnaPct(x.pct)}">${x.pct.toLocaleString("id-ID", { maximumFractionDigits: 0 })}%</b></td></tr>`).join("") || '<tr><td colspan="9" class="muted">Belum ada data.</td></tr>'}
        </tbody></table></div><small class="muted">Target ${TARGET_KORPORAT} corporate termaintenance per sales per bulan${nBulan > 1 ? ` × ${nBulan} bulan` : ""}. Corporate termaintenance = jumlah pelanggan corporate yang <b>berbeda</b> per bulan (satu corporate dengan beberapa faktur di bulan yang sama dihitung 1)${nBulan > 1 ? ", lalu dijumlah antarbulan" : ""}. Warna: hijau &gt; 100%, kuning 85–100%, merah &lt; 85%.</small>`,
      cabang: `<div class="tbl-wrap"><table><thead><tr><th>#</th><th>Cabang</th><th class="num">Faktur</th><th class="num">Sales aktif</th><th class="num">Omzet</th><th class="num">Gross profit</th><th style="min-width:130px">Kontribusi GP</th><th class="num">Corporate termaintenance</th></tr></thead><tbody>
        ${perCab.map((x, i) => `<tr class="ac-cab" data-i="${i}" style="cursor:pointer;${x.n ? "" : "color:var(--ink-2)"}"><td>${i + 1}</td><td><b style="color:var(--brand)">${esc(x.nm)}</b></td><td class="num">${x.n}</td><td class="num">${x.n ? x.sales : 0}</td><td class="num">${rp(x.omzet)}</td><td class="num"><b>${rp(x.gp)}</b></td><td><div style="display:flex;align-items:center;gap:6px"><div style="flex:1;height:8px;background:#E8EEF8;border-radius:4px;overflow:hidden"><div style="width:${gp ? Math.max(0, (x.gp / gp) * 100) : 0}%;height:100%;background:#F7891A"></div></div><small>${gp ? ((x.gp / gp) * 100).toLocaleString("id-ID", { maximumFractionDigits: 1 }) : 0}%</small></div></td><td class="num">${x.korp}</td></tr>`).join("")}
        </tbody></table></div>`,
      faktur: `<div class="tbl-wrap" style="max-height:70vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>Cabang</th><th>No. faktur</th><th>Tgl</th><th>Pelanggan</th><th>Kategori</th><th>Sales</th><th class="num">Omzet</th><th class="num">Modal</th><th class="num">Gross profit</th></tr></thead><tbody>
        ${L.map((r, i) => `<tr class="ac-fak" data-i="${i}" style="cursor:pointer"><td>${esc(r.cabang)}</td><td><b style="color:var(--brand)">${esc(r.no_faktur)}</b></td><td>${tgl(r.tgl)}</td><td>${esc(r.pelanggan || "–")}${r.korporat ? ' <span class="badge" style="background:#E8EEF8;color:#13285C">Corporate</span>' : ""}<small>${esc(r.kat_pelanggan || "")}</small></td><td>${esc(r.kategori || "–")}</td><td>${esc(r.sales || "–")}</td><td class="num">${rp(r.nilai)}</td><td class="num">${rp(r.modal)}</td><td class="num"><b>${rp(r.laba)}</b></td></tr>`).join("")}
        </tbody></table></div>`,
    };
    $("#view").innerHTML = `
      <div style="display:flex;align-items:baseline;gap:10px;flex-wrap:wrap;margin-bottom:4px"><h2 style="margin:0">Pilar Service &amp; Maintenance Corporate</h2><span class="muted">sumber: Data Hub (Accurate) · diperbarui otomatis setiap 05.00 WIB</span></div>
      <div class="toolbar" style="margin:10px 0 14px">
        <label>Periode <select id="acBln"><option value="semua">Semua (${bulanAda.length ? blnNm(bulanAda[0]) + " – " + blnNm(bulanAda[bulanAda.length - 1]) : "-"})</option>${bulanAda.map((b) => `<option value="${b}" ${st.bulan === b ? "selected" : ""}>${blnNm(b)}</option>`).join("")}</select></label>
        <input type="search" id="acCari" placeholder="Cari faktur, pelanggan, sales, cabang…" value="${esc(st.cari)}" style="flex:1">
        <button class="btn" id="acXls">Unduh Excel</button>
      </div>
      <div class="kpis">
        ${kartu("Gross profit", rp(gp), `margin ${omzet ? ((gp / omzet) * 100).toLocaleString("id-ID", { maximumFractionDigits: 1 }) : 0}% dari omzet`, "faktur")}
        ${kartu("Omzet", rp(omzet), `modal / harga beli ${rp(modal)}`, "faktur")}
        ${kartu("Corporate termaintenance", korp(L), `pelanggan corporate berbeda · dari ${new Set(L.map(kunciKorp)).size} pelanggan`, "korp")}
        ${kartu("Faktur", L.length, `${new Set(L.map((r) => r.sales)).size} sales · ${new Set(L.map((r) => r.cabang)).size} cabang`, "faktur")}
      </div>
      <div class="card" style="margin:16px 0"><h3 style="margin:0 0 8px">Per bulan</h3><div class="tbl-wrap"><table><thead><tr><th>Bulan</th><th class="num">Faktur</th><th class="num">Omzet</th><th class="num">Gross profit</th><th class="num">Corporate termaintenance</th></tr></thead><tbody>
        ${perBln.map((x) => `<tr class="ac-bln" data-b="${x.b}" style="cursor:pointer;${st.bulan === x.b ? "background:#FFF4E8" : ""}"><td><b style="color:var(--brand)">${blnNm(x.b)}</b></td><td class="num">${x.n}</td><td class="num">${rp(x.omzet)}</td><td class="num"><b>${rp(x.gp)}</b></td><td class="num">${x.korp}</td></tr>`).join("")}
      </tbody></table></div></div>
      <div class="card"><div class="tabs" id="acTabs">${[["sales", "Pencapaian sales"], ["cabang", "Pencapaian cabang"], ["faktur", `Daftar faktur (${L.length})`]].map(([t, l]) => `<button data-t="${t}" class="${st.tab === t ? "on" : ""}">${l}</button>`).join("")}</div>
        <div style="padding-top:12px">${tabel[st.tab]}</div></div>`;
    $("#acBln").onchange = (e) => { st.bulan = e.target.value; draw(); };
    $("#acCari").onchange = (e) => { st.cari = e.target.value; draw(); };
    $$("#acTabs button").forEach((b) => (b.onclick = () => { st.tab = b.dataset.t; draw(); }));
    $$(".ac-bln").forEach((tr) => (tr.onclick = () => { st.bulan = st.bulan === tr.dataset.b ? "semua" : tr.dataset.b; draw(); }));
    $$(".ac-fak").forEach((tr) => (tr.onclick = () => detailMcorp(L[+tr.dataset.i])));
    $$(".ac-sales").forEach((tr) => (tr.onclick = () => { const x = perSales[+tr.dataset.i]; daftarMcorp(`Sales: ${x.nm}`, x.A); }));
    $$(".ac-cab").forEach((tr) => (tr.onclick = () => { const x = perCab[+tr.dataset.i]; if (x.n) daftarMcorp(`Cabang: ${x.nm}`, x.A); }));
    $$(".ac-klik").forEach((d) => (d.onclick = () => d.dataset.k === "korp" ? daftarKorporat(L) : daftarMcorp("Faktur Service & Maintenance Corporate", L)));
    $("#acXls").onclick = () => unduhExcel(`Dashboard_Accurate_Maintenance_Corporate_${st.bulan}.xlsx`, [
      { nama: "Pencapaian Sales", kolom: ["SALES", "CABANG", "FAKTUR", "OMZET", "GROSS PROFIT", "CORPORATE TERMAINTENANCE", "TARGET", "PENCAPAIAN %"], baris: perSales.map((x) => [x.nm, x.cab, x.n, x.omzet, x.gp, x.korp, x.target, Math.round(x.pct)]) },
      { nama: "Pencapaian Cabang", kolom: ["CABANG", "FAKTUR", "SALES AKTIF", "OMZET", "GROSS PROFIT", "CORPORATE TERMAINTENANCE"], baris: perCab.map((x) => [x.nm, x.n, x.n ? x.sales : 0, x.omzet, x.gp, x.korp]) },
      { nama: "Per Bulan", kolom: ["BULAN", "FAKTUR", "OMZET", "GROSS PROFIT", "CORPORATE TERMAINTENANCE"], baris: perBln.map((x) => [blnNm(x.b), x.n, x.omzet, x.gp, x.korp]) },
      { nama: "Faktur", kolom: ["CABANG", "NO FAKTUR", "TANGGAL", "PELANGGAN", "KATEGORI PELANGGAN", "CORPORATE", "PILAR", "KATEGORI PENJUALAN", "SALES", "TEKNISI", "OMZET", "MODAL", "GROSS PROFIT"], baris: L.map((r) => [r.cabang, r.no_faktur, r.tgl, r.pelanggan, r.kat_pelanggan, r.korporat ? "Ya" : "Tidak", r.pilar, r.kategori, r.sales, r.teknisi, Number(r.nilai || 0), Number(r.modal || 0), Number(r.laba || 0)]) },
    ]);
  };
  if (!all.length) { $("#view").innerHTML = `<div class="card"><h2 style="margin-top:0">Dashboard Accurate</h2><p class="muted">Data pilar Service &amp; Maintenance Corporate belum tertarik dari Data Hub. Tarikan otomatis berjalan setiap 05.00 WIB.</p></div>`; return; }
  draw();
};
function daftarMcorp(judul, A) {
  const sum = (f) => A.reduce((a, r) => a + Number(r[f] || 0), 0);
  modal(judul, `<p class="muted" style="margin:0 0 8px">${A.length} faktur · omzet ${rp(sum("nilai"))} · gross profit <b>${rp(sum("laba"))}</b> · ${new Set(A.filter((r) => r.korporat).map(kunciKorp)).size} corporate. Klik baris untuk rincian barang.</p>
    <div class="tbl-wrap" style="max-height:65vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>Cabang</th><th>No. faktur</th><th>Tgl</th><th>Pelanggan</th><th>Sales</th><th class="num">Omzet</th><th class="num">Gross profit</th></tr></thead><tbody>
    ${A.map((r, i) => `<tr data-i="${i}" style="cursor:pointer"><td>${esc(r.cabang)}</td><td><b style="color:var(--brand)">${esc(r.no_faktur)}</b></td><td>${tgl(r.tgl)}</td><td>${esc(r.pelanggan || "–")}${r.korporat ? ' <span class="badge" style="background:#E8EEF8;color:#13285C">Corporate</span>' : ""}</td><td>${esc(r.sales || "–")}</td><td class="num">${rp(r.nilai)}</td><td class="num"><b>${rp(r.laba)}</b></td></tr>`).join("")}
    </tbody></table></div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "1000px";
    $$("tbody tr", el).forEach((tr) => (tr.onclick = () => detailMcorp(A[+tr.dataset.i], () => daftarMcorp(judul, A))));
  });
}
function daftarKorporat(L) {
  const G = {}; L.filter((r) => r.korporat).forEach((r) => { (G[kunciKorp(r)] ||= []).push(r); });
  const rows = Object.values(G).map((A) => ({ nm: A[0].pelanggan || A[0].no_faktur, kp: A[0].kat_pelanggan, n: A.length, gp: A.reduce((a, r) => a + Number(r.laba || 0), 0), sales: [...new Set(A.map((r) => r.sales))].join(", "), cab: [...new Set(A.map((r) => r.cabang))].join(", "), A })).sort((a, b) => b.gp - a.gp);
  modal(`Corporate termaintenance (${rows.length})`, `<div class="tbl-wrap" style="max-height:65vh;overflow:auto"><table class="tbl-klik"><thead><tr><th>#</th><th>Pelanggan corporate</th><th>Kategori pelanggan</th><th>Cabang</th><th>Sales</th><th class="num">Faktur</th><th class="num">Gross profit</th></tr></thead><tbody>
    ${rows.map((x, i) => `<tr data-i="${i}" style="cursor:pointer"><td>${i + 1}</td><td><b style="color:var(--brand)">${esc(x.nm)}</b></td><td>${esc(x.kp || "–")}</td><td>${esc(x.cab)}</td><td><small>${esc(x.sales)}</small></td><td class="num">${x.n}</td><td class="num">${rp(x.gp)}</td></tr>`).join("")}
    </tbody></table></div><small class="muted">Dihitung corporate bila kategori pelanggan CORPORATE, atau nama pelanggan berupa lembaga (PT, CV, yayasan, sekolah, koperasi, dinas, dll.).</small>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "1000px";
    $$("tbody tr", el).forEach((tr) => (tr.onclick = () => { const x = rows[+tr.dataset.i]; daftarMcorp(x.nm, x.A); }));
  });
}
async function detailMcorp(r, kembali) {
  const kv = (rows) => `<table class="kvt">${rows.map(([k, x]) => `<tr><th>${k}</th><td>${x}</td></tr>`).join("")}</table>`;
  const { data: B } = await sb.from("mcorp_baris").select("*").eq("cabang", r.cabang).eq("no_faktur", r.no_faktur).order("baris");
  modal(`Faktur ${r.no_faktur}`, `${kembali ? '<button class="btn" id="mcBack" style="margin-bottom:10px">‹ Kembali</button>' : ""}
    ${kv([["Cabang", esc(r.cabang)], ["Tanggal", tgl(r.tgl)], ["Pelanggan", esc(r.pelanggan || "–") + (r.korporat ? ' <span class="badge" style="background:#E8EEF8;color:#13285C">Corporate</span>' : "")], ["Kategori pelanggan", esc(r.kat_pelanggan || "–")], ["Pilar", esc(r.pilar || "–")], ["Kategori penjualan", esc(r.kategori || "–")], ["Sales", esc(r.sales || "–")], ["Teknisi", esc(r.teknisi || "–")], ["Omzet", rp(r.nilai)], ["Modal / harga beli", rp(r.modal)], ["Gross profit", `<b>${rp(r.laba)}</b>`]])}
    <h4 style="margin:14px 0 6px">Rincian barang</h4>
    <div class="tbl-wrap"><table><thead><tr><th>#</th><th>Nama barang</th><th>Kategori</th><th class="num">Qty</th><th class="num">@Harga</th><th class="num">Diskon</th><th class="num">Total</th></tr></thead><tbody>
    ${(B || []).map((b) => `<tr><td>${b.baris}</td><td>${esc(b.nama)}${b.sn ? `<small>SN: ${esc(b.sn)}</small>` : ""}</td><td>${esc(b.kategori_barang || "–")}</td><td class="num">${Number(b.qty || 0)}</td><td class="num">${rp(b.harga)}</td><td class="num">${b.diskon ? rp(b.diskon) : "–"}</td><td class="num">${rp(b.nilai)}</td></tr>`).join("") || '<tr><td colspan="7" class="muted">Rincian barang belum tersedia.</td></tr>'}
    </tbody></table></div>`, (el) => {
    el.closest(".modal-card").style.maxWidth = "860px";
    if (kembali) $("#mcBack").onclick = kembali;
  });
}

VIEWS.pengaturan = async () => {
  let tab = "paket";
  const draw = async () => {
    $("#view").innerHTML = `<div class="tabs">${[["paket", "Paket"], ["benefit", "Benefit wajib"], ["umum", "Umum & target"], ["akun", "Akun"], ["log", "Log aktivitas"], ["hapus", "Hapus data"]].map(([k, l]) => `<button data-t="${k}" class="${tab === k ? "on" : ""}">${l}</button>`).join("")}</div><div id="tabBody"></div>`;
    $$(".tabs button").forEach((b) => (b.onclick = () => { tab = b.dataset.t; draw(); }));
    const body = $("#tabBody");
    if (tab === "paket") {
      const L = S.pakets;
      body.innerHTML = `<div class="card"><div class="card-head"><h3>Paket corporate</h3><button class="btn primary sm" id="pkBaru">+ Paket</button></div>
        <p class="muted" style="margin-top:-4px">Paket dipilih otomatis dari jumlah unit saat membuat akad. Harga per unit per bulan. Perubahan hanya berlaku untuk akad baru.</p>
        <div class="tbl-wrap"><table><thead><tr><th>Paket</th><th>Jumlah unit</th><th class="num">Harga / unit / bln</th><th>Benefit</th><th>Status</th><th></th></tr></thead><tbody>
        ${L.map((p, i) => `<tr><td>${paketBadge(p)}</td><td>${p.kode ? esc(rentangUnit(p)) : "<span class='muted'>paket lama</span>"}</td><td class="num">${rp(p.harga_bulanan)}</td><td><small style="display:block;line-height:1.5">${ketPaket(p).map(esc).join("<br>") || "-"}</small></td><td>${p.aktif ? stBadge("aktif") : stBadge("berakhir")}</td><td class="act"><button class="btn sm" data-pk="${i}">Ubah</button></td></tr>`).join("")}
        </tbody></table></div></div>`;
      const form = (p = { aktif: true, kunjungan_per_bulan: 1, durasi_min_bulan: 12, respon_jam: 72, diskon_jasa: 0, diskon_sparepart: 0, bonus_ac_unit: 0, diskon_sewa: 0, keuntungan: [], urutan: L.length + 1 }) => modal(p.id ? "Ubah paket " + p.nama : "Paket baru", `<form class="form" id="fp">
        <label>Nama paket<input name="nama" value="${esc(p.nama)}" required></label>
        <label>Kode (huruf kecil, tanpa spasi)<input name="kode" value="${esc(p.kode)}" pattern="[a-z0-9_-]+" placeholder="mis. gold"></label>
        <label>Unit minimal<input type="number" name="unit_min" value="${p.unit_min ?? ""}" min="1"></label>
        <label>Unit maksimal (kosongkan = tanpa batas)<input type="number" name="unit_max" value="${p.unit_max ?? ""}" min="1"></label>
        <label>Harga per unit / bulan (Rp)<input type="number" name="harga_bulanan" value="${p.harga_bulanan ?? ""}" min="0" step="1000" required></label>
        <label>Kunjungan General Check Up per bulan<input type="number" name="kunjungan_per_bulan" value="${p.kunjungan_per_bulan}" min="1" max="8" required></label>
        <label>Durasi minimal kontrak (bulan)<input type="number" name="durasi_min_bulan" value="${p.durasi_min_bulan}" min="1" required></label>
        <label>Respon kerusakan maksimal (jam)<input type="number" name="respon_jam" value="${p.respon_jam}" min="1" step="1"></label>
        <label>Diskon jasa servis (%) — 100 = gratis<input type="number" name="diskon_jasa" value="${p.diskon_jasa}" min="0" max="100"></label>
        <label>Diskon sparepart (%)<input type="number" name="diskon_sparepart" value="${p.diskon_sparepart}" min="0" max="100"></label>
        <label>Bonus servis AC + freon (unit / tahun)<input type="number" name="bonus_ac_unit" value="${p.bonus_ac_unit}" min="0"></label>
        <label>Diskon sewa laptop (%)<input type="number" name="diskon_sewa" value="${p.diskon_sewa}" min="0" max="100"></label>
        <label class="full">Keuntungan lain (satu per baris)<textarea name="keuntungan" rows="4">${esc((p.keuntungan || []).join("\n"))}</textarea></label>
        <label>Urutan tampil<input type="number" name="urutan" value="${p.urutan}" min="0"></label>
        <label class="chk"><input type="checkbox" name="aktif" ${p.aktif ? "checked" : ""}> Aktif (dipakai untuk akad baru)</label>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan paket</button></div></form>`, (el) => {
        $("#fp", el).onsubmit = async (e) => {
          e.preventDefault(); const v = fd(e.target);
          ["harga_bulanan", "kunjungan_per_bulan", "durasi_min_bulan", "respon_jam", "diskon_jasa", "diskon_sparepart", "bonus_ac_unit", "diskon_sewa", "urutan"].forEach((k) => (v[k] = +v[k] || 0));
          v.unit_min = v.unit_min ? +v.unit_min : null; v.unit_max = v.unit_max ? +v.unit_max : null; v.kode = v.kode ? v.kode.trim() : null;
          if (v.aktif && (!v.kode || !v.unit_min)) return toast("Paket aktif wajib punya kode dan unit minimal", true);
          v.keuntungan = (v.keuntungan || "").split("\n").map((x) => x.trim()).filter(Boolean); v.aktif = !!v.aktif;
          cek(p.id ? await sb.from("paket").update(v).eq("id", p.id) : await sb.from("paket").insert(v));
          tutupModal(); await muatMaster(); toast("Paket tersimpan"); draw();
        };
      });
      $("#pkBaru").onclick = () => form();
      $$("[data-pk]").forEach((x) => (x.onclick = () => form(L[+x.dataset.pk])));
    }
    if (tab === "benefit") {
      const F = { bulanan: "Tiap bulan", triwulan: "Tiap 3 bulan", semester: "Tiap 6 bulan", tahunan: "Tiap tahun", sekali: "Sekali di awal" };
      body.innerHTML = `<div class="card"><div class="card-head"><h3>Benefit yang wajib dipenuhi</h3><button class="btn primary sm" id="baru">+ Benefit</button></div>
        <div class="tbl-wrap">${S.benefit.length ? `<table><thead><tr><th>Benefit</th><th>Frekuensi</th><th>Berlaku untuk</th><th>Status</th><th></th></tr></thead><tbody>${S.benefit.map((b, i) => `<tr><td><b>${esc(b.nama)}</b><small>${esc(b.deskripsi || "")}</small></td><td>${F[b.frekuensi]}</td><td>${b.paket_kode && b.paket_kode.length ? b.paket_kode.map((k) => paketBadge(S.pakets.find((p) => p.kode === k) || { kode: k, nama: k })).join(" ") : "Semua paket"}</td><td>${b.aktif ? stBadge("aktif") : stBadge("berakhir")}</td><td class="act"><button class="btn sm" data-i="${i}">Ubah</button></td></tr>`).join("")}</tbody></table>` : `<div class="empty">Belum ada benefit. Contoh: cek kelistrikan, ganti filter, unit pengganti saat servis, prioritas respon 24 jam.</div>`}</div></div>`;
      const form = (b = { aktif: true, frekuensi: "bulanan" }) => modal(b.id ? "Ubah benefit" : "Benefit baru", `<form class="form" id="fb">
        <label class="full">Nama benefit<input name="nama" value="${esc(b.nama)}" required></label>
        <label class="full">Deskripsi<textarea name="deskripsi" rows="2">${esc(b.deskripsi)}</textarea></label>
        <label>Frekuensi<select name="frekuensi">${Object.entries(F).map(([k, l]) => `<option value="${k}" ${k === b.frekuensi ? "selected" : ""}>${l}</option>`).join("")}</select></label>
        <div class="full"><b style="font-size:13px">Berlaku untuk paket</b> <small class="muted">(tidak dicentang semua = semua paket)</small><div class="row" style="flex-wrap:wrap;gap:12px;margin-top:6px">${paketTier().map((p) => `<label class="chk"><input type="checkbox" name="pk_${esc(p.kode)}" ${b.paket_kode?.includes(p.kode) ? "checked" : ""}> ${esc(p.nama)}</label>`).join("")}</div></div>
        <label class="chk"><input type="checkbox" name="aktif" ${b.aktif ? "checked" : ""}> Aktif</label>
        <div class="form-actions"><button type="button" class="btn" onclick="tutupModal()">Batal</button><button class="btn primary">Simpan</button></div></form>`, (el) => {
        $("#fb", el).onsubmit = async (e) => {
          e.preventDefault(); const v = fd(e.target); v.aktif = !!v.aktif;
          const pk = paketTier().filter((p) => v["pk_" + p.kode]).map((p) => p.kode);
          Object.keys(v).filter((k) => k.startsWith("pk_")).forEach((k) => delete v[k]);
          v.paket_kode = pk.length && pk.length < paketTier().length ? pk : null;
          cek(b.id ? await sb.from("benefit").update(v).eq("id", b.id) : await sb.from("benefit").insert(v));
          tutupModal(); await muatMaster(); toast("Benefit tersimpan"); draw();
        };
      });
      $("#baru").onclick = () => form();
      $$("[data-i]").forEach((x) => (x.onclick = () => form(S.benefit[+x.dataset.i])));
    }
    if (tab === "umum") {
      const rows = cek(await sb.from("pengaturan").select("*").order("kunci"));
      body.innerHTML = `<div class="card"><h3>Pengaturan umum</h3><form class="form" id="f">${rows.map((r) => `<label class="full">${esc(r.ket || r.kunci)}<input name="${esc(r.kunci)}" value="${esc(r.nilai)}"></label>`).join("")}
        <div class="form-actions"><button class="btn primary">Simpan</button></div></form></div>`;
      $("#f").onsubmit = async (e) => {
        e.preventDefault(); const v = fd(e.target);
        cek(await sb.from("pengaturan").upsert(Object.entries(v).map(([kunci, nilai]) => ({ kunci, nilai, ket: rows.find((r) => r.kunci === kunci)?.ket }))));
        await muatMaster(); toast("Pengaturan tersimpan");
      };
    }
    if (tab === "akun") {
      const rows = cek(await sb.rpc("daftar_akun"));
      body.innerHTML = `<div class="card"><h3>Atur akun</h3><p class="muted" style="margin-top:-6px">Buat user dulu di Supabase → Authentication → Add user (email + password), lalu tetapkan perannya di sini.</p>
        <form class="form" id="f"><label>Email<input type="email" name="email" required></label><label>Nama tampilan<input name="nama" required></label>
        <label>Peran<select name="peran" id="peran"><option value="cabang">Admin cabang</option><option value="super_admin">Super Admin</option></select></label>
        <label id="cabWrap">Cabang<select name="cabang">${S.cabang.map((c) => `<option value="${c.id}">${esc(c.nama)}</option>`).join("")}</select></label>
        <div class="form-actions"><button class="btn primary">Simpan akun</button></div></form></div>
        <div class="tbl-wrap"><table><thead><tr><th>Nama</th><th>Email</th><th>Peran</th><th>Cabang</th></tr></thead><tbody>${rows.map((r) => `<tr><td>${esc(r.nama)}</td><td>${esc(r.email)}</td><td>${r.peran === "super_admin" ? "Super Admin" : "Admin cabang"}</td><td>${esc(r.cabang || "-")}</td></tr>`).join("")}</tbody></table></div>`;
      $("#peran").onchange = (e) => $("#cabWrap").classList.toggle("hidden", e.target.value === "super_admin");
      $("#f").onsubmit = async (e) => {
        e.preventDefault(); const v = fd(e.target);
        cek(await sb.rpc("atur_akun", { p_email: v.email, p_nama: v.nama, p_peran: v.peran, p_cabang: v.peran === "cabang" ? +v.cabang : null }));
        toast("Akun tersimpan"); draw();
      };
    }
    if (tab === "hapus") {
      const L = {
        transaksi: ["Transaksi saja", "Tagihan, kunjungan, benefit, dan riwayat pengingat. Akad & pelanggan tetap ada — catatan: sistem akan otomatis membuat ulang tagihan & kunjungan bulan ini dan bulan depan untuk akad yang masih aktif."],
        akad: ["Transaksi + akad", "Semua di atas ditambah semua akad beserta unitnya. Pelanggan tetap ada. Nomor akad mulai lagi dari 0001 bila semua cabang dipilih."],
        semua: ["Semua data operasional", "Semua di atas ditambah semua pelanggan. Aplikasi kembali kosong seperti baru dipasang."],
      };
      body.innerHTML = `<div class="card" style="border-color:var(--bad)"><h3 style="color:var(--bad)">Hapus data</h3>
        <p class="muted" style="margin-top:-6px">Data yang dihapus <b>tidak bisa dikembalikan</b>. Bila perlu, ekspor dulu tabelnya ke CSV dari Supabase → Table Editor. Pengaturan paket, benefit, target, cabang, dan akun tidak ikut terhapus.</p>
        <form class="form" id="f">
          <div class="full" style="display:flex;flex-direction:column;gap:10px">${Object.entries(L).map(([k, [j, d]], i) => `<label class="chk" style="align-items:flex-start;border:1px solid var(--line);border-radius:8px;padding:10px 12px"><input type="radio" name="lingkup" value="${k}" ${i === 1 ? "checked" : ""} style="margin-top:3px"><span><b>${j}</b><br><span class="muted" style="font-weight:400">${d}</span></span></label>`).join("")}</div>
          <label>Cabang<select name="cabang"><option value="">Semua cabang</option>${S.cabang.map((c) => `<option value="${c.id}">${esc(c.nama)}</option>`).join("")}</select></label>
          <label><span>Ketik <b>HAPUS</b> untuk konfirmasi</span><input name="konfirmasi" autocomplete="off" placeholder="HAPUS"></label>
          <div class="form-actions"><button class="btn primary" style="background:var(--bad);border-color:var(--bad)" id="hapusBtn">Hapus data</button></div>
        </form><div id="hasil"></div></div>`;
      $("#f").onsubmit = async (e) => {
        e.preventDefault(); const v = fd(e.target);
        if (v.konfirmasi !== "HAPUS") return toast("Ketik HAPUS (huruf besar) untuk konfirmasi", true);
        const nmCab = v.cabang ? "cabang " + cabangNama(+v.cabang) : "SEMUA cabang";
        if (!confirm(`Yakin hapus "${L[v.lingkup][0]}" untuk ${nmCab}? Tindakan ini tidak bisa dibatalkan.`)) return;
        const btn = $("#hapusBtn"); btn.disabled = true; btn.textContent = "Menghapus…";
        const res = await sb.rpc("hapus_data", { p_lingkup: v.lingkup, p_cabang: v.cabang ? +v.cabang : null });
        btn.disabled = false; btn.textContent = "Hapus data";
        if (res.error) return toast(res.error.message, true);
        const h = res.data; e.target.konfirmasi.value = "";
        $("#hasil").innerHTML = `<p style="margin-top:12px"><span class="badge b-good">Berhasil</span> Terhapus: ${h.tagihan} tagihan, ${h.kunjungan} kunjungan, ${h.benefit} benefit, ${h.akad} akad, ${h.pelanggan} pelanggan (${esc(nmCab)}).</p>`;
        await hitungPengingat(); renderNav("pengaturan", S.jumlahPengingat);
      };
    }
    if (tab === "log") {
      const [rows, akun] = await Promise.all([sb.from("log_aktivitas").select("*").order("created_at", { ascending: false }).limit(200), sb.rpc("daftar_akun")]);
      const nm = Object.fromEntries((akun.data || []).map((a) => [a.user_id, a.nama]));
      const aksi = { insert: "menambah", update: "mengubah", delete: "menghapus" };
      body.innerHTML = `<div class="tbl-wrap">${(rows.data || []).length ? `<table><thead><tr><th>Waktu</th><th>Pengguna</th><th>Aktivitas</th><th>Ringkasan</th></tr></thead><tbody>${rows.data.map((r) => {
        const d = r.detail?.sesudah || r.detail || {}; const b = r.detail?.sebelum;
        const ubah = r.aksi === "hapus massal" ? `${r.ref_id} — ` + Object.entries(r.detail || {}).map(([k, v]) => `${k} ${v}`).join(", ") : b ? Object.keys(d).filter((k) => JSON.stringify(d[k]) !== JSON.stringify(b[k]) && !/url|_at$/.test(k)).map((k) => `${k}: ${b[k] ?? "-"} → ${d[k] ?? "-"}`).join(", ") : d.nomor || d.nama || "";
        return `<tr><td>${new Date(r.created_at).toLocaleString("id-ID")}</td><td>${esc(nm[r.user_id] || "-")}</td><td>${aksi[r.aksi] || r.aksi} ${esc(r.tabel)}</td><td><small style="color:var(--ink-2)">${esc(String(ubah).slice(0, 200))}</small></td></tr>`; }).join("")}</tbody></table>` : `<div class="empty">Belum ada aktivitas.</div>`}</div>`;
    }
  };
  await draw();
};

boot();
