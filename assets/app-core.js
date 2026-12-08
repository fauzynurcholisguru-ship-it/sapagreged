// ============================================================================
// SAPA GREGED v4 — Core Engine (Supabase, PWA, Mobile Drawer, Drive Bridge, AI)
// ============================================================================
(function () {
  if (!window.APP_CONFIG || !window.supabase) {
    console.error("APP_CONFIG atau library Supabase belum dimuat.");
    return;
  }

  window.sb = window.supabase.createClient(
    window.APP_CONFIG.SUPABASE_URL,
    window.APP_CONFIG.SUPABASE_PUBLISHABLE_KEY
  );

  window.createTempAuthClient = function () {
    return window.supabase.createClient(
      window.APP_CONFIG.SUPABASE_URL,
      window.APP_CONFIG.SUPABASE_PUBLISHABLE_KEY,
      { auth: { persistSession: false, autoRefreshToken: false } }
    );
  };

  // ==================== PWA REGISTRATION & INSTALL PROMPT ====================
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("./sw.js").catch(() => {});
    });
  }

  window._deferredPwaPrompt = null;
  window.addEventListener("beforeinstallprompt", (e) => {
    e.preventDefault();
    window._deferredPwaPrompt = e;
    const btn = document.getElementById("btnInstallPwa");
    if (btn) btn.classList.remove("hidden");
  });

  window.installPwaApp = async function () {
    if (!window._deferredPwaPrompt) return alert("Untuk menginstal di HP, buka menu browser (titik tiga) lalu pilih 'Tambahkan ke Layar Utama / Install App'.");
    window._deferredPwaPrompt.prompt();
    await window._deferredPwaPrompt.userChoice;
    window._deferredPwaPrompt = null;
    const btn = document.getElementById("btnInstallPwa");
    if (btn) btn.classList.add("hidden");
  };

  // ==================== MOBILE SIDEBAR DRAWER ====================
  window.toggleMobileSidebar = function (forceClose) {
    const sb = document.querySelector(".sidebar");
    const ov = document.querySelector(".sidebar-overlay");
    if (!sb) return;
    if (forceClose) {
      sb.classList.remove("open");
      if (ov) ov.classList.remove("open");
    } else {
      sb.classList.toggle("open");
      if (ov) ov.classList.toggle("open");
    }
  };

  // ==================== HELPERS ====================
  window.formatTanggalID = function (dateStr) {
    if (!dateStr) return "-";
    const bulan = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
    const d = new Date(dateStr);
    if (isNaN(d.getTime())) return dateStr;
    return d.getDate() + " " + bulan[d.getMonth()] + " " + d.getFullYear();
  };

  window.todayISO = function () {
    const now = new Date();
    const offset = now.getTimezoneOffset() * 60000;
    return new Date(now.getTime() - offset).toISOString().slice(0, 10);
  };

  window.getFaseByKelas = function (kelasVal) {
    const m = String(kelasVal || "3").match(/\d+/);
    const n = m ? parseInt(m[0], 10) : 3;
    if (n <= 2) return "A";
    if (n <= 4) return "B";
    return "C";
  };

  window.getDefaultRouteByRole = function (role) {
    if (role === "superadmin") return "superadmin.html";
    if (role === "admin") return "admin.html";
    if (role === "kepsek") return "kepsek.html";
    return "guru.html";
  };

  // ==================== EXCEL XLSX HELPERS ====================
  window.exportToXlsx = function (filename, sheetsObj) {
    if (!window.XLSX) return alert("Library Excel belum termuat.");
    const wb = window.XLSX.utils.book_new();
    Object.keys(sheetsObj).forEach(sheetName => {
      const ws = window.XLSX.utils.json_to_sheet(sheetsObj[sheetName]);
      window.XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
    });
    window.XLSX.writeFile(wb, filename);
  };

  window.readXlsxFile = async function (file) {
    if (!window.XLSX) throw new Error("Library Excel belum termuat.");
    const buf = await file.arrayBuffer();
    const wb = window.XLSX.read(buf, { type: "array" });
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    return window.XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
  };

  // ==================== RENDER PENGUMUMAN ====================
  window.muatPengumumanBanner = async function (containerId, roleTarget, sekolahId) {
    const el = document.getElementById(containerId);
    if (!el) return;
    const { data } = await window.sb
      .from("pengumuman")
      .select("*")
      .eq("aktif", true)
      .contains("target_roles", [roleTarget])
      .order("created_at", { ascending: false })
      .limit(5);

    const list = (data || []).filter(p => !p.sekolah_id || p.sekolah_id === sekolahId);
    if (!list.length) {
      el.innerHTML = "";
      return;
    }
    el.innerHTML = list.map(p => `
      <div class="pengumuman-card">
        <div class="flex-between">
          <div class="pengumuman-title">${p.judul}</div>
          <span class="badge ${p.pengirim_role==='superadmin'?'badge-blue':'badge-yellow'}">${p.pengirim_role==='superadmin'?'Pengumuman Pusat':'Pengumuman Sekolah'}</span>
        </div>
        <div class="pengumuman-meta">${p.pengirim_nama || (p.pengirim_role==='superadmin'?'Super Admin':'Admin Sekolah')} • ${window.formatTanggalID(p.created_at)}</div>
        <div style="font-size:13.5px;white-space:pre-wrap;">${p.isi}</div>
      </div>
    `).join("");
  };

  // ==================== BUILD HTML DOKUMEN RESMI F4 ====================
  window.buildDokumenResmiHTML = function ({ sekolah, profil, judul, subJudul, kontenHTML, jabatanKanan }) {
    const logoHtml = sekolah && sekolah.logo_url
      ? `<img src="${sekolah.logo_url}" style="width:64px;height:64px;object-fit:contain;" alt="Logo" />`
      : ``;
    const namaSekolah = (sekolah && sekolah.nama_sekolah) || "SD NEGERI";
    const kec = (sekolah && sekolah.kecamatan) || "";
    const kab = (sekolah && sekolah.kabupaten) || "";
    const alamat = (sekolah && sekolah.alamat_sekolah) || "";
    const namaKs = (sekolah && sekolah.nama_kepala_sekolah) || "............................";
    const nipKs = (sekolah && sekolah.nip_kepala_sekolah) || "............................";
    const namaGuru = (profil && profil.nama_lengkap) || "............................";
    const nipGuru = (profil && profil.nip) || "............................";
    const tglCetak = window.formatTanggalID(window.todayISO());

    return `
      <div class="kop-surat">
        ${logoHtml}
        <div class="kop-text">
          <p style="font-weight:bold;">PEMERINTAH ${kab.toUpperCase()}</p>
          <p style="font-weight:bold;">DINAS PENDIDIKAN - ${kec.toUpperCase()}</p>
          <h2>${namaSekolah}</h2>
          <p>${alamat || (kec + " - " + kab)}</p>
        </div>
      </div>
      <div class="print-title">${judul}${subJudul ? `<div style="font-size:10.5pt;font-weight:normal;margin-top:3px;">${subJudul}</div>` : ""}</div>
      <div>${kontenHTML}</div>
      <div class="ttd-grid">
        <div class="ttd-col">
          <div>Mengetahui,</div><div>Kepala Sekolah</div><div class="ttd-space"></div>
          <div style="font-weight:bold;text-decoration:underline;">${namaKs}</div><div>NIP. ${nipKs}</div>
        </div>
        <div class="ttd-col">
          <div>${kab ? kab.replace(/Kabupaten\s+/i, "") : "Cirebon"}, ${tglCetak}</div>
          <div>${jabatanKanan || "Guru / Pendidik"}</div><div class="ttd-space"></div>
          <div style="font-weight:bold;text-decoration:underline;">${namaGuru}</div><div>NIP. ${nipGuru}</div>
        </div>
      </div>
    `;
  };

  window.cetakDokumenResmi = function (opts) {
    const printEl = document.getElementById("print-area");
    if (!printEl) return alert("Area cetak tidak ditemukan.");
    printEl.innerHTML = window.buildDokumenResmiHTML(opts);
    setTimeout(() => window.print(), 250);
  };

  // ==================== GOOGLE DRIVE BRIDGE (SIMPAN & HAPUS FISIK) ====================
  window.getGlobalSettings = async function () {
    const { data } = await window.sb.from("pengaturan_global").select("*").eq("id", 1).single();
    return data || {};
  };

  window.simpanDokumenKeDrive = async function ({ sekolah, profil, kategori, judul, subJudul, kontenHTML }) {
    const globalCfg = await window.getGlobalSettings();
    const bridgeUrl = String(globalCfg.drive_bridge_url || "").trim();
    const rootFolderId = String(globalCfg.drive_root_folder_id || "").trim();
    if (!bridgeUrl) {
      throw new Error("URL Google Drive Bridge belum diatur oleh Super Admin. Hubungi Super Admin SAPA GREGED.");
    }

    const fullHtml = window.buildDokumenResmiHTML({ sekolah, profil, judul, subJudul, kontenHTML });
    const res = await fetch(bridgeUrl, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({
        action: "save",
        root_folder_id: rootFolderId,
        nama_sekolah: sekolah?.nama_sekolah || "Sekolah",
        nama_guru: profil?.nama_lengkap || "Pendidik",
        kategori: kategori,
        judul: judul,
        html_content: fullHtml
      })
    });

    const json = await res.json();
    if (!json || !json.sukses) {
      throw new Error((json && json.pesan) || "Gagal menyimpan file ke Google Drive.");
    }

    const { error } = await window.sb.from("arsip_drive_guru").insert({
      sekolah_id: sekolah.id,
      guru_id: profil.id,
      kategori: kategori,
      judul: judul,
      drive_file_id: json.file_id,
      drive_file_url: json.file_url,
      folder_path: json.folder_path || ""
    });
    if (error) throw error;
    return json;
  };

  window.hapusDokumenDariDrive = async function (recordId, driveFileId) {
    const globalCfg = await window.getGlobalSettings();
    const bridgeUrl = String(globalCfg.drive_bridge_url || "").trim();
    if (bridgeUrl && driveFileId) {
      try {
        await fetch(bridgeUrl, {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({ action: "delete", file_id: driveFileId })
        });
      } catch (e) { console.warn("Drive delete warning:", e); }
    }
    const { error } = await window.sb.from("arsip_drive_guru").delete().eq("id", recordId);
    if (error) throw error;
  };

  // ==================== GEMINI AI GATEWAY ====================
  window.callGeminiClient = async function (apiKey, systemInstruction, userPrompt) {
    const key = String(apiKey || "").trim();
    if (!key) throw new Error("Gemini API Key belum ditempelkan. Silakan isi API Key di menu Pengaturan.");
    const model = window.APP_CONFIG.GEMINI_MODEL || "gemini-3.1-flash-lite";
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(key)}`;
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ role: "user", parts: [{ text: (systemInstruction ? systemInstruction + "\n\n" : "") + userPrompt }] }],
        generationConfig: { maxOutputTokens: 4096 }
      })
    });
    const data = await res.json();
    if (!res.ok) throw new Error("Gemini API gagal: " + ((data && data.error && data.error.message) || ("HTTP " + res.status)));
    return (data?.candidates?.[0]?.content?.parts || []).map(p => p.text || "").join("").trim();
  };

  // ==================== AUTH GUARD ====================
  window.requireAuthRole = async function (allowedRoles) {
    const { data: { session } } = await window.sb.auth.getSession();
    if (!session) { window.location.href = "index.html"; return null; }
    const { data: profil, error } = await window.sb.from("profil_pengguna").select("*, sekolah(*)").eq("id", session.user.id).single();
    if (error || !profil) {
      alert("Profil akun Anda belum terdaftar di SAPA GREGED. Hubungi Admin.");
      await window.sb.auth.signOut(); window.location.href = "index.html"; return null;
    }
    if (profil.status !== "Aktif") {
      alert("Akun Anda sedang berstatus NONAKTIF. Hubungi Admin.");
      await window.sb.auth.signOut(); window.location.href = "index.html"; return null;
    }
    if (allowedRoles && !allowedRoles.includes(profil.role)) {
      window.location.href = window.getDefaultRouteByRole(profil.role);
      return null;
    }
    return { session, profil, sekolah: profil.sekolah || null };
  };
})();
