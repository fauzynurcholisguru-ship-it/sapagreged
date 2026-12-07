// ============================================================================
// SAPA GREGED v3 — Core Engine (Supabase, Excel XLSX Helper, Cetak F4, AI)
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

  // Secondary client tanpa sesi agar Admin/SuperAdmin dapat mendaftarkan akun baru tanpa ter-logout
  window.createTempAuthClient = function () {
    return window.supabase.createClient(
      window.APP_CONFIG.SUPABASE_URL,
      window.APP_CONFIG.SUPABASE_PUBLISHABLE_KEY,
      { auth: { persistSession: false, autoRefreshToken: false } }
    );
  };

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

  // Helper Export & Baca Excel (.xlsx) menggunakan SheetJS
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

  window.cetakDokumenResmi = function ({ sekolah, profil, judul, subJudul, kontenHTML, jabatanKanan }) {
    const printEl = document.getElementById("print-area");
    if (!printEl) return alert("Area cetak tidak ditemukan.");

    const logoHtml = sekolah && sekolah.logo_url
      ? `<img src="${sekolah.logo_url}" alt="Logo Sekolah" />`
      : `<div style="width:64px;height:64px;border:1px solid #000;display:flex;align-items:center;justify-content:center;font-size:10px;">LOGO</div>`;

    const namaSekolah = (sekolah && sekolah.nama_sekolah) || "SD NEGERI";
    const kec = (sekolah && sekolah.kecamatan) || "";
    const kab = (sekolah && sekolah.kabupaten) || "";
    const alamat = (sekolah && sekolah.alamat_sekolah) || "";
    const namaKs = (sekolah && sekolah.nama_kepala_sekolah) || "............................";
    const nipKs = (sekolah && sekolah.nip_kepala_sekolah) || "............................";
    const namaGuru = (profil && profil.nama_lengkap) || "............................";
    const nipGuru = (profil && profil.nip) || "............................";
    const tglCetak = window.formatTanggalID(window.todayISO());

    printEl.innerHTML = `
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
          <div>Mengetahui,</div>
          <div>Kepala Sekolah</div>
          <div class="ttd-space"></div>
          <div style="font-weight:bold;text-decoration:underline;">${namaKs}</div>
          <div>NIP. ${nipKs}</div>
        </div>
        <div class="ttd-col">
          <div>${kab ? kab.replace(/Kabupaten\s+/i, "") : "Cirebon"}, ${tglCetak}</div>
          <div>${jabatanKanan || "Guru / Pendidik"}</div>
          <div class="ttd-space"></div>
          <div style="font-weight:bold;text-decoration:underline;">${namaGuru}</div>
          <div>NIP. ${nipGuru}</div>
        </div>
      </div>
    `;

    setTimeout(() => window.print(), 250);
  };

  window.callGeminiClient = async function (apiKey, systemInstruction, userPrompt) {
    const key = String(apiKey || "").trim();
    if (!key) {
      throw new Error("Gemini API Key belum ditempelkan. Silakan isi API Key di menu Pengaturan terlebih dahulu.");
    }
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
    if (!res.ok) {
      const msg = (data && data.error && data.error.message) ? data.error.message : ("HTTP " + res.status);
      throw new Error("Gemini API gagal: " + msg);
    }
    const parts = data?.candidates?.[0]?.content?.parts || [];
    return parts.map(p => p.text || "").join("").trim();
  };

  window.requireAuthRole = async function (allowedRoles) {
    const { data: { session } } = await window.sb.auth.getSession();
    if (!session) {
      window.location.href = "index.html";
      return null;
    }
    const { data: profil, error } = await window.sb
      .from("profil_pengguna")
      .select("*, sekolah(*)")
      .eq("id", session.user.id)
      .single();

    if (error || !profil) {
      alert("Profil akun Anda belum terdaftar di SAPA GREGED. Hubungi Admin.");
      await window.sb.auth.signOut();
      window.location.href = "index.html";
      return null;
    }
    if (profil.status !== "Aktif") {
      alert("Akun Anda sedang berstatus NONAKTIF. Hubungi Admin.");
      await window.sb.auth.signOut();
      window.location.href = "index.html";
      return null;
    }
    if (allowedRoles && !allowedRoles.includes(profil.role)) {
      window.location.href = window.getDefaultRouteByRole(profil.role);
      return null;
    }
    return { session, profil, sekolah: profil.sekolah || null };
  };
})();
