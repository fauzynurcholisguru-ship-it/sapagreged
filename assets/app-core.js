// ============================================================================
// SAPA GREGED v4 — Core Engine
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

  // Mobile Drawer Toggle
  window.toggleMobileSidebar = function (forceClose) {
    const sb = document.querySelector(".sidebar");
    const ov = document.querySelector(".sidebar-overlay");
    if (!sb || !ov) return;
    if (forceClose === true) {
      sb.classList.remove("open");
      ov.classList.remove("open");
    } else {
      sb.classList.toggle("open");
      ov.classList.toggle("open");
    }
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
    return window.XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  };

  // Render Banner Pengumuman untuk Role Aktif
  window.muatPengumumanBanner = async function (containerId, roleTarget, sekolahId) {
    const el = document.getElementById(containerId);
    if (!el) return;
    const { data } = await window.sb
      .from("pengumuman")
      .select("*")
      .eq("aktif", true)
      .contains("target_roles", [roleTarget])
      .order("created_at", { ascending: false })
      .limit(6);

    const list = (data || []).filter(p => p.sekolah_id === null || p.sekolah_id === sekolahId);
    if (!list.length) { el.innerHTML = ""; return; }

    el.innerHTML = `<div class="announce-wrap">` + list.map(p => `
      <div class="announce-card ${p.pembuat_role === 'superadmin' ? 'pusat' : ''}">
        <div class="flex-between" style="margin-bottom:4px;">
          <strong style="color:#1e3a8a;font-size:14px;">${p.judul}</strong>
          <span class="badge ${p.pembuat_role === 'superadmin' ? 'badge-yellow' : 'badge-blue'}">
            ${p.pembuat_role === 'superadmin' ? 'Pengumuman Pusat' : 'Pengumuman Sekolah'} • ${window.formatTanggalID(p.created_at)}
          </span>
        </div>
        <div style="font-size:13.5px;color:#334155;white-space:pre-wrap;">${p.isi}</div>
      </div>`).join("") + `</div>`;
  };

  // Bangun HTML Dokumen Resmi (dipakai untuk Cetak F4 maupun Simpan PDF ke Google Drive)
  window.buildDokumenResmiHTML = function ({ sekolah, profil, judul, subJudul, kontenHTML, jabatanKanan }) {
    const logoHtml = sekolah && sekolah.logo_url
      ? `<img src="${sekolah.logo_url}" alt="Logo Sekolah" style="width:68px;height:68px;object-fit:contain;" />`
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
      </div>`;
  };

  window.cetakDokumenResmi = function (opts) {
    const printEl = document.getElementById("print-area");
    if (!printEl) return alert("Area cetak tidak ditemukan.");
    printEl.innerHTML = window.buildDokumenResmiHTML(opts);
    setTimeout(() => window.print(), 250);
  };

  // Simpan Fisik PDF Administrasi Guru ke Google Drive Super Admin + Catat di Supabase
  window.simpanAdministrasiKeDrive = async function ({ sekolah, profil, kelompok, judul, kelas, mapel, materi, htmlDoc }) {
    const { data: sys } = await window.sb.from("pengaturan_sistem").select("drive_bridge_url, drive_root_folder_id").eq("id", 1).single();
    let driveFileId = "";
    let driveWebUrl = "";

    if (sys && sys.drive_bridge_url && sys.drive_root_folder_id) {
      const res = await fetch(sys.drive_bridge_url, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" }, // Hindari preflight CORS Apps Script
        body: JSON.stringify({
          action: "save",
          rootFolderId: sys.drive_root_folder_id,
          namaSekolah: sekolah?.nama_sekolah || "Sekolah",
          namaGuru: profil?.nama_lengkap || "Pendidik",
          kelompok: kelompok,
          judulFile: judul,
          htmlContent: htmlDoc
        })
      });
      const json = await res.json();
      if (!json || !json.sukses) throw new Error(json?.pesan || "Gagal menyimpan ke Google Drive.");
      driveFileId = json.fileId || "";
      driveWebUrl = json.webUrl || "";
    }

    const { error } = await window.sb.from("arsip_administrasi_guru").insert({
      sekolah_id: sekolah.id,
      guru_id: profil.id,
      kelompok, judul, kelas: kelas || "", mapel: mapel || "", materi: materi || "",
      drive_file_id: driveFileId,
      drive_web_url: driveWebUrl,
      konten_cadangan: driveWebUrl ? "" : htmlDoc
    });
    if (error) throw error;
    return { driveFileId, driveWebUrl, pakaiDrive: !!driveWebUrl };
  };

  window.hapusAdministrasiDariDrive = async function (arsipRow) {
    if (arsipRow.drive_file_id) {
      const { data: sys } = await window.sb.from("pengaturan_sistem").select("drive_bridge_url").eq("id", 1).single();
      if (sys && sys.drive_bridge_url) {
        try {
          await fetch(sys.drive_bridge_url, {
            method: "POST",
            headers: { "Content-Type": "text/plain;charset=utf-8" },
            body: JSON.stringify({ action: "delete", fileId: arsipRow.drive_file_id })
          });
        } catch (e) { console.warn("Skip hapus Drive:", e); }
      }
    }
    const { error } = await window.sb.from("arsip_administrasi_guru").delete().eq("id", arsipRow.id);
    if (error) throw error;
  };

  window.callGeminiClient = async function (apiKey, systemInstruction, userPrompt) {
    const key = String(apiKey || "").trim();
    if (!key) throw new Error("Gemini API Key belum ditempelkan di menu Pengaturan.");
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
    if (!res.ok) throw new Error("Gemini API gagal: " + (data?.error?.message || ("HTTP " + res.status)));
    return (data?.candidates?.[0]?.content?.parts || []).map(p => p.text || "").join("").trim();
  };

  window.requireAuthRole = async function (allowedRoles) {
    const { data: { session } } = await window.sb.auth.getSession();
    if (!session) { window.location.href = "index.html"; return null; }
    const { data: profil, error } = await window.sb.from("profil_pengguna").select("*, sekolah(*)").eq("id", session.user.id).single();
    if (error || !profil) {
      alert("Profil akun Anda belum terdaftar di SAPA GREGED. Hubungi Admin.");
      await window.sb.auth.signOut(); window.location.href = "index.html"; return null;
    }
    if (profil.status !== "Aktif") {
      alert("Akun Anda sedang berstatus NONAKTIF.");
      await window.sb.auth.signOut(); window.location.href = "index.html"; return null;
    }
    if (allowedRoles && !allowedRoles.includes(profil.role)) {
      window.location.href = window.getDefaultRouteByRole(profil.role); return null;
    }
    return { session, profil, sekolah: profil.sekolah || null };
  };
})();
