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

  
  // Hitung tanggal akhir bulan yang valid (28/29/30/31) untuk query PostgreSQL DATE
  window.getEndOfMonthISO = function (ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return ym;
    const parts = ym.split("-");
    const y = parseInt(parts[0], 10);
    const m = parseInt(parts[1], 10);
    const lastDay = new Date(y, m, 0).getDate();
    return `${ym}-${String(lastDay).padStart(2, "0")}`;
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
        redirect: "follow",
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

  // Proses Upload Logo hingga 5 MB:
  // - Jika PNG: tidak dibulatkan (dipertahankan transparan & proporsional)
  // - Jika JPG/JPEG/lainnya: otomatis dipotong bulat (lingkaran) agar rapi menyesuaikan background putih
  window.processLogoFileToCircle = function (file, maxMb = 5) {
    return new Promise((resolve, reject) => {
      if (!file) return reject(new Error("File tidak dipilih."));
      if (file.size > maxMb * 1024 * 1024) {
        return reject(new Error(`Ukuran file melebihi batas maksimal ${maxMb} MB.`));
      }
      const isPng = file.type === "image/png" || /\.png$/i.test(file.name || "");
      const reader = new FileReader();
      reader.onload = (ev) => {
        const img = new Image();
        img.onload = () => {
          const maxSize = 280;
          const canvas = document.createElement("canvas");
          const ctx = canvas.getContext("2d");

          if (isPng) {
            // PNG: tanpa bulatan, pertahankan rasio asli & transparansi
            let w = img.width, h = img.height;
            if (w > maxSize || h > maxSize) {
              const ratio = Math.min(maxSize / w, maxSize / h);
              w = Math.round(w * ratio);
              h = Math.round(h * ratio);
            }
            canvas.width = w;
            canvas.height = h;
            ctx.clearRect(0, 0, w, h);
            ctx.drawImage(img, 0, 0, w, h);
            resolve(canvas.toDataURL("image/png"));
          } else {
            // JPG/JPEG: potong bulat sempurna (lingkaran)
            canvas.width = maxSize;
            canvas.height = maxSize;
            ctx.beginPath();
            ctx.arc(maxSize / 2, maxSize / 2, maxSize / 2, 0, Math.PI * 2);
            ctx.closePath();
            ctx.clip();

            const minDim = Math.min(img.width, img.height);
            const sx = (img.width - minDim) / 2;
            const sy = (img.height - minDim) / 2;
            ctx.drawImage(img, sx, sy, minDim, minDim, 0, 0, maxSize, maxSize);
            resolve(canvas.toDataURL("image/png"));
          }
        };
        img.onerror = () => reject(new Error("Gagal membaca file gambar."));
        img.src = ev.target.result;
      };
      reader.onerror = () => reject(new Error("Gagal memuat file."));
      reader.readAsDataURL(file);
    });
  };

  // Download Dokumen Versi Microsoft Word (.doc) dengan format rapi
  window.downloadAsDoc = function (filename, htmlContent) {
    const cleanName = String(filename || "Dokumen_SAPA_GREGED").replace(/[\\/:*?"<>|]/g, "_") + ".doc";
    const wordHtml = `
      <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
      <head><meta charset='utf-8'><title>${cleanName}</title>
      <style>
        @page { size: 215mm 330mm; margin: 15mm 18mm; }
        body { font-family: 'Times New Roman', serif; font-size: 11pt; line-height: 1.45; color: #000; }
        table { width: 100%; border-collapse: collapse; margin: 8px 0 12px; font-size: 10.5pt; }
        th, td { border: 1px solid #000; padding: 5px 7px; vertical-align: top; }
        th { background-color: #e2e8f0; font-weight: bold; text-align: left; }
        .kop-surat { text-align: center; border-bottom: 3px double #000; padding-bottom: 8px; margin-bottom: 12px; }
        .print-title { text-align: center; font-weight: bold; font-size: 13pt; margin: 10px 0 14px; text-transform: uppercase; }
        .doc-h2 { font-size: 11.5pt; font-weight: bold; text-transform: uppercase; background-color: #f1f5f9; border-left: 4px solid #1e3a8a; padding: 5px 8px; margin: 14px 0 8px; }
        .doc-h3 { font-size: 11pt; font-weight: bold; margin: 10px 0 5px; color: #0f172a; }
        .doc-p { margin: 0 0 6px; text-align: justify; }
        .doc-list { margin: 4px 0 8px 22px; padding: 0; }
        .doc-list li { margin-bottom: 4px; text-align: justify; }
        .doc-hr { border: 0; border-top: 1px solid #94a3b8; margin: 10px 0; }
        .ttd-grid { width: 100%; margin-top: 24px; }
      </style></head><body>${htmlContent}</body></html>`;
    const blob = new Blob(['\ufeff', wordHtml], { type: 'application/msword' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = cleanName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // Override cetakDokumenResmi agar mendukung mode Landscape (untuk Rekap Presensi Bulanan 1-31)
  const origCetak = window.cetakDokumenResmi;
  window.cetakDokumenResmi = function (opts) {
    document.body.classList.toggle("print-landscape", !!opts.landscape);
    let styleTag = document.getElementById("dynamic-print-page-style");
    if (!styleTag) {
      styleTag = document.createElement("style");
      styleTag.id = "dynamic-print-page-style";
      document.head.appendChild(styleTag);
    }
    styleTag.textContent = opts.landscape
      ? "@page { size: 330mm 215mm; margin: 8mm 10mm; }"
      : "@page { size: 215mm 330mm; margin: 12mm; }";
    origCetak(opts);
  };


  // ==================== WEB NFC & USB READER HELPER (v6) ====================
  // Menyeragamkan format UID dari Web NFC (a1:b2:c3:d4), USB Reader, maupun ESP32 PN532 -> A1B2C3D4
  window.normalizeNfcUid = function (raw) {
    return String(raw || "")
      .trim()
      .replace(/[:\-\s]/g, "")
      .toUpperCase();
  };

  // Efek suara beep ringan via Web Audio API saat scan kartu berhasil / dobel / gagal
  window.playNfcBeep = function (type = "ok") {
    try {
      const AudioCtx = window.AudioContext || window.webkitAudioContext;
      if (!AudioCtx) return;
      const ctx = new AudioCtx();
      const beep = (freq, dur, delay = 0) => {
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = type === "err" ? "sawtooth" : "sine";
        osc.frequency.value = freq;
        gain.gain.setValueAtTime(0.18, ctx.currentTime + delay);
        gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + delay + dur);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(ctx.currentTime + delay);
        osc.stop(ctx.currentTime + delay + dur);
      };
      if (type === "ok") {
        beep(1150, 0.14, 0);
      } else if (type === "warn") {
        beep(880, 0.1, 0);
        beep(880, 0.1, 0.15);
      } else {
        beep(320, 0.25, 0);
      }
    } catch (e) {}
  };

  // Menyalakan Web NFC Reader di HP Android (Chrome/Edge HTTPS)
  window.startWebNfcReader = async function (onUidCallback, onStatusCallback) {
    if (!("NDEFReader" in window)) {
      throw new Error("Browser ini belum mendukung Web NFC. Gunakan Google Chrome di HP Android (dengan NFC aktif) atau gunakan USB NFC Reader di PC.");
    }
    const ctrl = new AbortController();
    const ndef = new NDEFReader();
    await ndef.scan({ signal: ctrl.signal });
    if (onStatusCallback) onStatusCallback("NFC HP Aktif — Tempelkan kartu ke belakang HP...");

    let lastUid = "";
    let lastTime = 0;

    ndef.addEventListener("reading", (event) => {
      const uid = window.normalizeNfcUid(event.serialNumber || "");
      if (!uid) return;
      const now = Date.now();
      // Debounce 1.8 detik agar tidak terbaca berkali-kali dalam satu tempelan
      if (uid === lastUid && (now - lastTime) < 1800) return;
      lastUid = uid;
      lastTime = now;
      if (onUidCallback) onUidCallback(uid);
    }, { signal: ctrl.signal });

    ndef.addEventListener("readingerror", () => {
      if (onStatusCallback) onStatusCallback("Kartu kurang pas, coba tempelkan ulang...");
    }, { signal: ctrl.signal });

    return ctrl;
  };


  // ==================== BACKUP EXCEL (.XLSX) SEKOLAH KE GOOGLE DRIVE BRIDGE (v6.1) ====================
  window.kirimBackupXlsxKeDrive = async function ({ sekolah, sheetsObj, tahunAjaran }) {
    if (!window.XLSX) throw new Error("Library Excel (SheetJS) belum termuat.");
    const { data: sys } = await window.sb
      .from("pengaturan_sistem")
      .select("drive_bridge_url, drive_root_folder_id")
      .eq("id", 1)
      .single();

    if (!sys || !sys.drive_bridge_url || !sys.drive_root_folder_id) {
      throw new Error("URL Google Drive Bridge atau ID Folder Induk belum diatur di menu 'Tampilan, Logo & Google Drive'.");
    }

    const wb = window.XLSX.utils.book_new();
    Object.keys(sheetsObj).forEach(sheetName => {
      const rows = sheetsObj[sheetName] && sheetsObj[sheetName].length ? sheetsObj[sheetName] : [{ info: "Belum ada data" }];
      const ws = window.XLSX.utils.json_to_sheet(rows);
      window.XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
    });

    const base64Data = window.XLSX.write(wb, { bookType: "xlsx", type: "base64" });
    const now = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}_${pad(now.getHours())}-${pad(now.getMinutes())}`;
    const taClean = String(tahunAjaran || "TA").replace(/[\/\s]+/g, "-");
    const safeName = String(sekolah.nama_sekolah || sekolah.npsn || "Sekolah").replace(/[\\/:*?"<>|\s]+/g, "_");
    const fileName = `BACKUP_${safeName}_${taClean}_${stamp}.xlsx`;

    const res = await fetch(sys.drive_bridge_url, {
      method: "POST",
      redirect: "follow",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({
        action: "backup_xlsx",
        rootFolderId: sys.drive_root_folder_id,
        namaSekolah: sekolah.nama_sekolah || sekolah.npsn || "Sekolah",
        fileName: fileName,
        base64Data: base64Data
      })
    });

    const json = await res.json();
    if (!json || !json.sukses) {
      throw new Error(json?.pesan || "Gagal mengirim file backup ke Google Drive.");
    }
    return json;
  };



  // ==================== FETCH ALL ROWS (> 1000 / 3000+ BARIS) & BATCH INSERT (v7.5) ====================
  // Mengatasi batas bawaan PostgREST/Supabase (1000 baris per request) dengan pengambilan bertahap (.range)
  window.fetchAllRows = async function (buildQueryFn, batchSize = 1000, maxRows = 50000) {
    const all = [];
    let from = 0;
    while (from < maxRows) {
      const { data, error } = await buildQueryFn().range(from, from + batchSize - 1);
      if (error) throw error;
      if (!data || !data.length) break;
      all.push(...data);
      if (data.length < batchSize) break;
      from += batchSize;
    }
    return all;
  };

  // Insert massal bertahap (per 300 baris) agar upload Excel > 3000 baris tidak timeout / gagal payload
  window.insertInBatches = async function (tableName, rows, chunkSize = 300, onProgress = null) {
    let inserted = 0;
    const total = rows.length;
    for (let i = 0; i < total; i += chunkSize) {
      const chunk = rows.slice(i, i + chunkSize);
      const { error } = await window.sb.from(tableName).insert(chunk);
      if (error) throw error;
      inserted += chunk.length;
      if (typeof onProgress === "function") onProgress(inserted, total);
    }
    return inserted;
  };

  // ==================== PAGINATION HELPER (10 BARIS PER HALAMAN — v7.2) ====================
  window.renderPaginationBar = function (containerId, totalItems, currentPage, pageSize, callbackName) {
    const el = document.getElementById(containerId);
    if (!el) return;
    if (!totalItems || totalItems <= 0) {
      el.innerHTML = "";
      return;
    }
    const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
    const page = Math.min(Math.max(1, currentPage), totalPages);
    const startIdx = (page - 1) * pageSize + 1;
    const endIdx = Math.min(totalItems, page * pageSize);

    let btns = `<button type="button" class="page-btn" ${page <= 1 ? 'disabled' : ''} onclick="${callbackName}(${page - 1})">&laquo; Prev</button>`;

    const maxVisible = 5;
    let startP = Math.max(1, page - 2);
    let endP = Math.min(totalPages, startP + maxVisible - 1);
    if (endP - startP < maxVisible - 1) startP = Math.max(1, endP - maxVisible + 1);

    if (startP > 1) {
      btns += `<button type="button" class="page-btn" onclick="${callbackName}(1)">1</button>`;
      if (startP > 2) btns += `<span style="padding:0 4px;color:#64748b;">...</span>`;
    }
    for (let p = startP; p <= endP; p++) {
      btns += `<button type="button" class="page-btn ${p === page ? 'active' : ''}" onclick="${callbackName}(${p})">${p}</button>`;
    }
    if (endP < totalPages) {
      if (endP < totalPages - 1) btns += `<span style="padding:0 4px;color:#64748b;">...</span>`;
      btns += `<button type="button" class="page-btn" onclick="${callbackName}(${totalPages})">${totalPages}</button>`;
    }

    btns += `<button type="button" class="page-btn" ${page >= totalPages ? 'disabled' : ''} onclick="${callbackName}(${page + 1})">Next &raquo;</button>`;

    el.innerHTML = `
      <div class="pagination-bar">
        <div class="page-info">Menampilkan ${startIdx}–${endIdx} dari ${totalItems} data (Halaman ${page} / ${totalPages})</div>
        <div class="page-controls">${btns}</div>
      </div>`;
  };


  // ==================== SORTING NATURAL MASTER MATERI (SESUAI URUTAN EXCEL & BAB — v7.7) ====================
  window.parseBabOrder = function (babStr) {
    const s = String(babStr || "").trim();
    if (!s) return { num: 999999, raw: "" };
    const m = s.match(/\d+/);
    if (m) return { num: parseInt(m[0], 10), raw: s.toLowerCase() };
    // Dukungan angka Romawi sederhana (I - XX)
    const romanMatch = s.match(/\b(XX|XIX|XVIII|XVII|XVI|XV|XIV|XIII|XII|XI|X|IX|VIII|VII|VI|V|IV|III|II|I)\b/i);
    if (romanMatch) {
      const rMap = { I:1, II:2, III:3, IV:4, V:5, VI:6, VII:7, VIII:8, IX:9, X:10, XI:11, XII:12, XIII:13, XIV:14, XV:15, XVI:16, XVII:17, XVIII:18, XIX:19, XX:20 };
      const val = rMap[romanMatch[1].toUpperCase()];
      if (val) return { num: val, raw: s.toLowerCase() };
    }
    return { num: 999998, raw: s.toLowerCase() };
  };

  window.sortMasterMateri = function (list) {
    return (list || []).slice().sort((a, b) => {
      // 1. Kelas (numerik: 1, 2, 3, 4, 5, 6)
      const kA = parseInt(String(a.kelas || "").match(/\d+/)?.[0] || "99", 10);
      const kB = parseInt(String(b.kelas || "").match(/\d+/)?.[0] || "99", 10);
      if (kA !== kB) return kA - kB;

      // 2. Mata Pelajaran (alfabetis konsisten)
      const mCmp = String(a.mata_pelajaran || "").localeCompare(String(b.mata_pelajaran || ""), "id", { sensitivity: "base" });
      if (mCmp !== 0) return mCmp;

      // 3. Bab (natural numeric: Bab 1 kumpul dengan Bab 1, Bab 2 dengan Bab 2, dst.)
      const babA = window.parseBabOrder(a.bab);
      const babB = window.parseBabOrder(b.bab);
      if (babA.num !== babB.num) return babA.num - babB.num;
      if (babA.raw !== babB.raw) return babA.raw.localeCompare(babB.raw, "id", { numeric: true });

      // 4. Urutan baris persis dari Excel (kolom urutan)
      const uA = Number(a.urutan) > 0 ? Number(a.urutan) : 9999999;
      const uB = Number(b.urutan) > 0 ? Number(b.urutan) : 9999999;
      if (uA !== uB) return uA - uB;

      // 5. Waktu input (created_at ascending)
      const tA = String(a.created_at || "");
      const tB = String(b.created_at || "");
      if (tA !== tB) return tA.localeCompare(tB);

      return String(a.id || "").localeCompare(String(b.id || ""));
    });
  };

  // ==================== FORMATTER MARKDOWN AI -> HTML DOKUMEN RESMI RAPI (v7.7) ====================
  window.formatAiMarkdownToHtml = function (rawText) {
    if (!rawText) return "";
    const esc = (s) => String(s || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");

    const inlineFmt = (s) => {
      let t = esc(s);
      // Bold **text** dan __text__
      t = t.replace(/\*\*([^*]+?)\*\*/g, "<strong>$1</strong>");
      t = t.replace(/__([^_]+?)__/g, "<strong>$1</strong>");
      // Italic *text*
      t = t.replace(/(^|[^\*])\*([^\*\n]+?)\*(?!\*)/g, "$1<em>$2</em>");
      // Inline code
      t = t.replace(/`([^`]+)`/g, "<code>$1</code>");
      return t;
    };

    const lines = String(rawText).replace(/\r\n/g, "\n").split("\n");
    const out = [];
    let i = 0;

    const isTableSep = (line) => /^\s*\|?[\s:\-]+(\|[\s:\-]+)+\|?\s*$/.test(line);
    const parseTableRow = (line) => {
      let s = line.trim();
      if (s.startsWith("|")) s = s.slice(1);
      if (s.endsWith("|")) s = s.slice(0, -1);
      return s.split("|").map(c => c.trim());
    };

    while (i < lines.length) {
      const line = lines[i];
      const trimmed = line.trim();

      if (!trimmed) { i++; continue; }

      // Horizontal Rule
      if (/^([-*_]){3,}$/.test(trimmed)) {
        out.push(`<hr class="doc-hr" />`);
        i++; continue;
      }

      // Markdown Table
      if (trimmed.includes("|") && i + 1 < lines.length && isTableSep(lines[i + 1])) {
        const headers = parseTableRow(trimmed);
        i += 2;
        const bodyRows = [];
        while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
          if (!isTableSep(lines[i])) bodyRows.push(parseTableRow(lines[i]));
          i++;
        }
        const thead = `<thead><tr>${headers.map(h => `<th>${inlineFmt(h)}</th>`).join("")}</tr></thead>`;
        const tbody = `<tbody>${bodyRows.map(r => `<tr>${headers.map((_, ci) => `<td>${inlineFmt(r[ci] || "")}</td>`).join("")}</tr>`).join("")}</tbody>`;
        out.push(`<table class="doc-table">${thead}${tbody}</table>`);
        continue;
      }

      // Headings (#, ##, ###, ####)
      const hMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
      if (hMatch) {
        const lvl = hMatch[1].length;
        const text = hMatch[2].replace(/#+\s*$/, "").trim();
        if (lvl <= 2) out.push(`<div class="doc-h2">${inlineFmt(text)}</div>`);
        else out.push(`<div class="doc-h3">${inlineFmt(text)}</div>`);
        i++; continue;
      }

      // Heading bergaya huruf besar penuh dengan awalan A. / B. / I. / II. (tanpa #)
      if (/^([A-Z]|I{1,3}|IV|V|VI{0,3}|IX|X)\.\s+[A-Z0-9\s,&/()-]{4,}$/.test(trimmed) && !trimmed.includes(":")) {
        out.push(`<div class="doc-h2">${inlineFmt(trimmed)}</div>`);
        i++; continue;
      }

      // Ordered List (1. ... atau 1) ...)
      if (/^\d+[.)]\s+/.test(trimmed)) {
        const items = [];
        while (i < lines.length && /^\s*\d+[.)]\s+/.test(lines[i])) {
          items.push(lines[i].replace(/^\s*\d+[.)]\s+/, "").trim());
          i++;
        }
        out.push(`<ol class="doc-list">${items.map(it => `<li>${inlineFmt(it)}</li>`).join("")}</ol>`);
        continue;
      }

      // Unordered List (- ... atau * ... atau • ...)
      if (/^[-*•]\s+/.test(trimmed)) {
        const items = [];
        while (i < lines.length && /^\s*[-*•]\s+/.test(lines[i])) {
          items.push(lines[i].replace(/^\s*[-*•]\s+/, "").trim());
          i++;
        }
        out.push(`<ul class="doc-list">${items.map(it => `<li>${inlineFmt(it)}</li>`).join("")}</ul>`);
        continue;
      }

      // Paragraf biasa
      out.push(`<p class="doc-p">${inlineFmt(trimmed)}</p>`);
      i++;
    }

    return `<div class="doc-formatted">${out.join("")}</div>`;
  };


  // ==================== HELPER HARI MINGGU, HARI LIBUR & MULTI-MAPEL (v7.8) ====================
  window.isHariMingguISO = function (dateStr) {
    if (!dateStr || !/^\d{4}-\d{2}-\d{2}/.test(String(dateStr))) return false;
    const parts = String(dateStr).slice(0, 10).split("-");
    const d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
    return d.getDay() === 0;
  };

  window.getStatusLiburTanggal = function (dateStr, kelasAktif, liburList) {
    const tgl = String(dateStr || "").slice(0, 10);
    if (!tgl) return { libur: false, jenis: "", alasan: "" };
    if (window.isHariMingguISO(tgl)) {
      return { libur: true, jenis: "minggu", alasan: "Hari Minggu (Absensi tidak dihitung)" };
    }
    const klsClean = String(kelasAktif || "").trim().toUpperCase();
    const rec = (liburList || []).find(l => String(l.tanggal || "").slice(0, 10) === tgl);
    if (rec) {
      if (rec.semua_kelas === true) {
        return { libur: true, jenis: "libur", alasan: rec.keterangan || "Absensi dimatikan Admin Sekolah" };
      }
      const listK = Array.isArray(rec.kelas_list) ? rec.kelas_list.map(x => String(x || "").trim().toUpperCase()) : [];
      if (!klsClean || listK.includes(klsClean)) {
        return { libur: true, jenis: "libur", alasan: rec.keterangan || "Absensi dimatikan Admin Sekolah" };
      }
    }
    return { libur: false, jenis: "", alasan: "" };
  };

  window.parseMultiMapel = function (rawStr) {
    const arr = String(rawStr || "").split(/[,;]+/).map(x => x.trim()).filter(Boolean);
    const seen = new Set();
    const out = [];
    arr.forEach(m => {
      const k = m.toLowerCase();
      if (!seen.has(k)) { seen.add(k); out.push(m); }
    });
    return out;
  };

})();
