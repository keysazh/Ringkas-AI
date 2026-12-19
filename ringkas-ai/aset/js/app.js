// Ringkas AI - interaksi frontend
(function () {
  const $ = (id) => document.getElementById(id);

  // Tombol salin (halaman ringkas & detail)
  function pasangSalin(tombol, ambilTeks) {
    if (!tombol) return;
    tombol.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText(ambilTeks());
        const awal = tombol.textContent;
        tombol.textContent = "✓ Tersalin";
        setTimeout(() => (tombol.textContent = awal), 1500);
      } catch (e) {
        alert("Gagal menyalin. Salin manual.");
      }
    });
  }

  // Halaman detail
  if ($("btn-salin") && $("isi") && !$("btn-ringkas")) {
    pasangSalin($("btn-salin"), () => $("isi").innerText);
  }

  // Halaman Ringkas AI
  const btn = $("btn-ringkas");
  if (!btn) return;

  const teks = $("teks");
  const hitung = $("hitung");
  const err = $("error");

  const tampilError = (pesan) => {
    err.textContent = pesan;
    err.classList.remove("hidden");
  };

  teks.addEventListener("input", () => (hitung.textContent = teks.value.length.toLocaleString("id-ID")));

  // ===== Unggah file =====
  const dz = $("dropzone");
  const fileInput = $("file-input");

  function tampilFile(f) {
    if (f) {
      $("file-nama").textContent = f.name;
      $("file-ukuran").textContent = "(" + Math.max(1, Math.round(f.size / 1024)) + " KB)";
    }
    $("dz-kosong").classList.toggle("hidden", !!f);
    $("dz-info").classList.toggle("hidden", !f);
  }

  async function unggah(file) {
    err.classList.add("hidden");
    if (file.size > 5 * 1024 * 1024) {
      tampilError("Ukuran file maksimal 5 MB.");
      return;
    }
    tampilFile(file);
    const fd = new FormData();
    fd.append("file", file);
    try {
      const res = await fetch("/api/ekstrak", { method: "POST", body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Gagal membaca file.");
      teks.value = data.teks;
      teks.dispatchEvent(new Event("input"));
      if (!$("judul").value) $("judul").value = file.name.replace(/\.[^.]+$/, "");
      if (data.dipotong) tampilError("Teks file melebihi batas paket, jadi dipotong otomatis.");
    } catch (e) {
      tampilError(e.message);
      fileInput.value = "";
      tampilFile(null);
    }
  }

  if (dz) {
    dz.addEventListener("click", (e) => {
      if (e.target === fileInput || e.target.id === "btn-hapus-file") return;
      fileInput.click();
    });
    fileInput.addEventListener("change", () => {
      if (fileInput.files[0]) unggah(fileInput.files[0]);
    });
    ["dragover", "dragenter"].forEach((ev) =>
      dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("drag"); }));
    ["dragleave", "drop"].forEach((ev) =>
      dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("drag"); }));
    dz.addEventListener("drop", (e) => {
      if (e.dataTransfer.files[0]) unggah(e.dataTransfer.files[0]);
    });
    $("btn-hapus-file").addEventListener("click", (e) => {
      e.stopPropagation();
      fileInput.value = "";
      tampilFile(null);
    });
  }

  // ===== Bersihkan =====
  $("btn-bersih").addEventListener("click", () => {
    teks.value = "";
    $("judul").value = "";
    hitung.textContent = "0";
    if (fileInput) { fileInput.value = ""; tampilFile(null); }
    err.classList.add("hidden");
    $("hasil").classList.add("hidden");
    $("loading").classList.add("hidden");
    $("placeholder").classList.remove("hidden");
  });

  pasangSalin($("btn-salin"), () => $("isi").innerText);

  // ===== Unduh .txt =====
  $("btn-unduh").addEventListener("click", () => {
    const nama = ($("judul").value || "ringkasan").replace(/[\\/:*?"<>|]/g, "_");
    const blob = new Blob([$("isi").innerText], { type: "text/plain;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = nama + ".txt";
    a.click();
    URL.revokeObjectURL(a.href);
  });

  // ===== Ringkas =====
  btn.addEventListener("click", async () => {
    err.classList.add("hidden");
    btn.disabled = true;
    btn.textContent = "Meringkas…";
    $("hasil").classList.add("hidden");
    $("placeholder").classList.add("hidden");
    $("loading").classList.remove("hidden");
    try {
      const res = await fetch("/api/ringkas", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          teks: teks.value,
          judul: $("judul").value,
          panjang: $("panjang").value,
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Terjadi kesalahan.");

      // 1. Info sumber
      $("meta").textContent = `${data.judul} · sisa kuota hari ini: ${data.sisa_kuota}`;

      // 2. Statistik
      const hemat = data.kata_asli ? Math.round((1 - data.kata_ringkas / data.kata_asli) * 100) : 0;
      $("st-asli").textContent = data.kata_asli;
      $("st-ringkas").textContent = data.kata_ringkas;
      $("st-hemat").textContent = Math.max(hemat, 0);

      // 3. Isi ringkasan
      $("isi").textContent = data.ringkasan;

      // 4. Kata kunci
      const kunci = $("kunci");
      kunci.innerHTML = "";
      if (data.kata_kunci.length) {
        data.kata_kunci.forEach((k) => {
          const s = document.createElement("span");
          s.className = "tag";
          s.textContent = k;
          kunci.appendChild(s);
        });
      } else {
        kunci.innerHTML = '<p class="muted">Kata kunci tersedia di paket Pro. <a href="/langganan">Upgrade</a></p>';
      }

      // 5. Aksi
      $("link-detail").href = "/riwayat/" + data.id;
      $("hasil").classList.remove("hidden");
    } catch (e) {
      tampilError(e.message);
      $("placeholder").classList.remove("hidden");
    } finally {
      $("loading").classList.add("hidden");
      btn.disabled = false;
      btn.textContent = "Ringkas Sekarang";
    }
  });
})();