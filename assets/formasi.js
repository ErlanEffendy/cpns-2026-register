(() => {
  const form = document.querySelector("[data-formation-filters]");
  const results = document.querySelector("[data-formation-results]");
  const status = document.querySelector("[data-formation-status]");
  const pager = document.querySelector("[data-formation-pager]");
  const dialog = document.querySelector("[data-formation-dialog]");
  const detail = document.querySelector("[data-formation-detail]");

  if (!form || !results || !status || !pager || !dialog || !detail) return;

  const q = document.getElementById("q");
  const instansi = document.getElementById("instansi");
  const jenis = document.getElementById("jenis");
  const pendidikan = document.getElementById("pendidikan");
  const lokasi = document.getElementById("lokasi");
  const jenjang = document.getElementById("jenjang");
  const quotaMin = document.getElementById("quota_min");
  const gajiMin = document.getElementById("gaji_min");
  const usia = document.getElementById("usia");
  const sortSelect = document.getElementById("sort");
  const summary = document.querySelector("[data-formation-summary]");
  const chips = document.querySelector("[data-formation-chips]");
  const exportButton = document.querySelector("[data-formation-export]");
  const copyButton = document.querySelector("[data-formation-copy]");
  const prev = document.querySelector("[data-page-prev]");
  const next = document.querySelector("[data-page-next]");
  const pageLabel = document.querySelector("[data-page-label]");
  const close = document.querySelector("[data-dialog-close]");

  const LEVEL_ORDER = ["S-3", "S-2", "S-1", "D-IV", "D-III", "D-II", "D-I", "SLTA", "SMA", "SMK", "PROFESI"];
  const LEVEL_PATTERN = /(S-3|S-2|S-1|D-IV|D-III|D-II|D-I|SLTA|SMA|SMK|PROFESI)/g;
  const number = new Intl.NumberFormat("id-ID");
  const collator = new Intl.Collator("id", { numeric: true, sensitivity: "base" });

  const state = {
    fields: [],
    labels: [],
    rows: [],
    filtered: [],
    page: 1,
    pageSize: 50,
    sort: "source",
    detailId: null,
    loaded: false,
  };

  function escapeHtml(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function text(value) {
    return String(value == null ? "" : value).trim();
  }

  function setStatus(message, error = false) {
    status.textContent = message;
    status.classList.toggle("state--error", error);
  }

  function levels(value) {
    return new Set((text(value).toUpperCase().match(LEVEL_PATTERN) || []));
  }

  function readUrl() {
    const params = new URLSearchParams(window.location.search);
    if (q) q.value = params.get("q") || "";
    if (instansi) instansi.value = params.get("instansi") || "";
    if (jenis) jenis.value = params.get("jenis") || "";
    if (pendidikan) pendidikan.value = params.get("pendidikan") || "";
    if (lokasi) lokasi.value = params.get("lokasi") || "";
    if (jenjang) jenjang.value = params.get("jenjang") || "";
    if (quotaMin) quotaMin.value = params.get("quota_min") || "";
    if (gajiMin) gajiMin.value = params.get("gaji_min") || "";
    if (usia) usia.value = params.get("usia") || "";
    const requestedSort = params.get("sort") || "source";
    state.sort = ["source", "instansi", "jabatan", "quota", "salary", "age"].includes(requestedSort)
      ? requestedSort
      : "source";
    if (sortSelect) sortSelect.value = state.sort;
    state.detailId = params.get("id") || null;
    state.page = Math.max(1, Number(params.get("page") || 1) || 1);
  }

  function writeUrl() {
    const params = new URLSearchParams();
    if (q && q.value.trim()) params.set("q", q.value.trim());
    if (instansi && instansi.value) params.set("instansi", instansi.value);
    if (jenis && jenis.value) params.set("jenis", jenis.value);
    if (pendidikan && pendidikan.value.trim()) params.set("pendidikan", pendidikan.value.trim());
    if (lokasi && lokasi.value.trim()) params.set("lokasi", lokasi.value.trim());
    if (jenjang && jenjang.value) params.set("jenjang", jenjang.value);
    if (quotaMin && quotaMin.value) params.set("quota_min", quotaMin.value);
    if (gajiMin && gajiMin.value) params.set("gaji_min", gajiMin.value);
    if (usia && usia.value) params.set("usia", usia.value);
    if (state.sort !== "source") params.set("sort", state.sort);
    if (state.detailId) params.set("id", state.detailId);
    if (state.page > 1) params.set("page", String(state.page));
    const query = params.toString();
    const url = window.location.pathname + (query ? "?" + query : "");
    window.history.replaceState(null, "", url);
  }

  function populate() {
    const instansiValues = Array.from(new Set(state.rows.map((row) => text(row[1])).filter(Boolean))).sort((a, b) => collator.compare(a, b));
    const jenisValues = Array.from(new Set(state.rows.map((row) => text(row[3])).filter(Boolean))).sort((a, b) => collator.compare(a, b));
    const levelCounts = new Map();
    state.rows.forEach((row) => {
      levels(row[6]).forEach((level) => levelCounts.set(level, (levelCounts.get(level) || 0) + 1));
    });

    if (instansi) {
      const current = instansi.value;
      instansi.innerHTML = '<option value="">Semua instansi</option>' + instansiValues.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`).join("");
      instansi.value = current;
    }
    if (jenis) {
      const current = jenis.value;
      jenis.innerHTML = '<option value="">Semua jenis</option>' + jenisValues.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`).join("");
      jenis.value = current;
    }
    if (jenjang) {
      const current = jenjang.value;
      const options = LEVEL_ORDER.filter((level) => levelCounts.has(level));
      jenjang.innerHTML = '<option value="">Semua jenjang</option>' + options.map((level) => `<option value="${level}">${level} (${number.format(levelCounts.get(level))})</option>`).join("");
      jenjang.value = current;
    }
  }

  function matches(row) {
    const term = text(q && q.value).toLowerCase();
    if (term) {
      const haystack = [row[1], row[4], row[5], row[6], row[13]].map(text).join(" ").toLowerCase();
      if (!haystack.includes(term)) return false;
    }
    if (instansi && instansi.value && text(row[1]) !== instansi.value) return false;
    if (jenis && jenis.value && text(row[3]) !== jenis.value) return false;
    if (pendidikan && text(pendidikan.value) && !text(row[6]).toLowerCase().includes(text(pendidikan.value).toLowerCase())) return false;
    if (lokasi && text(lokasi.value) && !text(row[5]).toLowerCase().includes(text(lokasi.value).toLowerCase())) return false;
    if (jenjang && jenjang.value && !levels(row[6]).has(jenjang.value)) return false;
    if (quotaMin && quotaMin.value && (Number(row[7]) || 0) < Number(quotaMin.value)) return false;
    if (gajiMin && gajiMin.value && (Number(row[10]) || 0) < Number(gajiMin.value) * 1000000) return false;
    if (usia && usia.value) {
      const age = Number(usia.value);
      if (!Number.isFinite(age) || age < (Number(row[8]) || 0) || age > (Number(row[9]) || 0)) return false;
    }
    return true;
  }

  function sortedRows(rows) {
    if (state.sort === "source") return rows;
    const copy = rows.slice();
    copy.sort((a, b) => {
      if (state.sort === "instansi") return collator.compare(text(a[1]), text(b[1])) || collator.compare(text(a[4]), text(b[4]));
      if (state.sort === "jabatan") return collator.compare(text(a[4]), text(b[4])) || collator.compare(text(a[1]), text(b[1]));
      if (state.sort === "quota") return (Number(b[7]) || 0) - (Number(a[7]) || 0) || collator.compare(text(a[1]), text(b[1]));
      if (state.sort === "salary") return (Number(b[10]) || 0) - (Number(a[10]) || 0) || collator.compare(text(a[1]), text(b[1]));
      if (state.sort === "age") return (Number(a[9]) || 0) - (Number(b[9]) || 0) || collator.compare(text(a[1]), text(b[1]));
      return 0;
    });
    return copy;
  }

  function detailRows(row) {
    return state.labels.map((label, index) => {
      let value = row[index];
      if (value === null || value === undefined || value === "") value = "Tidak tersedia";
      if (index === 6 && value !== "Tidak tersedia") {
        const parts = listParts(value);
        const items = parts.map((part) => `<li>${escapeHtml(part)}</li>`).join("");
        return `<dt>${escapeHtml(label)}</dt><dd><ul class="detail-list">${items}</ul></dd>`;
      }
      if (index === 7 || index === 8 || index === 9 || index === 10 || index === 11 || index === 16 || index === 17 || index === 18) {
        const numeric = Number(value);
        value = Number.isFinite(numeric) ? number.format(numeric) : value;
      }
      return `<dt>${escapeHtml(label)}</dt><dd>${escapeHtml(value)}</dd>`;
    }).join("");
  }

  function openDetail(index) {
    const row = state.rows[index];
    if (!row) return;
    state.detailId = text(row[15]);
    detail.innerHTML = `<dl>${detailRows(row)}</dl>`;
    if (typeof dialog.showModal === "function") dialog.showModal();
    writeUrl();
  }

  function closeDetail() {
    if (dialog.open) dialog.close();
  }

  function shortText(value, limit = 96) {
    const v = text(value);
    if (v.length <= limit) return v;
    const cut = v.slice(0, limit);
    const split = cut.includes(" ") ? cut.slice(0, cut.lastIndexOf(" ")) : cut;
    return split.replace(/[ ,;|]+$/, "") + "…";
  }

  function listParts(value) {
    return text(value).split("|").map((part) => part.trim()).filter(Boolean);
  }

  function summaryList(value, count = 2) {
    const parts = listParts(value);
    if (!parts.length) return "";
    let out = parts.slice(0, count).join(" / ");
    if (parts.length > count) out += " · +" + (parts.length - count);
    return shortText(out, 100);
  }

  function unitPath(value, parent, limit = 90) {
    let parts = listParts(value);
    if (parts.length > 1 && parts[0] === text(parent)) parts = parts.slice(1);
    return shortText(parts.join(" | "), limit);
  }

  function educationCell(value, index) {
    const parts = listParts(value);
    if (!parts.length) return "";
    const preview = parts.slice(0, 2).map(escapeHtml).join(" / ");
    if (parts.length <= 2) return `<span class="education-preview">${preview}</span>`;
    return `<span class="education-preview" title="${escapeHtml(parts.join(" | "))}">${preview}</span> <button class="inline-more" type="button" data-detail-index="${index}" aria-label="Lihat ${parts.length} jurusan">+${parts.length - 2} jurusan</button>`;
  }

  function ariaSort(key) {
    if (state.sort !== key) return "";
    return key === "quota" || key === "salary" ? "descending" : "ascending";
  }

  function renderSummary(rows) {
    if (!summary) return;
    const quota = rows.reduce((total, row) => total + (Number(row[7]) || 0), 0);
    const salaries = rows.map((row) => Number(row[10])).filter((value) => Number.isFinite(value) && value > 0);
    const instansiCount = new Set(rows.map((row) => text(row[1])).filter(Boolean)).size;
    const salaryText = salaries.length
      ? `Rp${number.format(Math.min(...salaries))} - Rp${number.format(Math.max(...salaries))}`
      : "Tidak tersedia";
    summary.innerHTML = [
      `<span><b>${number.format(rows.length)}</b> formasi</span>`,
      `<span><b>${number.format(quota)}</b> kuota</span>`,
      `<span>Gaji ${escapeHtml(salaryText)}</span>`,
      `<span><b>${number.format(instansiCount)}</b> instansi</span>`,
    ].join(" ");
    summary.hidden = false;
  }

  function renderChips() {
    if (!chips) return;
    const defs = [];
    if (q && q.value.trim()) defs.push(["q", `Cari: ${q.value.trim()}`]);
    if (instansi && instansi.value) defs.push(["instansi", `Instansi: ${instansi.value}`]);
    if (jenis && jenis.value) defs.push(["jenis", `Jenis: ${jenis.value}`]);
    if (pendidikan && pendidikan.value.trim()) defs.push(["pendidikan", `Pendidikan: ${pendidikan.value.trim()}`]);
    if (lokasi && lokasi.value.trim()) defs.push(["lokasi", `Lokasi: ${lokasi.value.trim()}`]);
    if (jenjang && jenjang.value) defs.push(["jenjang", `Jenjang: ${jenjang.value}`]);
    if (quotaMin && quotaMin.value) defs.push(["quota_min", `Kuota min: ${quotaMin.value}`]);
    if (gajiMin && gajiMin.value) defs.push(["gaji_min", `Gaji min: Rp${gajiMin.value} juta`]);
    if (usia && usia.value) defs.push(["usia", `Usia: ${usia.value} tahun`]);
    chips.innerHTML = defs.map(([key, label]) => `<button class="chip" type="button" data-clear="${key}">${escapeHtml(label)} <span aria-hidden="true">×</span></button>`).join("");
    chips.hidden = defs.length === 0;
  }

  function render() {
    const total = state.filtered.length;
    const pages = Math.max(1, Math.ceil(total / state.pageSize));
    state.page = Math.min(Math.max(1, state.page), pages);
    const start = (state.page - 1) * state.pageSize;
    const rows = state.filtered.slice(start, start + state.pageSize);

    if (total === 0) {
      results.innerHTML = '<p class="state">Tidak ada formasi yang cocok. Ubah kata kunci atau filter.</p>';
      setStatus("0 formasi cocok.");
      renderSummary(state.filtered);
      renderChips();
      pager.hidden = true;
      writeUrl();
      return;
    }

    const body = rows.map((row) => {
      const index = state.rows.indexOf(row);
      return `<tr>
        <td>${escapeHtml(row[1])}</td>
        <td>${escapeHtml(shortText(row[4], 60))}</td>
        <td>${escapeHtml(unitPath(row[5], row[1], 80))}</td>
        <td>${educationCell(row[6], index)}</td>
        <td>${escapeHtml(row[3])}</td>
        <td class="num">${escapeHtml(number.format(Number(row[7]) || 0))}</td>
        <td class="num">${escapeHtml(text(row[8]) + " - " + text(row[9]))}</td>
        <td class="num">${escapeHtml(row[12] || "")}</td>
        <td><button class="link-button" type="button" data-detail-index="${index}">Detail</button></td>
      </tr>`;
    }).join("");

    results.innerHTML = `<div class="table-scroll"><table class="data formation-table">
      <caption class="visually-hidden">Formasi CPNS 2026</caption>
      <thead><tr><th scope="col"${ariaSort("instansi") ? ` aria-sort="${ariaSort("instansi")}"` : ""}><button class="sort-button" type="button" data-sort="instansi">Instansi</button></th><th scope="col"${ariaSort("jabatan") ? ` aria-sort="${ariaSort("jabatan")}"` : ""}><button class="sort-button" type="button" data-sort="jabatan">Jabatan</button></th><th scope="col">Unit kerja</th><th scope="col">Pendidikan</th><th scope="col">Jenis</th><th scope="col" class="num"${ariaSort("quota") ? ` aria-sort="${ariaSort("quota")}"` : ""}><button class="sort-button" type="button" data-sort="quota">Jumlah</button></th><th scope="col" class="num"${ariaSort("age") ? ` aria-sort="${ariaSort("age")}"` : ""}><button class="sort-button" type="button" data-sort="age">Usia</button></th><th scope="col" class="num"${ariaSort("salary") ? ` aria-sort="${ariaSort("salary")}"` : ""}><button class="sort-button" type="button" data-sort="salary">Gaji</button></th><th scope="col"></th></tr></thead>
      <tbody>${body}</tbody>
    </table></div>`;

    if (sortSelect) sortSelect.value = state.sort;
    setStatus(`Menampilkan ${number.format(start + 1)} sampai ${number.format(Math.min(start + state.pageSize, total))} dari ${number.format(total)} formasi.`);
    renderSummary(state.filtered);
    renderChips();
    pageLabel.textContent = `Halaman ${number.format(state.page)} dari ${number.format(pages)}`;
    prev.disabled = state.page <= 1;
    next.disabled = state.page >= pages;
    pager.hidden = false;
    writeUrl();
  }

  function apply(resetPage = true) {
    if (!state.loaded) return;
    if (resetPage) state.page = 1;
    state.filtered = sortedRows(state.rows.filter(matches));
    render();
  }

  let timer = null;
  function delayedApply() {
    window.clearTimeout(timer);
    timer = window.setTimeout(() => apply(true), 180);
  }

  function clearFilter(key) {
    const field = document.getElementById(key);
    if (field) field.value = "";
    apply(true);
  }

  function csvCell(value) {
    const raw = value == null ? "" : String(value);
    return '"' + raw.replace(/"/g, '""') + '"';
  }

  function exportCsv() {
    if (!state.filtered.length) {
      setStatus("Tidak ada hasil untuk diunduh.", true);
      return;
    }
    const lines = [state.labels.map(csvCell).join(",")];
    state.filtered.forEach((row) => lines.push(row.map(csvCell).join(",")));
    const blob = new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "formasi-cpns-2026-filter.csv";
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatus(`Mengunduh ${number.format(state.filtered.length)} formasi hasil filter.`);
  }

  async function copyLink() {
    const url = window.location.href;
    try {
      await navigator.clipboard.writeText(url);
      setStatus("Tautan tampilan ini disalin.");
    } catch {
      window.prompt("Salin tautan ini:", url);
    }
  }

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    apply(true);
  });

  form.addEventListener("reset", () => {
    state.sort = "source";
    if (sortSelect) sortSelect.value = "source";
    window.setTimeout(() => apply(true), 0);
  });

  [q, pendidikan, lokasi, quotaMin, gajiMin, usia].forEach((input) => {
    if (input) input.addEventListener("input", delayedApply);
  });
  [instansi, jenis, jenjang].forEach((select) => {
    if (select) select.addEventListener("change", () => apply(true));
  });
  if (sortSelect) {
    sortSelect.addEventListener("change", () => {
      state.sort = sortSelect.value;
      apply(true);
    });
  }

  if (chips) {
    chips.addEventListener("click", (event) => {
      const button = event.target.closest("[data-clear]");
      if (!button) return;
      clearFilter(button.getAttribute("data-clear"));
    });
  }

  if (exportButton) exportButton.addEventListener("click", exportCsv);
  if (copyButton) copyButton.addEventListener("click", copyLink);

  prev.addEventListener("click", () => {
    state.page = Math.max(1, state.page - 1);
    render();
    window.scrollTo({ top: results.getBoundingClientRect().top + window.scrollY - 80, behavior: "auto" });
  });

  next.addEventListener("click", () => {
    state.page += 1;
    render();
    window.scrollTo({ top: results.getBoundingClientRect().top + window.scrollY - 80, behavior: "auto" });
  });

  results.addEventListener("click", (event) => {
    const sortButton = event.target.closest("[data-sort]");
    if (sortButton) {
      state.sort = sortButton.getAttribute("data-sort");
      apply(true);
      return;
    }
    const button = event.target.closest("[data-detail-index]");
    if (!button) return;
    openDetail(Number(button.getAttribute("data-detail-index")));
  });

  close.addEventListener("click", closeDetail);
  dialog.addEventListener("close", () => {
    state.detailId = null;
    writeUrl();
  });
  dialog.addEventListener("click", (event) => {
    if (event.target === dialog) closeDetail();
  });

  fetch("data/formations.json")
    .then((response) => {
      if (!response.ok) throw new Error("HTTP " + response.status);
      return response.json();
    })
    .then((payload) => {
      state.fields = payload.fields;
      state.labels = payload.labels;
      state.rows = payload.rows;
      state.loaded = true;
      populate();
      readUrl();
      apply(false);
      if (state.detailId) {
        const index = state.rows.findIndex((row) => text(row[15]) === state.detailId);
        if (index >= 0) openDetail(index);
        else {
          state.detailId = null;
          writeUrl();
        }
      }
    })
    .catch(() => {
      setStatus("Data penuh tidak dapat dimuat. Tabel awal tetap tersedia; unduh CSV untuk seluruh data.", true);
      pager.hidden = true;
    });
})();
