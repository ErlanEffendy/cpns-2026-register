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
  const prev = document.querySelector("[data-page-prev]");
  const next = document.querySelector("[data-page-next]");
  const pageLabel = document.querySelector("[data-page-label]");
  const close = document.querySelector("[data-dialog-close]");

  const state = {
    fields: [],
    labels: [],
    rows: [],
    filtered: [],
    page: 1,
    pageSize: 50,
    loaded: false,
  };

  const number = new Intl.NumberFormat("id-ID");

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

  function readUrl() {
    const params = new URLSearchParams(window.location.search);
    if (q) q.value = params.get("q") || "";
    if (instansi) instansi.value = params.get("instansi") || "";
    if (jenis) jenis.value = params.get("jenis") || "";
    if (pendidikan) pendidikan.value = params.get("pendidikan") || "";
    if (lokasi) lokasi.value = params.get("lokasi") || "";
    state.page = Math.max(1, Number(params.get("page") || 1) || 1);
  }

  function writeUrl() {
    const params = new URLSearchParams();
    if (q && q.value.trim()) params.set("q", q.value.trim());
    if (instansi && instansi.value) params.set("instansi", instansi.value);
    if (jenis && jenis.value) params.set("jenis", jenis.value);
    if (pendidikan && pendidikan.value.trim()) params.set("pendidikan", pendidikan.value.trim());
    if (lokasi && lokasi.value.trim()) params.set("lokasi", lokasi.value.trim());
    if (state.page > 1) params.set("page", String(state.page));
    const query = params.toString();
    const url = window.location.pathname + (query ? "?" + query : "");
    window.history.replaceState(null, "", url);
  }

  function populate() {
    const instansiValues = Array.from(new Set(state.rows.map((row) => text(row[1])).filter(Boolean))).sort((a, b) => a.localeCompare(b, "id"));
    const jenisValues = Array.from(new Set(state.rows.map((row) => text(row[3])).filter(Boolean))).sort((a, b) => a.localeCompare(b, "id"));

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
    return true;
  }

  function detailRows(row) {
    return state.labels.map((label, index) => {
      let value = row[index];
      if (value === null || value === undefined || value === "") value = "Tidak tersedia";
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
    detail.innerHTML = `<dl>${detailRows(row)}</dl>`;
    if (typeof dialog.showModal === "function") dialog.showModal();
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

  function render() {
    const total = state.filtered.length;
    const pages = Math.max(1, Math.ceil(total / state.pageSize));
    state.page = Math.min(Math.max(1, state.page), pages);
    const start = (state.page - 1) * state.pageSize;
    const rows = state.filtered.slice(start, start + state.pageSize);

    if (total === 0) {
      results.innerHTML = '<p class="state">Tidak ada formasi yang cocok. Ubah kata kunci atau filter.</p>';
      setStatus("0 formasi cocok.");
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
        <td>${escapeHtml(summaryList(row[6], 2))}</td>
        <td>${escapeHtml(row[3])}</td>
        <td class="num">${escapeHtml(number.format(Number(row[7]) || 0))}</td>
        <td class="num">${escapeHtml(text(row[8]) + " - " + text(row[9]))}</td>
        <td class="num">${escapeHtml(row[12] || "")}</td>
        <td><button class="link-button" type="button" data-detail-index="${index}">Detail</button></td>
      </tr>`;
    }).join("");

    results.innerHTML = `<div class="table-scroll"><table class="data formation-table">
      <caption class="visually-hidden">Formasi CPNS 2026</caption>
      <thead><tr><th scope="col">Instansi</th><th scope="col">Jabatan</th><th scope="col">Unit kerja</th><th scope="col">Pendidikan</th><th scope="col">Jenis</th><th scope="col" class="num">Jumlah</th><th scope="col" class="num">Usia</th><th scope="col" class="num">Gaji</th><th scope="col"></th></tr></thead>
      <tbody>${body}</tbody>
    </table></div>`;

    setStatus(`Menampilkan ${number.format(start + 1)} sampai ${number.format(Math.min(start + state.pageSize, total))} dari ${number.format(total)} formasi.`);
    pageLabel.textContent = `Halaman ${number.format(state.page)} dari ${number.format(pages)}`;
    prev.disabled = state.page <= 1;
    next.disabled = state.page >= pages;
    pager.hidden = false;
    writeUrl();
  }

  function apply(resetPage = true) {
    if (!state.loaded) return;
    if (resetPage) state.page = 1;
    state.filtered = state.rows.filter(matches);
    render();
  }

  let timer = null;
  function delayedApply() {
    window.clearTimeout(timer);
    timer = window.setTimeout(() => apply(true), 180);
  }

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    apply(true);
  });

  form.addEventListener("reset", () => {
    window.setTimeout(() => apply(true), 0);
  });

  [q, pendidikan, lokasi].forEach((input) => {
    if (input) input.addEventListener("input", delayedApply);
  });
  [instansi, jenis].forEach((select) => {
    if (select) select.addEventListener("change", () => apply(true));
  });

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
    const button = event.target.closest("[data-detail-index]");
    if (!button) return;
    openDetail(Number(button.getAttribute("data-detail-index")));
  });

  close.addEventListener("click", () => dialog.close());
  dialog.addEventListener("click", (event) => {
    if (event.target === dialog) dialog.close();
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
    })
    .catch(() => {
      setStatus("Data penuh tidak dapat dimuat. Tabel awal tetap tersedia; unduh CSV untuk seluruh data.", true);
      pager.hidden = true;
    });
})();
