(() => {
  const toggle = document.querySelector(".nav-toggle");
  const nav = document.getElementById("site-nav");

  if (toggle && nav) {
    toggle.addEventListener("click", () => {
      const open = toggle.getAttribute("aria-expanded") === "true";
      toggle.setAttribute("aria-expanded", String(!open));
      nav.classList.toggle("is-open", !open);
    });

    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        toggle.setAttribute("aria-expanded", "false");
        nav.classList.remove("is-open");
      }
    });

    nav.addEventListener("click", (event) => {
      if (event.target.closest("a")) {
        toggle.setAttribute("aria-expanded", "false");
        nav.classList.remove("is-open");
      }
    });
  }

  document.querySelectorAll("[data-table-search]").forEach((input) => {
    const target = document.querySelector(input.getAttribute("data-table-search"));
    if (!target) return;
    const rows = Array.from(target.querySelectorAll("tbody tr"));
    input.addEventListener("input", () => {
      const term = input.value.trim().toLowerCase();
      rows.forEach((row) => {
        row.hidden = term !== "" && !row.textContent.toLowerCase().includes(term);
      });
    });
  });
  document.querySelectorAll("[data-sort-table]").forEach((table) => {
    const tbody = table.tBodies[0];
    if (!tbody) return;
    const rows = Array.from(tbody.rows);
    const headers = Array.from(table.querySelectorAll("thead th")).map((th, index) => ({
      th,
      index,
      key: th.querySelector("button[data-sort]")?.getAttribute("data-sort") || "",
    })).filter((header) => header.key);
    const select = document.querySelector(`[data-sort-select="${table.getAttribute("data-sort-table")}"]`);
    const collator = new Intl.Collator("id", { numeric: true, sensitivity: "base" });
    const state = { key: "pelamar", direction: "desc" };

    function numericValue(value) {
      const text = String(value || "").trim();
      const cleaned = text.replace(/\./g, "").replace(",", ".").replace(/[^0-9.-]/g, "");
      const number = Number(cleaned);
      return Number.isFinite(number) ? number : 0;
    }

    function valueFor(row, header) {
      const text = row.cells[header.index]?.textContent.trim() || "";
      return header.key === "name" ? text : numericValue(text);
    }

    function applySort(key, direction) {
      const header = headers.find((item) => item.key === key);
      if (!header) return;
      state.key = key;
      state.direction = direction;
      const sorted = rows.map((row, index) => ({ row, index })).sort((left, right) => {
        const leftValue = valueFor(left.row, header);
        const rightValue = valueFor(right.row, header);
        const comparison = key === "name"
          ? collator.compare(leftValue, rightValue)
          : leftValue - rightValue;
        if (comparison !== 0) return direction === "asc" ? comparison : -comparison;
        return left.index - right.index;
      });
      sorted.forEach(({ row }) => tbody.appendChild(row));
      headers.forEach((item) => {
        if (item.key === key) item.th.setAttribute("aria-sort", direction === "asc" ? "ascending" : "descending");
        else item.th.removeAttribute("aria-sort");
      });
      if (select) select.value = key;
    }

    headers.forEach((header) => {
      header.th.querySelector("button[data-sort]")?.addEventListener("click", () => {
        const direction = state.key === header.key
          ? (state.direction === "asc" ? "desc" : "asc")
          : (header.key === "name" ? "asc" : "desc");
        applySort(header.key, direction);
      });
    });

    if (select) {
      select.addEventListener("change", () => {
        applySort(select.value, select.value === "name" ? "asc" : "desc");
      });
    }

    applySort("pelamar", "desc");
  });
})();
