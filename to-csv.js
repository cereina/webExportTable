// ==========================
// 0) Ask user for a .txt file with URLs
// ==========================
let input = document.createElement("input");
input.type = "file";
input.accept = ".txt";

input.onchange = event => {
  const file = event.target.files[0];
  const reader = new FileReader();

  reader.onload = e => {
    const text = e.target.result;
    const urls = text
      .split("\n")
      .map(u => u.trim())
      .filter(u => u.length > 0);

    console.log("Loaded URLs:", urls);

    (async () => {
      await ensureXLSXLoaded();
      await processUrls(urls);
      console.log("✅ All done");
    })();
  };

  reader.readAsText(file);
};

input.click();


// ==========================
// 1) Ensure SheetJS/XLSX is loaded
// ==========================
function ensureXLSXLoaded() {
  if (window.XLSX) return Promise.resolve();

  return new Promise(resolve => {
    const script = document.createElement("script");
    script.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
    script.onload = () => {
      console.log("📦 XLSX loaded");
      resolve();
    };
    document.head.appendChild(script);
  });
}


// ==========================
// 2) Load page inside hidden iframe (same-origin)
// ==========================
function loadPageInIframe(url) {
  return new Promise((resolve, reject) => {
    const iframe = document.createElement("iframe");
    iframe.style.display = "none";
    iframe.src = url;

    iframe.onload = () => resolve(iframe);
    iframe.onerror = err => reject(err);

    document.body.appendChild(iframe);
  });
}


// ==========================
// 3) Extract text from a cell
// ==========================
function getCellText(cell) {
  let text = cell.innerText.trim();

  if (!text) {
    const img = cell.querySelector("img[alt]");
    if (img && img.alt) text = img.alt.trim();
    else if (cell.title) text = cell.title.trim();
  }

  return text;
}


// ==========================
// 4) Convert HTML table → full 2D grid (handles rowspan/colspan)
// ==========================
function tableToGridWithSpans(table) {
  const rows = Array.from(table.rows);
  const grid = [];

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!grid[r]) grid[r] = [];

    const cells = Array.from(row.cells);
    let cIndex = 0;

    for (const cell of cells) {
      while (grid[r][cIndex] !== undefined) cIndex++;

      const text = getCellText(cell);
      const rowSpan = cell.rowSpan || 1;
      const colSpan = cell.colSpan || 1;

      for (let rs = 0; rs < rowSpan; rs++) {
        const rr = r + rs;
        if (!grid[rr]) grid[rr] = [];

        for (let cs = 0; cs < colSpan; cs++) {
          const cc = cIndex + cs;
          grid[rr][cc] = text;
        }
      }

      cIndex += colSpan;
    }
  }

  return grid;
}


// ==========================
// 5) Build one Excel file per page
// ==========================
function buildExcelForPage(rows, tradeName) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, "Table");

  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });

  // Sanitize filename
  let safeTitle = (tradeName || "trade").trim();
  safeTitle = safeTitle.replace(/[\\\/:*?"<>|]+/g, "");
  if (!safeTitle) safeTitle = "trade";

  const filename = safeTitle + ".xlsx";

  const blob = new Blob(
    [wbout],
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }
  );

  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  console.log("📁 Excel created:", filename);
}


// ==========================
// 6) Process each URL → one Excel output
// ==========================
async function processUrls(urls) {
  for (const url of urls) {
    console.log("Processing:", url);

    let iframe;

    try {
      iframe = await loadPageInIframe(url);
      const doc = iframe.contentDocument;

      if (!doc) {
        console.warn("⚠️ Cannot access:", url);
        continue;
      }

      // Use page <h1> as filename
      const tradeName = doc.querySelector("h1")
        ? doc.querySelector("h1").innerText.trim()
        : "trade";

      // Extract the 3rd table
      const tables = doc.querySelectorAll("table");
      const table = tables[2];

      if (!table) {
        console.warn("⚠️ No 3rd table found:", url);
        continue;
      }

      // Build grid
      const grid = tableToGridWithSpans(table);

      // Export Excel for THIS PAGE ONLY
      buildExcelForPage(grid, tradeName);

    } catch (err) {
      console.error("❌ Error processing:", url, err);
    } finally {
      if (iframe && iframe.parentNode) iframe.remove();
    }
  }
}
