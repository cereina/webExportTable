// ==========================
// 0) Globals for combined data
// ==========================
let allRows = [];
let headerSet = false;


// ==========================
// 1) Ask user for a .txt file with URLs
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
      buildExcelFromAllRows();
      console.log("✅ All done");
    })();
  };

  reader.readAsText(file);
};

input.click();


// ==========================
// 2) Ensure SheetJS/XLSX is loaded
// ==========================
function ensureXLSXLoaded() {
  if (window.XLSX) {
    return Promise.resolve();
  }
  return new Promise(resolve => {
    const script = document.createElement("script");
    script.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
    script.onload = () => {
      console.log("📦 XLSX library loaded");
      resolve();
    };
    document.head.appendChild(script);
  });
}


// ==========================
// 3) Load a page inside hidden iframe (same-origin)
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
// 4) Extract text from cell with fallbacks
// ==========================
function getCellText(cell) {
  let text = cell.innerText.trim();

  if (!text) {
    const img = cell.querySelector("img[alt]");
    if (img && img.alt) {
      text = img.alt.trim();
    } else if (cell.title) {
      text = cell.title.trim();
    }
  }

  return text;
}


// ==========================
// 5) Convert HTML table to full 2D grid (handles rowspan/colspan)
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
// 6) Convert grid → rows with metadata columns
//     Col 1: trade name
//     Col 2: Language
//     Last col: URL
// ==========================
function gridToRowsWithMeta(grid, tradeName, language, url) {
  const rows = [];
  const tn = tradeName || "unknown";
  const lang = language || "Unknown";
  const pageUrl = url || "";

  for (let r = 0; r < grid.length; r++) {
    const originalRow = grid[r] || [];
    const row = originalRow.slice(); // copy

    // Fill undefined cells with empty string
    for (let c = 0; c < row.length; c++) {
      if (row[c] === undefined || row[c] === null) row[c] = "";
    }

    if (r === 0) {
      // Header row
      row.unshift("Language");
      row.unshift("Trade name");
      row.push("URL");
    } else {
      // Data row
      row.unshift(lang);
      row.unshift(tn);
      row.push(pageUrl);
    }

    rows.push(row);
  }

  return rows;
}


// ==========================
// 7) Main: process URL list, build combined rows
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

      // Get page title <h1>
      const h1 = doc.querySelector("h1");
      const tradeName = h1 ? h1.innerText.trim() : "unknown";

      // Detect language from <html lang="...">
      const langAttr = (doc.documentElement.getAttribute("lang") || "").toLowerCase();
      let language;
      if (langAttr.startsWith("en")) {
        language = "English";
      } else if (langAttr.startsWith("fr")) {
        language = "French";
      } else if (langAttr) {
        language = langAttr;
      } else {
        language = "Unknown";
      }

      // Get the 3rd table
      const table = doc.querySelectorAll("table")[2];

      if (!table) {
        console.warn("⚠️ No 3rd table found:", url);
        continue;
      }

      // Normalize table to a grid
      const grid = tableToGridWithSpans(table);

      // Convert to rows with trade name, language, URL
      const rows = gridToRowsWithMeta(grid, tradeName, language, url);

      // Add to global allRows
      if (!headerSet) {
        allRows.push(...rows);
        headerSet = true;
      } else {
        // Skip header row for subsequent tables
        allRows.push(...rows.slice(1));
      }

    } catch (err) {
      console.error("❌ Error:", url, err);
    } finally {
      if (iframe && iframe.parentNode) iframe.remove();
    }
  }
}


// ==========================
// 8) Build ONE Excel file from allRows
// ==========================
function buildExcelFromAllRows() {
  if (!window.XLSX) {
    console.error("XLSX library not loaded");
    return;
  }

  if (!allRows.length) {
    console.warn("No rows collected; nothing to export.");
    return;
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(allRows);

  XLSX.utils.book_append_sheet(wb, ws, "Trades");

  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob(
    [wbout],
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }
  );

  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "ellis_trades_combined.xlsx";
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  console.log("📁 Excel created: ellis_trades_combined.xlsx");
}
