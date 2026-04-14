/* ============================================================
   Sheet Comparator — taskpane.js
   Compares two Excel worksheets using the first column as a
   key index.  Reports:
     • Changed cells  (matched rows where values differ)
     • Added rows     (keys in Compare Sheet not in Base Sheet)
     • Removed rows   (keys in Base Sheet not in Compare Sheet)
   Optionally highlights differences directly in the workbook.
   ============================================================ */

"use strict";

/* ── Office initialisation ───────────────────────────────── */
Office.onReady(async (info) => {
  if (info.host === Office.HostType.Excel) {
    await populateSheetDropdowns();

    document.getElementById("btn-compare").addEventListener("click", runComparison);
    document.getElementById("btn-clear").addEventListener("click", clearResults);

    // Re-populate dropdowns if the user switches sheets while the pane is open
    Office.context.document.addHandlerAsync(
      Office.EventType.DocumentSelectionChanged,
      async () => { await populateSheetDropdowns(); }
    );
  }
});

/* ── Populate sheet selector dropdowns ───────────────────── */
async function populateSheetDropdowns() {
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      await ctx.sync();

      const sel1 = document.getElementById("sheet1-select");
      const sel2 = document.getElementById("sheet2-select");
      const prev1 = sel1.value;
      const prev2 = sel2.value;

      sel1.innerHTML = "";
      sel2.innerHTML = "";

      sheets.items.forEach((sheet, idx) => {
        const opt1 = new Option(sheet.name, sheet.name);
        const opt2 = new Option(sheet.name, sheet.name);
        sel1.appendChild(opt1);
        sel2.appendChild(opt2);
      });

      // Restore previous selections if still valid
      if ([...sel1.options].some(o => o.value === prev1)) sel1.value = prev1;
      if ([...sel2.options].some(o => o.value === prev2)) sel2.value = prev2;

      // Default: first sheet as Base, second as Compare (if available)
      if (!prev1 && sheets.items.length >= 1) sel1.value = sheets.items[0].name;
      if (!prev2 && sheets.items.length >= 2) sel2.value = sheets.items[1].name;

      document.getElementById("btn-compare").disabled = sheets.items.length < 2;
    });
  } catch (e) {
    showStatus("error", "Could not load sheet names: " + e.message);
  }
}

/* ── Main comparison entry point ─────────────────────────── */
async function runComparison() {
  const sheet1Name = document.getElementById("sheet1-select").value;
  const sheet2Name = document.getElementById("sheet2-select").value;
  const caseSensitive = document.getElementById("case-sensitive").checked;
  const shouldHighlight = document.getElementById("highlight-cells").checked;

  if (!sheet1Name || !sheet2Name) {
    showStatus("error", "Please select both sheets.");
    return;
  }
  if (sheet1Name === sheet2Name) {
    showStatus("error", "Base Sheet and Compare Sheet must be different.");
    return;
  }

  setLoading(true);
  clearResults(false);

  try {
    await Excel.run(async (ctx) => {
      /* ── 1. Read both sheets ─────────────────────────────── */
      const ws1 = ctx.workbook.worksheets.getItem(sheet1Name);
      const ws2 = ctx.workbook.worksheets.getItem(sheet2Name);

      const range1 = ws1.getUsedRange();
      const range2 = ws2.getUsedRange();
      range1.load("values,rowCount,columnCount");
      range2.load("values,rowCount,columnCount");
      await ctx.sync();

      const data1 = range1.values;
      const data2 = range2.values;

      if (!data1 || data1.length < 2) {
        showStatus("error", `"${sheet1Name}" has no data rows (need at least a header + 1 data row).`);
        return;
      }
      if (!data2 || data2.length < 2) {
        showStatus("error", `"${sheet2Name}" has no data rows (need at least a header + 1 data row).`);
        return;
      }

      /* ── 2. Extract headers (row 0) ─────────────────────── */
      const headers1 = data1[0].map(h => String(h ?? "").trim());
      const headers2 = data2[0].map(h => String(h ?? "").trim());

      /* ── 3. Build key → row-data maps (skip blank keys) ─── */
      const normalize = (v) => {
        const s = String(v ?? "").trim();
        return caseSensitive ? s : s.toLowerCase();
      };

      // map1: key → { rowData, rowIndex (1-based, for highlighting) }
      const map1 = new Map();
      for (let r = 1; r < data1.length; r++) {
        const key = normalize(data1[r][0]);
        if (key !== "") map1.set(key, { row: data1[r], rowIndex: r });
      }

      // map2: key → { rowData, rowIndex }
      const map2 = new Map();
      for (let r = 1; r < data2.length; r++) {
        const key = normalize(data2[r][0]);
        if (key !== "") map2.set(key, { row: data2[r], rowIndex: r });
      }

      /* ── 4. Build a header-name → col-index lookup for s1 ─ */
      const header1ColIndex = new Map();
      headers1.forEach((h, i) => header1ColIndex.set(caseSensitive ? h : h.toLowerCase(), i));

      /* ── 5. Compare ─────────────────────────────────────── */
      const differences = [];   // { key, displayKey, header, val1, val2, rowIdx2, colIdx2 }
      const addedRows   = [];   // { displayKey, row, rowIdx2 }
      const removedKeys = [];   // display key strings

      // Walk every row in Compare Sheet (s2)
      for (const [normKey, { row: row2, rowIndex: rowIdx2 }] of map2) {
        const displayKey = String(row2[0] ?? "").trim();

        if (!map1.has(normKey)) {
          // Row exists in s2 but NOT s1 → Added
          addedRows.push({ displayKey, row: row2, rowIdx2 });
        } else {
          // Row exists in both → compare column by column (matched by header name)
          const { row: row1 } = map1.get(normKey);

          for (let c2 = 0; c2 < headers2.length; c2++) {
            const h2 = caseSensitive ? headers2[c2] : headers2[c2].toLowerCase();
            if (!header1ColIndex.has(h2)) continue; // column not in base sheet
            const c1 = header1ColIndex.get(h2);

            const v1 = String(row1[c1] ?? "").trim();
            const v2 = String(row2[c2] ?? "").trim();

            const cmp1 = caseSensitive ? v1 : v1.toLowerCase();
            const cmp2 = caseSensitive ? v2 : v2.toLowerCase();

            if (cmp1 !== cmp2) {
              differences.push({
                displayKey,
                header: headers2[c2] || `Column ${c2 + 1}`,
                val1: v1,
                val2: v2,
                rowIdx2,
                colIdx2: c2,
              });
            }
          }
        }
      }

      // Walk every row in Base Sheet (s1) to find removed rows
      for (const [normKey, { row: row1 }] of map1) {
        if (!map2.has(normKey)) {
          removedKeys.push({ displayKey: String(row1[0] ?? "").trim(), row: row1 });
        }
      }

      /* ── 6. Highlight in the Compare Sheet ──────────────── */
      if (shouldHighlight && (differences.length > 0 || addedRows.length > 0)) {
        await applyHighlights(ctx, ws2, differences, addedRows, data2.length, headers2.length);
      }

      /* ── 7. Render results ──────────────────────────────── */
      renderResults(differences, addedRows, removedKeys, headers2, sheet1Name, sheet2Name);
    });
  } catch (e) {
    showStatus("error", "Comparison failed: " + e.message);
    console.error(e);
  } finally {
    setLoading(false);
  }
}

/* ── Highlight differences in the Compare Sheet ─────────── */
async function applyHighlights(ctx, ws2, differences, addedRows, totalRows, totalCols) {
  // Clear any previous highlights on used range first
  const used = ws2.getUsedRange();
  used.format.fill.clear();
  await ctx.sync();

  // Yellow (#FFF2CC) for individual changed cells
  for (const diff of differences) {
    const cell = ws2.getCell(diff.rowIdx2, diff.colIdx2);
    cell.format.fill.color = "#FFF2CC";
  }

  // Green (#E2EFDA) for entire added rows
  for (const added of addedRows) {
    const rowRange = ws2.getRangeByIndexes(added.rowIdx2, 0, 1, totalCols);
    rowRange.format.fill.color = "#E2EFDA";
  }

  await ctx.sync();
}

/* ── Render results into the DOM ─────────────────────────── */
function renderResults(differences, addedRows, removedKeys, headers2, name1, name2) {
  // Update summary badges
  document.getElementById("count-diff").textContent    = differences.length;
  document.getElementById("count-added").textContent   = addedRows.length;
  document.getElementById("count-removed").textContent = removedKeys.length;
  document.getElementById("compare-label").textContent =
    `Base: "${name1}"  →  Compare: "${name2}"`;

  /* ── Changed cells table ────────────────────────────────── */
  const diffWrap = document.getElementById("diff-table-wrap");
  const diffCount = document.getElementById("diff-row-count");
  const sectionDiffs = document.getElementById("section-diffs");

  if (differences.length === 0) {
    sectionDiffs.classList.add("hidden");
  } else {
    sectionDiffs.classList.remove("hidden");
    diffCount.textContent = `${differences.length} cell${differences.length !== 1 ? "s" : ""}`;
    diffWrap.innerHTML = buildDiffTable(differences, name1, name2);
  }

  /* ── Added rows table ───────────────────────────────────── */
  const addedWrap  = document.getElementById("added-table-wrap");
  const addedCount = document.getElementById("added-row-count");
  const sectionAdded = document.getElementById("section-added");

  if (addedRows.length === 0) {
    sectionAdded.classList.add("hidden");
  } else {
    sectionAdded.classList.remove("hidden");
    addedCount.textContent = `${addedRows.length} row${addedRows.length !== 1 ? "s" : ""}`;
    addedWrap.innerHTML = buildAddedTable(addedRows, headers2);
  }

  /* ── Removed rows table ─────────────────────────────────── */
  const removedWrap  = document.getElementById("removed-table-wrap");
  const removedCount = document.getElementById("removed-row-count");
  const sectionRemoved = document.getElementById("section-removed");

  if (removedKeys.length === 0) {
    sectionRemoved.classList.add("hidden");
  } else {
    sectionRemoved.classList.remove("hidden");
    removedCount.textContent = `${removedKeys.length} row${removedKeys.length !== 1 ? "s" : ""}`;
    removedWrap.innerHTML = buildRemovedTable(removedKeys, headers2);
  }

  /* ── All clean? ─────────────────────────────────────────── */
  const total = differences.length + addedRows.length + removedKeys.length;
  if (total === 0) {
    showStatus("success", "Sheets are identical — no differences found.");
  } else {
    hideStatus();
  }

  document.getElementById("results").classList.remove("hidden");
  document.getElementById("empty-state").classList.add("hidden");
  document.getElementById("btn-clear").disabled = false;
}

/* ── Table builders ─────────────────────────────────────── */

function escHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildDiffTable(differences, name1, name2) {
  // Group by key for readability
  const byKey = new Map();
  for (const d of differences) {
    if (!byKey.has(d.displayKey)) byKey.set(d.displayKey, []);
    byKey.get(d.displayKey).push(d);
  }

  let html = `<table>
    <thead>
      <tr>
        <th>Key</th>
        <th>Column</th>
        <th>${escHtml(name1)} (old)</th>
        <th>${escHtml(name2)} (new)</th>
      </tr>
    </thead>
    <tbody>`;

  for (const [key, diffs] of byKey) {
    diffs.forEach((d, i) => {
      html += `<tr>
        ${i === 0
          ? `<td class="key-cell" rowspan="${diffs.length}">${escHtml(key)}</td>`
          : ""}
        <td><strong>${escHtml(d.header)}</strong></td>
        <td class="val-old">${escHtml(d.val1) || '<em style="color:#a19f9d">blank</em>'}</td>
        <td class="val-new">${escHtml(d.val2) || '<em style="color:#a19f9d">blank</em>'}</td>
      </tr>`;
    });
  }

  html += "</tbody></table>";
  return html;
}

function buildAddedTable(addedRows, headers2) {
  let html = `<table>
    <thead>
      <tr>
        <th></th>`;
  headers2.forEach(h => { html += `<th>${escHtml(h)}</th>`; });
  html += `</tr></thead><tbody>`;

  for (const { row } of addedRows) {
    html += `<tr><td><span class="tag-added">NEW</span></td>`;
    headers2.forEach((_, i) => {
      html += `<td>${escHtml(row[i] ?? "")}</td>`;
    });
    html += `</tr>`;
  }

  html += "</tbody></table>";
  return html;
}

function buildRemovedTable(removedKeys, headers2) {
  let html = `<table>
    <thead>
      <tr>
        <th></th>`;
  headers2.forEach(h => { html += `<th>${escHtml(h)}</th>`; });
  html += `</tr></thead><tbody>`;

  for (const { displayKey, row } of removedKeys) {
    html += `<tr><td><span class="tag-removed">DEL</span></td>`;
    // Use base sheet row data; pad to header2 column count
    headers2.forEach((_, i) => {
      html += `<td style="opacity:0.6;">${escHtml(row[i] ?? "")}</td>`;
    });
    html += `</tr>`;
  }

  html += "</tbody></table>";
  return html;
}

/* ── UI helpers ─────────────────────────────────────────── */

function setLoading(on) {
  const btn = document.getElementById("btn-compare");
  if (on) {
    btn.disabled = true;
    btn.textContent = "Comparing…";
    showStatus("info", "Reading sheets and comparing…");
  } else {
    btn.disabled = false;
    btn.innerHTML = `<svg width="14" height="14" viewBox="0 0 16 16" fill="currentColor">
      <path d="M1 3h6v2H1V3zm0 4h6v2H1V7zm0 4h6v2H1v-2zm8-8h6v2H9V3zm0 4h6v2H9V7zm0 4h6v2H9v-2z"/>
    </svg> Compare Sheets`;
  }
}

function showStatus(type, message) {
  const el = document.getElementById("status");
  const spinner = document.getElementById("status-spinner");
  const text = document.getElementById("status-text");

  el.className = "";   // clear classes
  el.classList.add("visible");
  text.textContent = message;

  if (type === "info") {
    spinner.style.display = "block";
    el.classList.add(""); // default blue
  } else {
    spinner.style.display = "none";
    if (type === "error")   el.classList.add("error");
    if (type === "success") el.classList.add("success");
  }
}

function hideStatus() {
  document.getElementById("status").classList.remove("visible");
}

function clearResults(resetStatus = true) {
  document.getElementById("results").classList.add("hidden");
  document.getElementById("empty-state").classList.remove("hidden");
  document.getElementById("btn-clear").disabled = true;

  ["diff-table-wrap", "added-table-wrap", "removed-table-wrap"].forEach(id => {
    document.getElementById(id).innerHTML = "";
  });
  ["section-diffs", "section-added", "section-removed"].forEach(id => {
    document.getElementById(id).classList.add("hidden");
  });
  ["count-diff", "count-added", "count-removed"].forEach(id => {
    document.getElementById(id).textContent = "0";
  });

  if (resetStatus) hideStatus();
}
