/**
 * SANY Dashboard Monitoring Claim
 * Read-only summary for the REPORT CLAIM sheet in a separate spreadsheet.
 * Configure Script Property SANY_CLAIM_SPREADSHEET_ID, then route
 * getClaimDashboard from doPost(e).
 */
const CLAIM_DASHBOARD_CONFIG = {
  SPREADSHEET_PROPERTY: "SANY_CLAIM_SPREADSHEET_ID",
  SHEET_NAME: "REPORT CLAIM"
};

function setupClaimDashboard() {
  const spreadsheet = claimDashboardSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(CLAIM_DASHBOARD_CONFIG.SHEET_NAME);
  if (!sheet) throw new Error('Tab "' + CLAIM_DASHBOARD_CONFIG.SHEET_NAME + '" tidak ditemukan.');
  return "Koneksi Dashboard Claim siap: " + spreadsheet.getName() + " / " + sheet.getName();
}

function handleClaimDashboardRequest_(request) {
  if (String(request && request.action || "") !== "getClaimDashboard") {
    throw new Error("Aksi Dashboard Claim tidak dikenal.");
  }
  return getClaimDashboardData_();
}

function getClaimDashboardData_() {
  const spreadsheet = claimDashboardSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(CLAIM_DASHBOARD_CONFIG.SHEET_NAME);
  if (!sheet) throw new Error('Tab "' + CLAIM_DASHBOARD_CONFIG.SHEET_NAME + '" tidak ditemukan.');
  const values = sheet.getDataRange().getDisplayValues();
  const sections = claimDashboardParseSections_(values);
  if (!sections.length) {
    throw new Error('Format tab REPORT CLAIM tidak dikenali. Pastikan tabel memiliki header CATEGORY, Claim, dan Closed.');
  }

  const summary = { total: 0, closed: 0, inProgress: 0, closeRate: 0, categories: [] };
  const categoryMap = {};
  sections.forEach(section => {
    summary.total += section.total;
    summary.closed += section.closed;
    summary.inProgress += section.inProgress;
    section.categories.forEach(item => {
      const key = item.name.toLowerCase();
      if (!categoryMap[key]) categoryMap[key] = { name: item.name, total: 0, closed: 0, inProgress: 0 };
      categoryMap[key].total += item.total;
      categoryMap[key].closed += item.closed;
      categoryMap[key].inProgress += item.inProgress;
    });
  });
  summary.closeRate = summary.total ? Math.round(summary.closed * 1000 / summary.total) / 10 : 0;
  summary.categories = Object.keys(categoryMap).map(key => categoryMap[key])
    .sort((a, b) => b.total - a.total);

  return {
    success: true,
    action: "getClaimDashboard",
    source: { spreadsheet: spreadsheet.getName(), sheet: sheet.getName() },
    summary: summary,
    sections: sections,
    updatedAt: new Date().toISOString()
  };
}

function claimDashboardSpreadsheet_() {
  const id = String(PropertiesService.getScriptProperties()
    .getProperty(CLAIM_DASHBOARD_CONFIG.SPREADSHEET_PROPERTY) || "").trim();
  if (!id) {
    throw new Error("Script Property SANY_CLAIM_SPREADSHEET_ID belum diisi.");
  }
  return SpreadsheetApp.openById(id);
}

function claimDashboardParseSections_(values) {
  const sections = [];
  for (let r = 0; r < values.length; r++) {
    if (String(values[r][0] || "").trim().toUpperCase() !== "CATEGORY") continue;
    const categoryHeaderRow = r;
    let subHeaderRow = -1;
    for (let look = r + 1; look < Math.min(values.length, r + 4); look++) {
      const labels = values[look].map(claimDashboardNorm_);
      if (labels.includes("claim") && labels.includes("closed")) {
        subHeaderRow = look;
        break;
      }
    }
    if (subHeaderRow < 0) continue;

    let totalRow = -1;
    for (let dataRow = subHeaderRow + 1; dataRow < values.length; dataRow++) {
      const label = String(values[dataRow][0] || "").trim();
      if (/^total$/i.test(label)) { totalRow = dataRow; break; }
      if (!label && dataRow > subHeaderRow + 1) break;
    }
    if (totalRow < 0) continue;

    const groupRow = values[categoryHeaderRow];
    const subHeaders = values[subHeaderRow].map(claimDashboardNorm_);
    const groupStarts = [];
    for (let c = 1; c < groupRow.length; c++) {
      const label = String(groupRow[c] || "").trim();
      if (label && /(sany|oocl|grand|total claim|8004|8013)/i.test(label)) {
        groupStarts.push({ column: c, name: label });
      }
    }
    if (!groupStarts.length) {
      for (let c = 1; c < subHeaders.length; c++) {
        if (subHeaders[c] === "claim") groupStarts.push({ column: c, name: "Total" });
      }
    }

    const groups = groupStarts.map((group, index) => {
      const end = index + 1 < groupStarts.length ? groupStarts[index + 1].column : subHeaders.length;
      const claimColumn = claimDashboardFindHeader_(subHeaders, "claim", group.column, end);
      const closedColumn = claimDashboardFindHeader_(subHeaders, "closed", group.column, end);
      return Object.assign({}, group, { end: end, claimColumn: claimColumn, closedColumn: closedColumn });
    }).filter(group => group.claimColumn >= 0 && group.closedColumn >= 0);
    const primary = groups.find(group => /grand total wh/i.test(group.name)) ||
      groups.find(group => /total claim/i.test(group.name)) || groups[groups.length - 1];
    if (!primary) continue;

    const total = claimDashboardNumber_(values[totalRow][primary.claimColumn]);
    const closed = claimDashboardNumber_(values[totalRow][primary.closedColumn]);
    const categories = [];
    for (let dataRow = subHeaderRow + 1; dataRow < totalRow; dataRow++) {
      const name = String(values[dataRow][0] || "").trim();
      if (!name) continue;
      const count = claimDashboardNumber_(values[dataRow][primary.claimColumn]);
      const closedCount = claimDashboardNumber_(values[dataRow][primary.closedColumn]);
      categories.push({ name: name, total: count, closed: closedCount, inProgress: Math.max(0, count - closedCount) });
    }

    let unit = "";
    for (let titleRow = categoryHeaderRow - 1; titleRow >= Math.max(0, categoryHeaderRow - 3); titleRow--) {
      const text = values[titleRow].map(v => String(v || "").trim()).filter(Boolean).join(" ");
      if (/CLAIM MONITORING REPORT/i.test(text)) {
        const next = values[titleRow + 1] || [];
        unit = next.map(v => String(v || "").trim()).filter(Boolean).join(" ");
        break;
      }
    }
    if (!unit) unit = "Bagian " + (sections.length + 1);

    sections.push({
      unit: unit,
      group: primary.name,
      total: total,
      closed: closed,
      inProgress: Math.max(0, total - closed),
      closeRate: total ? Math.round(closed * 1000 / total) / 10 : 0,
      categories: categories
    });
    r = totalRow;
  }
  return sections;
}

function claimDashboardFindHeader_(headers, wanted, start, end) {
  for (let c = start; c < end; c++) if (headers[c] === wanted) return c;
  return -1;
}

function claimDashboardNorm_(value) {
  return String(value || "").toLowerCase().replace(/\s+/g, " ").trim();
}

function claimDashboardNumber_(value) {
  const cleaned = String(value || "").replace(/,/g, "").replace(/[^0-9.-]/g, "");
  const number = Number(cleaned);
  return isFinite(number) ? number : 0;
}
