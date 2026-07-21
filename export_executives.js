/**
 * export_executives.js  â€”  BD B2B Executive Dataset Builder
 *
 * Usage:
 *   node export_executives.js
 *   node export_executives.js --output "BD_Executives_2026.xlsx"
 *
 * Reads:  executives_*.json
 * Writes: BD_B2B_Executives_<date>.xlsx
 *
 * Sheets:
 *   1. Top Executives  â€” Tier 1 & 2 only (C-Suite, VP/Director, Heads)
 *   2. HR Contacts     â€” all HR/People/Talent roles (B2B outreach ready)
 *   3. All Executives  â€” complete dataset with tier color coding
 *   4. Summary         â€” stats dashboard per category
 *   5+. One tab per category
 */

const fs      = require('fs');
const path    = require('path');
const ExcelJS = require('exceljs');

const DIR = __dirname;

// â”€â”€ Category accent colors â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const CAT_COLORS = {
  'BPO':                  'FF1B5E20',
  'IT Services':          'FF0D47A1',
  'Garments & Textile':   'FF6A1B9A',
  'Manufacturing':        'FFE65100',
  'Fintech':              'FF1A237E',
  'Finance & Banking':    'FF004D40',
  'E-Commerce':           'FFB71C1C',
  'Logistics':            'FF006064',
  'Telecom':              'FF37474F',
  'Consulting':           'FF4A148C',
  'NGO / Development':    'FF827717',
  'NGO/Development':      'FF827717',
  'Pharma & Healthcare':  'FF01579B',
  'Media & Creative':     'FF880E4F',
  'Real Estate':          'FF3E2723',
  'Energy':               'FF2E7D32',
  'Food & Agro':          'FF33691E',
  'SME / General':        'FF4E342E',
};

// â”€â”€ Tier colors (row fill) â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
const TIER_COLORS = {
  1: { bg: 'FFFFF8E1', font: 'FF6D4C00', badge: 'FFF9A825' }, // gold
  2: { bg: 'FFE3F2FD', font: 'FF0D3C61', badge: 'FF1976D2' }, // blue
  3: { bg: 'FFE8F5E9', font: 'FF1B5E20', badge: 'FF388E3C' }, // green
  4: { bg: 'FFFFFFFF', font: 'FF212121', badge: 'FF9E9E9E' }, // white
};
const TIER_LABELS = {
  1: 'C-Suite / Founder',
  2: 'VP / Director / Head',
  3: 'Manager / Lead / Senior',
  4: 'Professional / Other',
};

// â”€â”€ Seniority classification â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
function classifyTier(title) {
  const t = (title || '').toLowerCase();

  // Tier 1 â€” C-Suite, Founders, Chairman
  if (/\b(ceo|chief executive)\b/.test(t))                        return 1;
  if (/\b(managing director|md\b)/.test(t))                       return 1;
  if (/\b(founder|co-founder|co founder)\b/.test(t))              return 1;
  if (/\b(chairman|chairperson|chairwoman)\b/.test(t))            return 1;
  if (/\b(president)\b/.test(t) && !/vice president/.test(t))     return 1;
  if (/\b(coo|chief operating officer)\b/.test(t))                return 1;
  if (/\b(cfo|chief financial officer)\b/.test(t))                return 1;
  if (/\b(cto|chief technology officer)\b/.test(t))               return 1;
  if (/\b(cmo|chief marketing officer)\b/.test(t))                return 1;
  if (/\b(chro|chief human resource)\b/.test(t))                  return 1;
  if (/\b(clo|chief legal)\b/.test(t))                            return 1;
  if (/\b(cso|chief strategy|chief sales)\b/.test(t))             return 1;
  if (/\b(cdo|chief digital|chief data)\b/.test(t))               return 1;
  if (/\b(cco|chief commercial|chief compliance|chief creative)\b/.test(t)) return 1;
  if (/\b(proprietor|owner|partner|principal)\b/.test(t))         return 1;
  if (/\bchief\b.{0,40}\bofficer\b/.test(t))                      return 1; // any C?O

  // Tier 2 â€” VP, Director, Head of, General Manager
  if (/\b(vice president|vp\b|vp of|vp -)\b/.test(t))            return 2;
  if (/\bdirector\b/.test(t))                                     return 2;
  if (/\bhead of\b/.test(t))                                      return 2;
  if (/\bgeneral manager\b/.test(t))                              return 2;
  if (/\bcountry (manager|director|head|representative)\b/.test(t)) return 2;
  if (/\bregional (director|head|manager)\b/.test(t))             return 2;
  if (/\bsenior vice president\b/.test(t))                        return 2;
  if (/\bexecutive vice president\b/.test(t))                     return 2;
  if (/\bdeputy (managing director|md)\b/.test(t))                return 2;
  if (/\badditional (managing director|md)\b/.test(t))            return 2;
  if (/\bgroup (ceo|cfo|cto|head|director)\b/.test(t))            return 2;
  if (/\bdivisional head\b/.test(t))                              return 2;
  if (/\bpresident\b/.test(t))                                    return 2; // VP already caught above

  // Tier 3 â€” Manager, Lead, Senior roles, Assistant VP, Senior Officer
  if (/\bsenior manager\b/.test(t))                               return 3;
  if (/\b(team lead|team leader|tech lead|lead engineer)\b/.test(t)) return 3;
  if (/\bmanager\b/.test(t))                                      return 3;
  if (/\b(assistant vice president|avp)\b/.test(t))               return 3;
  if (/\b(first assistant vice president|favp)\b/.test(t))        return 3;
  if (/\bsenior (officer|analyst|consultant|engineer|developer|associate|specialist)\b/.test(t)) return 3;
  if (/\b(principal engineer|principal consultant|principal analyst)\b/.test(t)) return 3;
  if (/\bproject (manager|lead|director)\b/.test(t))              return 3;
  if (/\bproduct (manager|owner|lead)\b/.test(t))                 return 3;
  if (/\bsenior\b/.test(t))                                       return 3;

  return 4;
}

function classifyDept(title) {
  const t = (title || '').toLowerCase();
  if (/\b(hr|human resource|people|talent|recruitment|hiring|hrbp|workforce)\b/.test(t)) return 'HR / People';
  if (/\b(finance|financial|cfo|treasury|accounting|accounts|audit|fiscal)\b/.test(t))  return 'Finance';
  if (/\b(tech|technology|it\b|software|engineering|developer|cto|digital|data|ai\b|ml\b|cloud|cyber|devops|system)\b/.test(t)) return 'Technology';
  if (/\b(marketing|brand|growth|content|social media|communications|pr\b|public relation|cmo)\b/.test(t)) return 'Marketing';
  if (/\b(sales|business development|bd\b|revenue|account manager|commercial|client|customer success)\b/.test(t)) return 'Sales / BD';
  if (/\b(operations|supply chain|logistics|procurement|coo|fleet|warehouse|admin)\b/.test(t)) return 'Operations';
  if (/\b(legal|compliance|regulatory|law|counsel|secretary)\b/.test(t)) return 'Legal / Compliance';
  if (/\b(strategy|consulting|advisory|transformation|innovation)\b/.test(t)) return 'Strategy';
  if (/\b(ceo|managing director|founder|chairman|president|owner|proprietor)\b/.test(t)) return 'Executive';
  return 'General';
}

// Just return the raw URL â€” Google Sheets auto-converts URLs to clickable links,
// and this avoids the =HYPERLINK text-vs-formula confusion across Excel/Sheets.
function url(rawUrl) {
  return rawUrl || '';
}

// â”€â”€ Shared header style builder â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
function styleHeader(ws, colCount, bgArgb) {
  const row = ws.getRow(1);
  row.height = 24;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false };
    cell.border = { bottom: { style: 'medium', color: { argb: 'FFFFFFFF' } } };
  }
}

function applyTierStyle(row, tier, colCount) {
  const tc = TIER_COLORS[tier] || TIER_COLORS[4];
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.fill   = { type: 'pattern', pattern: 'solid', fgColor: { argb: tc.bg } };
    cell.font   = { size: 10, color: { argb: tc.font } };
    cell.alignment = { vertical: 'middle' };
  }
}

// â”€â”€ Main â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
async function main() {
  const files = fs.readdirSync(DIR)
    .filter(f => f.startsWith('executives_') && f.endsWith('.json'))
    .sort();

  if (files.length === 0) {
    console.error('No executives_*.json files found.');
    process.exit(1);
  }

  console.log('â•'.repeat(60));
  console.log('  BD B2B Executives  â€”  Beautiful Dataset Builder');
  console.log('â•'.repeat(60));
  console.log(`  Source files (${files.length}):`);
  files.forEach(f => console.log(`    ${f}`));

  // â”€â”€ Load & flatten â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
  const rows = [];

  for (const file of files) {
    const data = JSON.parse(fs.readFileSync(path.join(DIR, file), 'utf8'));
    for (const company of data) {
      if (!company.executives || company.executives.length === 0) continue;
      for (const exec of company.executives) {
        const title = (exec.title || exec.role || '').trim();
        const tier  = classifyTier(title);
        const dept  = classifyDept(title);
        rows.push({
          category:        company.category        || '',
          companyName:     company.companyName      || '',
          companyWebsite:  company.website          || '',
          companyLinkedIn: company.companyLinkedIn  || '',
          personName:      exec.personName          || '',
          title,
          tier,
          tierLabel:       TIER_LABELS[tier],
          dept,
          linkedinProfile: exec.linkedinProfile     || '',
        });
      }
    }
  }

  // Sort: tier ASC â†’ category â†’ company â†’ tier (seniors first within company)
  rows.sort((a, b) =>
    a.category.localeCompare(b.category)     ||
    a.companyName.localeCompare(b.companyName) ||
    a.tier - b.tier
  );

  const tierCounts = [1,2,3,4].map(t => rows.filter(r=>r.tier===t).length);
  console.log(`\n  Total records : ${rows.length}`);
  console.log(`  Tier 1 (C-Suite/Founder) : ${tierCounts[0]}`);
  console.log(`  Tier 2 (VP/Director/Head): ${tierCounts[1]}`);
  console.log(`  Tier 3 (Manager/Lead)    : ${tierCounts[2]}`);
  console.log(`  Tier 4 (Professional)    : ${tierCounts[3]}`);

  // â”€â”€ Build Excel â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
  const outputArg = process.argv.indexOf('--output');
  const date = new Date().toISOString().slice(0, 10);
  const xlsxPath = outputArg >= 0
    ? path.join(DIR, process.argv[outputArg + 1])
    : path.join(DIR, `BD_B2B_Executives_${date}.xlsx`);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'BD B2B Scraper';
  wb.created = new Date();

  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  // SHEET 1 â€” TOP EXECUTIVES  (Tier 1 + Tier 2)
  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  const topRows = rows.filter(r => r.tier <= 2);
  const wsTop = wb.addWorksheet('â­ Top Executives', { views: [{ state: 'frozen', ySplit: 1 }] });
  wsTop.columns = [
    { header: 'Tier',             key: 'tier',            width: 8  },
    { header: 'Category',         key: 'category',        width: 22 },
    { header: 'Company',          key: 'companyName',     width: 36 },
    { header: 'Person Name',      key: 'personName',      width: 30 },
    { header: 'Title / Role',     key: 'title',           width: 40 },
    { header: 'Department',       key: 'dept',            width: 18 },
    { header: 'Level',            key: 'tierLabel',       width: 22 },
    { header: 'LinkedIn Profile', key: 'linkedinProfile', width: 44 },
    { header: 'Company LinkedIn', key: 'companyLinkedIn', width: 44 },
    { header: 'Website',          key: 'companyWebsite',  width: 32 },
  ];
  styleHeader(wsTop, 10, 'FF1A1A2E');
  wsTop.autoFilter = { from: 'A1', to: 'J1' };

  topRows.forEach(r => {
    const profileCell = r.linkedinProfile ? url(r.linkedinProfile) : '';
    const compLICell  = r.companyLinkedIn  ? url(r.companyLinkedIn) : '';
    const websiteCell = r.companyWebsite   ? url(r.companyWebsite) : '';

    const tierStar = r.tier === 1 ? 'â˜… T1' : 'â—† T2';
    const row = wsTop.addRow([
      tierStar, r.category, r.companyName, r.personName,
      r.title, r.dept, r.tierLabel,
      profileCell, compLICell, websiteCell,
    ]);
    applyTierStyle(row, r.tier, 10);
    row.height = 19;

    // Tier badge cell
    const tierCell = row.getCell(1);
    const tc = TIER_COLORS[r.tier];
    tierCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tc.badge } };
    tierCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    tierCell.alignment = { horizontal: 'center', vertical: 'middle' };

    // Category color pill
    const catCell = row.getCell(2);
    catCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: CAT_COLORS[r.category] || 'FF607D8B' } };
    catCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 9 };
    catCell.alignment = { horizontal: 'center', vertical: 'middle' };

    // Name bold for Tier 1
    if (r.tier === 1) {
      row.getCell(4).font = { bold: true, color: { argb: 'FF6D4C00' }, size: 10 };
      row.getCell(5).font = { bold: true, color: { argb: 'FF6D4C00' }, size: 10 };
    }
  });

  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  // SHEET 2 â€” HR CONTACTS
  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  const hrRows = rows.filter(r => r.dept === 'HR / People');
  const wsHR = wb.addWorksheet('ðŸ‘¥ HR Contacts', { views: [{ state: 'frozen', ySplit: 1 }] });
  wsHR.columns = [
    { header: 'Category',         key: 'category',        width: 22 },
    { header: 'Company',          key: 'companyName',     width: 36 },
    { header: 'Person Name',      key: 'personName',      width: 30 },
    { header: 'Title / Role',     key: 'title',           width: 40 },
    { header: 'Seniority',        key: 'tierLabel',       width: 22 },
    { header: 'LinkedIn Profile', key: 'linkedinProfile', width: 44 },
    { header: 'Company LinkedIn', key: 'companyLinkedIn', width: 44 },
    { header: 'Website',          key: 'companyWebsite',  width: 32 },
  ];
  styleHeader(wsHR, 8, 'FF1B5E20');
  wsHR.autoFilter = { from: 'A1', to: 'H1' };

  hrRows.sort((a, b) =>
    a.category.localeCompare(b.category) ||
    a.companyName.localeCompare(b.companyName) ||
    a.tier - b.tier
  ).forEach((r, i) => {
    const profileCell = r.linkedinProfile ? url(r.linkedinProfile) : '';
    const compLICell  = r.companyLinkedIn  ? url(r.companyLinkedIn) : '';
    const websiteCell = r.companyWebsite   ? url(r.companyWebsite) : '';

    const row = wsHR.addRow([
      r.category, r.companyName, r.personName, r.title, r.tierLabel,
      profileCell, compLICell, websiteCell,
    ]);
    const tc = TIER_COLORS[r.tier] || TIER_COLORS[4];
    row.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tc.bg } };
      cell.font = { size: 10, color: { argb: tc.font } };
      cell.alignment = { vertical: 'middle' };
    });

    // Category pill
    const catCell = row.getCell(1);
    catCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: CAT_COLORS[r.category] || 'FF607D8B' } };
    catCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 9 };
    catCell.alignment = { horizontal: 'center', vertical: 'middle' };

    row.height = 18;
  });

  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  // SHEET 3 â€” ALL EXECUTIVES  (complete, color coded by tier)
  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  const wsAll = wb.addWorksheet('ðŸ“‹ All Executives', { views: [{ state: 'frozen', ySplit: 1 }] });
  wsAll.columns = [
    { header: 'T',                key: 'tier',            width: 5  },
    { header: 'Category',         key: 'category',        width: 22 },
    { header: 'Company',          key: 'companyName',     width: 36 },
    { header: 'Person Name',      key: 'personName',      width: 30 },
    { header: 'Title / Role',     key: 'title',           width: 42 },
    { header: 'Department',       key: 'dept',            width: 18 },
    { header: 'Level',            key: 'tierLabel',       width: 22 },
    { header: 'LinkedIn Profile', key: 'linkedinProfile', width: 44 },
    { header: 'Company LinkedIn', key: 'companyLinkedIn', width: 44 },
    { header: 'Website',          key: 'companyWebsite',  width: 32 },
  ];
  styleHeader(wsAll, 10, 'FF263238');
  wsAll.autoFilter = { from: 'A1', to: 'J1' };

  rows.forEach(r => {
    const profileCell = r.linkedinProfile ? url(r.linkedinProfile) : '';
    const compLICell  = r.companyLinkedIn  ? url(r.companyLinkedIn) : '';
    const websiteCell = r.companyWebsite   ? url(r.companyWebsite) : '';

    const row = wsAll.addRow([
      r.tier, r.category, r.companyName, r.personName,
      r.title, r.dept, r.tierLabel,
      profileCell, compLICell, websiteCell,
    ]);
    applyTierStyle(row, r.tier, 10);
    row.height = 18;

    // Tier column badge
    const tc = TIER_COLORS[r.tier] || TIER_COLORS[4];
    const tCell = row.getCell(1);
    tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tc.badge } };
    tCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 9 };
    tCell.alignment = { horizontal: 'center', vertical: 'middle' };

    // Category pill
    const catCell = row.getCell(2);
    catCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: CAT_COLORS[r.category] || 'FF607D8B' } };
    catCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 9 };
    catCell.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  // SHEET 4 â€” SUMMARY DASHBOARD
  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  const wsSummary = wb.addWorksheet('ðŸ“Š Summary');
  wsSummary.getColumn(1).width = 26;
  [2,3,4,5,6,7,8].forEach(c => { wsSummary.getColumn(c).width = 16; });

  // Title block
  const titleRow = wsSummary.addRow(['BD B2B Executive Database â€” Category Breakdown']);
  titleRow.height = 32;
  const titleCell = titleRow.getCell(1);
  titleCell.font = { bold: true, size: 15, color: { argb: 'FF1A237E' } };
  titleCell.alignment = { vertical: 'middle' };
  wsSummary.mergeCells('A1:H1');

  const subRow = wsSummary.addRow([`Generated: ${new Date().toDateString()}  |  Total Records: ${rows.length}`]);
  subRow.getCell(1).font = { size: 10, color: { argb: 'FF757575' } };
  wsSummary.mergeCells('A2:H2');
  wsSummary.addRow([]);

  // Header
  const hRow = wsSummary.addRow([
    'Category', 'Companies', 'Total People',
    'â˜… Tier 1\nC-Suite', 'â—† Tier 2\nVP/Dir/Head',
    'â–² Tier 3\nMgr/Lead', 'HR Contacts', 'Coverage %'
  ]);
  hRow.height = 32;
  styleHeader(wsSummary, 8, 'FF1A237E');
  hRow.eachCell(cell => { cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });

  // Per-category stats
  const catStats = {};
  for (const r of rows) {
    if (!catStats[r.category]) catStats[r.category] = { cos: new Set(), t1:0, t2:0, t3:0, t4:0, hr:0, total:0 };
    catStats[r.category].cos.add(r.companyName);
    catStats[r.category][`t${r.tier}`]++;
    catStats[r.category].total++;
    if (r.dept === 'HR / People') catStats[r.category].hr++;
  }

  // Total companies per category from raw source files
  const catTotals = {};
  for (const file of files) {
    const data = JSON.parse(fs.readFileSync(path.join(DIR, file), 'utf8'));
    for (const company of data) {
      if (!catTotals[company.category]) catTotals[company.category] = 0;
      catTotals[company.category]++;
    }
  }

  Object.entries(catStats)
    .sort((a, b) => b[1].total - a[1].total)
    .forEach(([cat, s]) => {
      const totalCo = catTotals[cat] || s.cos.size;
      const covPct  = Math.round((s.cos.size / totalCo) * 100);
      const sRow = wsSummary.addRow([
        cat, s.cos.size, s.total, s.t1, s.t2, s.t3, s.hr, `${covPct}%`
      ]);
      sRow.height = 20;

      // Category pill
      sRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: CAT_COLORS[cat] || 'FF607D8B' } };
      sRow.getCell(1).font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };

      // Number cells
      [2,3,4,5,6,7,8].forEach(c => {
        sRow.getCell(c).alignment = { horizontal: 'center', vertical: 'middle' };
        sRow.getCell(c).font = { size: 10 };
      });

      // Highlight Tier 1 count
      if (s.t1 > 0) {
        sRow.getCell(4).font = { bold: true, color: { argb: 'FF6D4C00' }, size: 10 };
        sRow.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF8E1' } };
      }
    });

  // Totals row
  wsSummary.addRow([]);
  const allCos = new Set(rows.map(r => r.companyName));
  const totRow = wsSummary.addRow([
    'TOTAL',
    allCos.size,
    rows.length,
    rows.filter(r=>r.tier===1).length,
    rows.filter(r=>r.tier===2).length,
    rows.filter(r=>r.tier===3).length,
    hrRows.length,
    'â€”'
  ]);
  totRow.height = 22;
  totRow.eachCell((cell, c) => {
    cell.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF263238' } };
    cell.alignment = { horizontal: c === 1 ? 'left' : 'center', vertical: 'middle' };
  });

  // Legend block
  wsSummary.addRow([]);
  wsSummary.addRow([]);
  const legTitle = wsSummary.addRow(['Color Legend â€” Seniority Tiers']);
  legTitle.getCell(1).font = { bold: true, size: 11 };
  wsSummary.mergeCells(`A${legTitle.number}:H${legTitle.number}`);

  const legends = [
    ['â˜… Tier 1', 'C-Suite / Founder / Chairman / Managing Director', TIER_COLORS[1].badge, TIER_COLORS[1].bg, TIER_COLORS[1].font],
    ['â—† Tier 2', 'VP / Director / Head of / General Manager',        TIER_COLORS[2].badge, TIER_COLORS[2].bg, TIER_COLORS[2].font],
    ['â–² Tier 3', 'Manager / Lead / Senior / AVP / Project Manager',  TIER_COLORS[3].badge, TIER_COLORS[3].bg, TIER_COLORS[3].font],
    ['  T4',     'Professional / Officer / Analyst / Other',          TIER_COLORS[4].badge, TIER_COLORS[4].bg, TIER_COLORS[4].font],
  ];
  legends.forEach(([icon, label, badge, bg, fontColor]) => {
    const lr = wsSummary.addRow([icon, label]);
    lr.height = 20;
    lr.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: badge } };
    lr.getCell(1).font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    lr.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
    lr.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
    lr.getCell(2).font = { size: 10, color: { argb: fontColor } };
    lr.getCell(2).alignment = { vertical: 'middle' };
    wsSummary.mergeCells(`B${lr.number}:H${lr.number}`);
  });

  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  // SHEETS 5+ â€” Per category tabs
  // â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
  for (const [cat] of Object.entries(catStats).sort((a,b) => b[1].total - a[1].total)) {
    const catRows = rows.filter(r => r.category === cat);
    const sheetName = cat.substring(0, 31);
    const wsC = wb.addWorksheet(sheetName, { views: [{ state: 'frozen', ySplit: 1 }] });
    wsC.columns = [
      { header: 'T',                key: 'tier',            width: 5  },
      { header: 'Company',          key: 'companyName',     width: 36 },
      { header: 'Person Name',      key: 'personName',      width: 30 },
      { header: 'Title / Role',     key: 'title',           width: 42 },
      { header: 'Department',       key: 'dept',            width: 18 },
      { header: 'LinkedIn Profile', key: 'linkedinProfile', width: 44 },
      { header: 'Company LinkedIn', key: 'companyLinkedIn', width: 44 },
      { header: 'Website',          key: 'companyWebsite',  width: 32 },
    ];
    styleHeader(wsC, 8, CAT_COLORS[cat] || 'FF1976D2');
    wsC.autoFilter = { from: 'A1', to: 'H1' };

    catRows.forEach(r => {
      const profileCell = r.linkedinProfile ? url(r.linkedinProfile) : '';
      const compLICell  = r.companyLinkedIn  ? url(r.companyLinkedIn) : '';
      const websiteCell = r.companyWebsite   ? url(r.companyWebsite) : '';

      const row = wsC.addRow([
        r.tier, r.companyName, r.personName, r.title, r.dept,
        profileCell, compLICell, websiteCell,
      ]);
      applyTierStyle(row, r.tier, 8);
      row.height = 18;

      // Tier badge
      const tc = TIER_COLORS[r.tier] || TIER_COLORS[4];
      const tCell = row.getCell(1);
      tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tc.badge } };
      tCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 9 };
      tCell.alignment = { horizontal: 'center', vertical: 'middle' };
    });
  }

  // â”€â”€ Write file â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
  await wb.xlsx.writeFile(xlsxPath);

  console.log('\n  â•'.repeat(30));
  console.log(`\n  âœ“  Excel saved: ${xlsxPath}`);
  console.log(`\n  Sheets:`);
  console.log(`    â­ Top Executives  â€” ${topRows.length} records (Tier 1+2)`);
  console.log(`    ðŸ‘¥ HR Contacts     â€” ${hrRows.length} records`);
  console.log(`    ðŸ“‹ All Executives  â€” ${rows.length} records`);
  console.log(`    ðŸ“Š Summary         â€” dashboard + legend`);
  console.log(`    + ${Object.keys(catStats).length} category tabs`);
  console.log(`\n  Tier breakdown:`);
  console.log(`    â˜… Tier 1 C-Suite/Founder : ${tierCounts[0]}`);
  console.log(`    â—† Tier 2 VP/Director/Head : ${tierCounts[1]}`);
  console.log(`    â–² Tier 3 Manager/Lead     : ${tierCounts[2]}`);
  console.log(`      Tier 4 Professional     : ${tierCounts[3]}`);
}

main().catch(console.error);


