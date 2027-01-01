/**
 * ============================================================
 * iCAR ASIA Marketing Master Hub — AutoImport_CSV.gs (Full Latest)
 * - รองรับ 7 โฟลเดอร์ย่อย + RTB House (.xlsx) + AppsFlyer
 * - รองรับ Media Boost: GAM > AS > *.csv, META > MEDIA > *.csv, META_2026.csv & TikTok
 * - Meta Ads Cutoff: 2026-10 (-io + lg > = Lead Gen / -io = Boost Post)
 * - Dynamic Monthly FX จาก Fact_Target_Monthly (Fallback: 34.5)
 * - Batch Write 100% (กัน Time Out)
 * - Normalized Upsert Key + Asia/Bangkok Timezone (กันแถวเบิ้ล GAM/RTB ถาวร)
 * - คอลัมน์ตรงครบ: Fact_Performance (13), Fact_Budget (13), Fact_Paid_Partner (9), Fact_Media_Boost (9)
 * - ย้ายไฟล์ที่นำเข้าสำเร็จไปไว้ใน Processed/ + Auto-cleanup 30 วัน
 * - เชื่อมต่อปุ่ม Import CSV บน Dashboard (autoImportAllCSVsFromUI)
 * ============================================================
 */

const IMPORT_CFG = {
  ROOT_FOLDER_ID: '1soOEEqic05zC8cE5cu0t1vbrWB_Gzphi',
  PROCESSED_FOLDER_NAME: 'Processed',
  DEFAULT_FX: 34.5,
  FX_SHEET: 'Fact_Target_Monthly'
};

const FACT_BUDGET_HEADERS = [
  'Date', 'Business_Unit', 'Product_Line', 'Accounting_Code',
  'Description_Raw', 'Cost_Type', 'Record_Type', 'IO_ID', 'Brand',
  'Recognized_Revenue_THB', 'Spend_Actual_THB', 'Spend_Forecast_THB', 'Note'
];

const FACT_PARTNER_HEADERS = [
  'Activity_Date', 'Install_Date', 'Partner_Name', 'Data_Source',
  'Spend_THB', 'App_Installs', 'UV', 'Leads_L1', 'Target_CPL_THB'
];

const FACT_PERF_HEADERS = [
  'Date', 'Business_Unit', 'Platform', 'OS_or_Channel',
  'UV_Raw', 'UV_Excl_Bot', 'Bot_Excluded', 'Leads_L1',
  'Leads_L2_Total', 'Leads_L2_Paid', 'Data_Source',
  'Is_Bot_Suspect', 'Rolling_30d_Median'
];

/**
 * ฟังก์ชันแกนกลาง: ใช้ร่วมกันทั้ง Trigger, Run ใน Apps Script และปุ่มบน Dashboard
 */
function executeAutoImport_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const root = DriveApp.getFolderById(IMPORT_CFG.ROOT_FOLDER_ID);
  const processedFolder = getOrCreateSubFolder_(root, IMPORT_CFG.PROCESSED_FOLDER_NAME);
  const fxMap = getFxMap_(ss);

  const importedFiles = [];
  const warnings = [];
  const errors = [];
  const summaryLog = [];

  const processFolder = (folder) => {
    const fName = folder.getName();
    if (fName === IMPORT_CFG.PROCESSED_FOLDER_NAME) return;

    const files = folder.getFiles();
    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      const lower = name.toLowerCase();

      // ข้ามไฟล์ที่ไม่ใช่ .csv / .xlsx (รวมถึง .DS_Store)
      if (!lower.endsWith('.csv') && !lower.endsWith('.xlsx')) continue;

      try {
        // --- เช็กไฟล์ Media Boost (GAM > AS > / META > MEDIA > / META_2026 / TikTok) ก่อน ---
        if (lower.endsWith('.csv')) {
          const boostRes = importMediaBoostFile_(file, ss);
          if (boostRes.matched) {
            if (boostRes.error) {
              errors.push(`${name}: ${boostRes.error}`);
              summaryLog.push(`❌ ${name}: Error - ${boostRes.error}`);
            } else if (boostRes.count > 0) {
              file.moveTo(processedFolder);
              importedFiles.push(`${name} → Fact_Media_Boost (${boostRes.count} แถว)`);
              summaryLog.push(`✅ ${name}: นำเข้า Fact_Media_Boost ${boostRes.count} แถว`);
            } else {
              warnings.push(`${name}: ไม่พบข้อมูลที่ตรงเงื่อนไข`);
              summaryLog.push(`⚠️ ${name}: ไม่พบข้อมูลที่ตรงเงื่อนไข`);
            }
            continue; // ข้ามไปไฟล์ถัดไป ไม่ให้หลุดเข้า importMetaAds_ / importGoogleAds_
          }
        }
        // --- จบส่วนเช็ก Media Boost ---

        let rows = [];
        if (lower.endsWith('.xlsx')) {
          rows = readXlsxAsRows_(file);
        } else {
          const text = file.getBlob().getDataAsString('UTF-8');
          rows = Utilities.parseCsv(text);
        }

        if (!rows || rows.length < 2) {
          warnings.push(`${name}: ไฟล์ว่างหรือไม่มีข้อมูล`);
          summaryLog.push(`⚠️ ${name}: ไฟล์ว่างหรือไม่มีข้อมูล`);
          continue;
        }

        let count = 0;
        if (lower.includes('rtb')) {
          count = importRTB_(ss, rows);
        } else if (lower.includes('affle') || lower.includes('newton')) {
          count = importNewtonAffle_(ss, rows, fxMap);
        } else if (lower.includes('meta')) {
          count = importMetaAds_(ss, rows);
        } else if (lower.includes('gam') || lower.includes('google')) {
          count = importGoogleAds_(ss, rows, name);
        } else if (lower.includes('af') || lower.includes('appsflyer')) {
          count = importAppsFlyer_(ss, rows);
        } else if (lower.includes('as ') || lower.includes('as_') || lower.includes('autospinn')) {
          count = importAutospinnLooker_(ss, rows);
        } else if (lower.includes('o2c') || lower.includes('looker')) {
          count = importO2CLooker_(ss, rows, name);
        }

        if (count > 0) {
          file.moveTo(processedFolder);
          importedFiles.push(`${name} (${count} แถว)`);
          summaryLog.push(`✅ ${name}: นำเข้า ${count} แถว`);
        } else {
          warnings.push(`${name}: ไม่พบข้อมูลที่ตรงเงื่อนไข`);
          summaryLog.push(`⚠️ ${name}: ไม่พบข้อมูลที่ตรงเงื่อนไข`);
        }
      } catch (err) {
        errors.push(`${name}: ${err.message}`);
        summaryLog.push(`❌ ${name}: Error - ${err.message}`);
      }
    }
  };

  // สแกนโฟลเดอร์หลัก + โฟลเดอร์ย่อยทั้งหมด
  processFolder(root);
  const subFolders = root.getFolders();
  while (subFolders.hasNext()) {
    processFolder(subFolders.next());
  }

  return {
    ok: errors.length === 0,
    imported: importedFiles,
    warnings: warnings,
    errors: errors,
    summaryLog: summaryLog,
    sheetName: 'Fact_Budget / Fact_Performance / Fact_Paid_Partner / Fact_Media_Boost',
    message: importedFiles.length > 0
      ? `นำเข้าสำเร็จ ${importedFiles.length} ไฟล์`
      : (errors.length > 0 ? `พบข้อผิดพลาด ${errors.length} รายการ` : 'ไม่พบไฟล์ใหม่ในโฟลเดอร์หลักหรือโฟลเดอร์ย่อย')
  };
}

/**
 * ฟังก์ชันหลัก: กดรันจาก Apps Script หรือตั้ง Time-driven Trigger รายวัน
 */
function runAutoImportAll() {
  const res = executeAutoImport_();
  Logger.log(res.summaryLog.join('\n') || res.message);
  try {
    SpreadsheetApp.getUi().alert('สรุปผลการนำเข้าข้อมูล\n\n' + (res.summaryLog.join('\n') || res.message));
  } catch (e) {
    // กรณีรันผ่าน Time-driven Trigger จะไม่มี UI
  }
}

/**
 * ฟังก์ชันสำหรับปุ่ม Import CSV บน Dashboard.html
 */
function autoImportAllCSVsFromUI() {
  try {
    return executeAutoImport_();
  } catch (e) {
    return {
      ok: false,
      imported: [],
      warnings: [],
      errors: [e.message],
      message: 'เกิดข้อผิดพลาดระหว่าง Import: ' + e.message
    };
  }
}

/* ========================= 1. META ADS ========================= */
function importMetaAds_(ss, rows) {
  const headerIdx = findHeaderRow_(rows, ['Campaign name', 'Amount spent']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iAcc = headers.findIndex(h => h.includes('account name'));
  const iDay = headers.findIndex(h => h === 'day' || h === 'date');
  const iCamp = headers.findIndex(h => h.includes('campaign name'));
  const iSpend = headers.findIndex(h => h.includes('amount spent'));

  const out = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    const day = toIsoDate_(row[iDay]);
    const camp = String(row[iCamp] || '').trim();
    if (!day || !camp) continue;

    const acc = String(row[iAcc] || '').trim();
    const spend = toNum_(row[iSpend]);
    if (spend === 0) continue;

    const parsed = parseMetaCampaign(camp, day);
    const isAS = /autospinn/i.test(acc);
    const bu = isAS ? 'Media' : (parsed.category === 'Lead Gen' || parsed.category === 'Boost Post' ? 'Media' : 'Classified');
    const prod = parsed.category === 'Lead Gen' ? 'Lead Gen'
      : parsed.category === 'Boost Post' ? 'Boost Post'
      : 'one2car';

    out.push({
      key: `${day}|META|${camp}`,
      row: toBudgetRow13_(day, bu, prod, parsed.acCode, camp, parsed.category, 'Daily_Tracking', spend, parsed.ioId, parsed.brand, 'AutoImport Meta')
    });
  }
  return upsertSheet_(ss, 'Fact_Budget', FACT_BUDGET_HEADERS, out, r => `${toIsoDate_(r[0])}|META|${String(r[4] || '').trim()}`);
}

function parseMetaCampaign(campaignName, dateVal) {
  const name = String(campaignName || '').trim();
  const lower = name.toLowerCase();
  const ym = String(dateVal || '').slice(0, 7);
  const isAfterOct26 = ym >= '2026-10';
  const hasIO = lower.includes('-io');
  const hasLG = lower.includes('lg >') || lower.includes('lg>');

  if (!hasIO) {
    return {
      category: lower.includes('-ac') ? 'Acquisition' : (lower.includes('-ba') ? 'Branding' : 'Non-IO'),
      ioId: '', brand: '', acCode: '60-3112-000'
    };
  }
  const parts = name.split('>').map(s => s.trim());
  const rawIoId = parts[0] || '';
  const isLeadGen = isAfterOct26 ? hasLG : true;
  const rawDetail = isLeadGen && hasLG ? (parts[2] || '') : (parts[1] || '');
  return {
    category: isLeadGen ? 'Lead Gen' : 'Boost Post',
    ioId: rawIoId,
    brand: rawDetail ? rawDetail.split(' ')[0] : '',
    acCode: isLeadGen ? '60-3910-000' : '60-8501-000'
  };
}

/* ========================= 2. GOOGLE ADS ========================= */
function importGoogleAds_(ss, rows, fileName) {
  const headerIdx = findHeaderRow_(rows, ['Day', 'Cost']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iDay = headers.findIndex(h => h === 'day' || h === 'date');
  const iCost = headers.findIndex(h => h.includes('cost'));
  const isAS = /as|autospinn/i.test(fileName);
  const prodName = isAS ? 'Autospinn' : 'one2car';

  const out = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const day = toIsoDate_(rows[r][iDay]);
    if (!day) continue;
    const cost = toNum_(rows[r][iCost]);
    if (cost === 0) continue;

    out.push({
      key: `${day}|GAM|${prodName}`,
      row: toBudgetRow13_(
        day,
        isAS ? 'Media' : 'Classified',
        prodName,
        '60-3121-000',
        `Google Ads - ${prodName}`,
        'SEM',
        'Daily_Tracking',
        cost,
        '', '',
        'AutoImport GAM'
      )
    });
  }
  return upsertSheet_(
    ss,
    'Fact_Budget',
    FACT_BUDGET_HEADERS,
    out,
    r => `${toIsoDate_(r[0])}|GAM|${String(r[2] || '').trim()}`
  );
}

/* ========================= 3. RTB HOUSE (.xlsx / .csv) ========================= */
function importRTB_(ss, rows) {
  const headerIdx = findHeaderRow_(rows, ['Date', 'Cost']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iDay = headers.findIndex(h => h.includes('date'));
  const iCost = headers.findIndex(h => h.includes('cost'));
  const iConv = headers.findIndex(h => h.includes('conv'));

  const budgetOut = [], partnerOut = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const day = toIsoDate_(rows[r][iDay]);
    if (!day) continue;
    const cost = toNum_(rows[r][iCost]);
    const conv = iConv >= 0 ? toNum_(rows[r][iConv]) : 0;

    budgetOut.push({
      key: `${day}|RTB|RTB House`,
      row: toBudgetRow13_(day, 'Paid_Partner', 'RTB House', '60-3110-000', 'RTB House Daily Cost', 'Retargeting', 'Daily_Tracking', cost, '', '', 'AutoImport RTB')
    });
    partnerOut.push({
      key: `${day}|RTB House`,
      row: toPartnerRow9_(day, 'RTB House', 'RTB Dashboard', cost, 0, 0, conv, '')
    });
  }
  upsertSheet_(
    ss,
    'Fact_Budget',
    FACT_BUDGET_HEADERS,
    budgetOut,
    r => `${toIsoDate_(r[0])}|RTB|${String(r[2] || '').trim()}`
  );
  return upsertSheet_(
    ss,
    'Fact_Paid_Partner',
    FACT_PARTNER_HEADERS,
    partnerOut,
    r => `${toIsoDate_(r[0])}|${String(r[2] || '').trim()}`
  );
}

/* ========================= 4. NEWTON / AFFLE (Dynamic Monthly FX) ========================= */
function importNewtonAffle_(ss, rows, fxMap) {
  const headerIdx = findHeaderRow_(rows, ['Date', 'Spend']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iDay = headers.findIndex(h => h === 'date');
  const iSpend = headers.findIndex(h => h.includes('spend'));
  const iInst = headers.findIndex(h => h.includes('install'));

  const byDate = {};
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const day = toIsoDate_(rows[r][iDay]);
    if (!day) continue;
    byDate[day] = byDate[day] || { spendUSD: 0, installs: 0 };
    byDate[day].spendUSD += toNum_(rows[r][iSpend]);
    if (iInst >= 0) byDate[day].installs += toNum_(rows[r][iInst]);
  }

  const budgetOut = [], partnerOut = [];
  Object.keys(byDate).sort().forEach(day => {
    const ym = day.slice(0, 7);
    const fx = fxMap[ym] || IMPORT_CFG.DEFAULT_FX;
    const spendTHB = Math.round(byDate[day].spendUSD * fx * 100) / 100;

    budgetOut.push({
      key: `${day}|Affle`,
      row: toBudgetRow13_(day, 'Paid_Partner', 'Affle', '60-3112-000', `Affle (Newton) @${fx} THB/USD`, 'App Install', 'Daily_Tracking', spendTHB, '', '', 'AutoImport Newton')
    });
    partnerOut.push({
      key: `${day}|Affle`,
      row: toPartnerRow9_(day, 'Affle', 'Newton Dashboard', spendTHB, byDate[day].installs, 0, 0, day)
    });
  });

  upsertSheet_(ss, 'Fact_Budget', FACT_BUDGET_HEADERS, budgetOut, r => `${toIsoDate_(r[0])}|${String(r[2] || '').trim()}`);
  return upsertSheet_(ss, 'Fact_Paid_Partner', FACT_PARTNER_HEADERS, partnerOut, r => `${toIsoDate_(r[0])}|${String(r[2] || '').trim()}`);
}

/* ========================= 5. APPSFLYER (Installs & generate_lead = L1) ========================= */
function importAppsFlyer_(ss, rows) {
  const headerIdx = findHeaderRow_(rows, ['Date', 'Media Source']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iDay = headers.findIndex(h => h === 'date');
  const iSrc = headers.findIndex(h => h.includes('media source'));
  const iInst = headers.findIndex(h => h === 'installs');
  const iLead = headers.findIndex(h => h.includes('generate_lead') && !h.includes('final'));

  const byKey = {};
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const day = toIsoDate_(rows[r][iDay]);
    if (!day) continue;
    const src = String(rows[r][iSrc] || 'Organic').trim();
    const k = `${day}|${src}`;
    byKey[k] = byKey[k] || { day, src, inst: 0, l1: 0 };
    if (iInst >= 0) byKey[k].inst += toNum_(rows[r][iInst]);
    if (iLead >= 0) byKey[k].l1 += toNum_(rows[r][iLead]);
  }

  const out = Object.values(byKey).map(v => ({
    key: `${v.day}|AF: ${v.src}`,
    row: toPartnerRow9_(v.day, `AF: ${v.src}`, 'AppsFlyer', 0, v.inst, 0, v.l1, v.day)
  }));

  return upsertSheet_(ss, 'Fact_Paid_Partner', FACT_PARTNER_HEADERS, out, r => `${toIsoDate_(r[0])}|${String(r[2] || '').trim()}`);
}

/* ========================= 6. AUTOSPINN LOOKER (Cumulative -> Daily) ========================= */
function importAutospinnLooker_(ss, rows) {
  const headerIdx = findHeaderRow_(rows, ['Date', 'channel']);
  if (headerIdx === -1) return 0;

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const iDay = headers.findIndex(h => h === 'date');
  const iPlat = headers.findIndex(h => h.includes('platform'));
  const iCh = headers.findIndex(h => h.includes('channel'));
  const iUsers = headers.findIndex(h => h.includes('user'));

  const items = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const day = toIsoDate_(rows[r][iDay]);
    if (!day) continue;
    items.push({
      day,
      ym: day.slice(0, 7),
      platform: String(rows[r][iPlat] || 'Non-App').trim(),
      channel: String(rows[r][iCh] || 'Others').trim(),
      cum: toNum_(rows[r][iUsers])
    });
  }

  items.sort((a, b) => a.ym.localeCompare(b.ym) || a.channel.localeCompare(b.channel) || a.day.localeCompare(b.day));

  const prev = {};
  const out = items.map(it => {
    const pk = `${it.ym}|${it.channel}`;
    const daily = prev[pk] !== undefined ? (it.cum - prev[pk]) : it.cum;
    prev[pk] = it.cum;
    return {
      key: `${it.day}|Autospinn|${it.channel}`,
      row: [it.day, it.ym, 'Autospinn', it.platform, it.channel, daily, it.cum]
    };
  });

  return upsertSheet_(ss, 'Fact_Autospinn_Perf',
    ['Date', 'Year_Month', 'Site', 'Platform', 'Channel', 'UV_Daily', 'UV_Cumulative'],
    out, r => `${toIsoDate_(r[0])}|${String(r[2] || '').trim()}|${String(r[4] || '').trim()}`
  );
}

/* ========================= 7. O2C LOOKER (UV Cumulative + Leads Daily + LV2) ========================= */
function importO2CLooker_(ss, rows, fileName) {
  const lowerName = String(fileName || '').toLowerCase();

  // --- กรณี A: ไฟล์ O2C _ LV2 (รายเดือน) ---
  if (lowerName.includes('lv2')) {
    const headerIdx = findHeaderRow_(rows, ['year month', 'lvl']);
    if (headerIdx === -1) return 0;

    const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
    const iYM = headers.findIndex(h => h.includes('year month'));
    const iUV = headers.findIndex(h => h === 'uv' || h.includes('uv'));
    const iL1 = headers.findIndex(h => h.includes('lvl.1') || h.includes('lvl 1'));
    const iL2 = headers.findIndex(h => h.includes('lvl.2') || h.includes('lvl 2'));
    const segment = lowerName.includes('paid') ? 'Paid' : 'Total';

    const out = [];
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const rawYM = String(rows[r][iYM] || '').trim();
      if (!rawYM) continue;
      const d = new Date(rawYM);
      const ym = isNaN(d.getTime()) ? rawYM.slice(0, 7) : Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM');
      out.push({
        key: `${ym}|${segment}`,
        row: [ym, segment, iUV >= 0 ? toNum_(rows[r][iUV]) : 0, iL1 >= 0 ? toNum_(rows[r][iL1]) : 0, iL2 >= 0 ? toNum_(rows[r][iL2]) : 0]
      });
    }
    return upsertSheet_(ss, 'Fact_O2C_LV2',
      ['Year_Month', 'Segment', 'UV', 'Leads_L1', 'Leads_L2'],
      out, r => `${String(r[0]).slice(0, 7)}|${String(r[1] || '').trim()}`
    );
  }

  // --- กรณี B: ไฟล์ O2C > LK > UV (ยอดสะสม MTD UVs -> คำนวณ Delta รายวัน) ---
  if (lowerName.includes('> uv') || lowerName.includes('_uv_') || lowerName.includes(' uv ')) {
    const headerIdx = findHeaderRow_(rows, ['date', 'channel']);
    if (headerIdx === -1) return 0;

    const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
    const iDay = headers.findIndex(h => h === 'date');
    const iPlat = headers.findIndex(h => h.includes('platform'));
    const iCh = headers.findIndex(h => h.includes('channel'));
    const iVal = headers.findIndex(h => h.includes('uv') || h.includes('user'));
    if (iDay === -1 || iCh === -1 || iVal === -1) return 0;

    const items = [];
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const day = toIsoDate_(rows[r][iDay]);
      if (!day) continue;
      items.push({
        day,
        ym: day.slice(0, 7),
        platform: iPlat >= 0 ? String(rows[r][iPlat] || 'Non-App').trim() : 'Non-App',
        channel: String(rows[r][iCh] || 'Others').trim(),
        cum: toNum_(rows[r][iVal])
      });
    }
    items.sort((a, b) => a.ym.localeCompare(b.ym) || a.channel.localeCompare(b.channel) || a.day.localeCompare(b.day));

    const prev = {};
    const out = items.map(it => {
      const pk = `${it.ym}|${it.platform}|${it.channel}`;
      const daily = prev[pk] !== undefined ? (it.cum - prev[pk]) : it.cum;
      prev[pk] = it.cum;
      const osCh = it.platform.toLowerCase() === 'app' ? it.channel : `${it.platform} - ${it.channel}`;
      return {
        key: `${it.day}|${osCh}`,
        row: [it.day, osCh, Math.max(0, daily)]
      };
    });

    return upsertFactPerfField_(ss, out, 'UV_Raw');
  }

  // --- กรณี C: ไฟล์ O2C > LK > LD (ยอดรายวัน Leads) ---
  if (lowerName.includes('> ld') || lowerName.includes('_ld_') || lowerName.includes(' ld ') || lowerName.includes('lead')) {
    const headerIdx = findHeaderRow_(rows, ['date', 'channel']);
    if (headerIdx === -1) return 0;

    const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
    const iDay = headers.findIndex(h => h === 'date');
    const iPlat = headers.findIndex(h => h.includes('platform'));
    const iCh = headers.findIndex(h => h.includes('channel'));
    const iVal = headers.findIndex(h => h.includes('lead'));
    if (iDay === -1 || iCh === -1 || iVal === -1) return 0;

    const out = [];
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const day = toIsoDate_(rows[r][iDay]);
      if (!day) continue;
      const platform = iPlat >= 0 ? String(rows[r][iPlat] || 'Non-App').trim() : 'Non-App';
      const channel = String(rows[r][iCh] || 'Others').trim();
      const osCh = platform.toLowerCase() === 'app' ? channel : `${platform} - ${channel}`;
      out.push({
        key: `${day}|${osCh}`,
        row: [day, osCh, toNum_(rows[r][iVal])]
      });
    }
    return upsertFactPerfField_(ss, out, 'Leads_L1');
  }

  return 0;
}

/* ========================= ROW BUILDERS & BATCH WRITE ========================= */
function toBudgetRow13_(day, bu, prod, ac, desc, costType, recType, spend, ioId, brand, note) {
  return [
    day, bu, prod, ac, desc, costType, recType,
    ioId || '', brand || '', 0, spend, spend, note || 'AutoImport'
  ];
}

function toPartnerRow9_(day, partner, source, spend, installs, uv, leadsL1, installDate) {
  return [
    day, installDate || '', partner, source,
    spend || 0, installs || 0, uv || 0, leadsL1 || 0, 0
  ];
}

function upsertFactPerfField_(ss, records, targetField) {
  if (!records || records.length === 0) return 0;

  let sh = ss.getSheetByName('Fact_Performance');
  if (!sh) {
    sh = ss.insertSheet('Fact_Performance');
    sh.getRange(1, 1, 1, FACT_PERF_HEADERS.length).setValues([FACT_PERF_HEADERS]);
  }

  const lastRow = sh.getLastRow();
  const data = lastRow >= 2
    ? sh.getRange(2, 1, lastRow - 1, FACT_PERF_HEADERS.length).getValues()
    : [];

  const normKey_ = (k) => String(k || '').trim().toLowerCase().replace(/\s+/g, ' ');

  const keyMap = {};
  data.forEach((r, idx) => {
    const k = normKey_(`${toIsoDate_(r[0])}|${String(r[3] || '').trim()}`);
    if (k) keyMap[k] = idx;
  });

  const targetColIdx = targetField === 'UV_Raw' ? 4 : 7;

  records.forEach(rec => {
    const day = rec.row[0];
    const osCh = String(rec.row[1] || '').trim();
    const val = rec.row[2];
    const platform = /android|ios/i.test(osCh) ? 'App' : 'Non-App';
    const key = normKey_(`${day}|${osCh}`);
    const idx = keyMap[key];

    if (idx !== undefined) {
      data[idx][targetColIdx] = val;
    } else {
      const newRow = [
        day, 'one2car', platform, osCh, 0, 0, 0, 0, 0, 0, 'Looker', false, 0
      ];
      newRow[targetColIdx] = val;
      keyMap[key] = data.length;
      data.push(newRow);
    }
  });

  if (data.length > 0) {
    sh.getRange(2, 1, data.length, FACT_PERF_HEADERS.length).setValues(data);
  }
  return records.length;
}

function upsertSheet_(ss, sheetName, headers, records, keyFn) {
  if (!records || records.length === 0) return 0;

  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  const lastRow = sh.getLastRow();
  const data = lastRow >= 2
    ? sh.getRange(2, 1, lastRow - 1, headers.length).getValues()
    : [];

  const normKey_ = (k) => String(k || '').trim().toLowerCase().replace(/\s+/g, ' ');

  const keyMap = {};
  data.forEach((r, idx) => {
    const k = normKey_(keyFn(r));
    if (k) keyMap[k] = idx;
  });

  records.forEach(rec => {
    const k = normKey_(rec.key);
    if (!k) return;

    const idx = keyMap[k];
    if (idx !== undefined) {
      data[idx] = rec.row;
    } else {
      keyMap[k] = data.length;
      data.push(rec.row);
    }
  });

  if (data.length > 0) {
    sh.getRange(2, 1, data.length, headers.length).setValues(data);
  }
  return records.length;
}

/* ========================= GENERAL HELPERS ========================= */
function readXlsxAsRows_(file) {
  const temp = Drive.Files.copy(
    { name: `_tmp_${file.getName()}`, mimeType: MimeType.GOOGLE_SHEETS },
    file.getId()
  );
  const tmpSS = SpreadsheetApp.openById(temp.id);
  const rows = tmpSS.getSheets()[0].getDataRange().getValues();
  DriveApp.getFileById(temp.id).setTrashed(true);
  return rows;
}

function getFxMap_(ss) {
  const sh = ss.getSheetByName(IMPORT_CFG.FX_SHEET);
  const fxMap = {};
  if (!sh) return fxMap;

  const data = sh.getDataRange().getValues();
  if (data.length < 2) return fxMap;

  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const iYM = headers.findIndex(h => h.includes('year_month'));
  const iFX = headers.findIndex(h => h.includes('fx_rate'));
  if (iYM === -1 || iFX === -1) return fxMap;

  for (let r = 1; r < data.length; r++) {
    const rawYM = data[r][iYM];
    const ym = (rawYM instanceof Date && !isNaN(rawYM.getTime()))
      ? Utilities.formatDate(rawYM, 'Asia/Bangkok', 'yyyy-MM')
      : String(rawYM || '').trim().slice(0, 7);
    const fx = toNum_(data[r][iFX]);
    if (ym && fx > 0) fxMap[ym] = fx;
  }
  return fxMap;
}

function getOrCreateSubFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function findHeaderRow_(rows, mustHaveKeywords) {
  const maxScan = Math.min(rows.length, 20);
  for (let i = 0; i < maxScan; i++) {
    const joined = rows[i].map(c => String(c).toLowerCase()).join('|');
    if (mustHaveKeywords.every(k => joined.includes(k.toLowerCase()))) return i;
  }
  return -1;
}

function toIsoDate_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd');
}

function toNum_(val) {
  if (typeof val === 'number') return val;
  const cleaned = String(val || '').replace(/[\s,฿$]/g, '');
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * ย้ายไฟล์ในโฟลเดอร์ Processed ที่แก้ไขล่าสุดเกิน 30 วันไปที่ถังขยะ (Trash)
 */
function cleanupOldProcessedFiles() {
  const PROCESSED_FOLDER_ID = '1S2X6HN-6hncTGzZXPcuY2Y8Eb3mc3d59';
  const RETENTION_DAYS = 30;

  const folder = DriveApp.getFolderById(PROCESSED_FOLDER_ID);
  const files = folder.getFiles();

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - RETENTION_DAYS);

  let trashedCount = 0;

  while (files.hasNext()) {
    const file = files.next();
    if (file.getLastUpdated() < cutoffDate) {
      file.setTrashed(true);
      trashedCount++;
      Logger.log(`Trashed: ${file.getName()} (Last updated: ${file.getLastUpdated()})`);
    }
  }

  Logger.log(`Cleanup complete. Total trashed files: ${trashedCount}`);
}

/**
 * Recalculate Bot Filter (Clean Baseline + Ratio Cap)
 */
function recalculateBotFilter() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Fact_Performance');
  if (!sh) throw new Error('ไม่พบแท็บ Fact_Performance');

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  const numCols = 13;
  const data = sh.getRange(2, 1, lastRow - 1, numCols).getValues();

  const directCleanVals = [];
  data.forEach(r => {
    const day = toIsoDate_(r[0]);
    const ch = String(r[3] || '').toLowerCase();
    const uvRaw = toNum_(r[4]);
    if (ch.includes('direct') && day >= '2026-04-01' && day <= '2026-06-30' && uvRaw > 0) {
      directCleanVals.push(uvRaw);
    }
  });
  const directCleanDailyBaseline = directCleanVals.length > 0
    ? directCleanVals.reduce((a, b) => a + b, 0) / directCleanVals.length
    : 7700;
  const directDailyCap = directCleanDailyBaseline * 2.5;

  const byChannel = {};
  data.forEach((r, idx) => {
    const day = toIsoDate_(r[0]);
    const ch = String(r[3] || '').trim();
    if (!day || !ch) return;
    if (!byChannel[ch]) byChannel[ch] = [];
    byChannel[ch].push({ idx, day, uvRaw: toNum_(r[4]) });
  });

  let flaggedCount = 0;
  let totalBotExcluded = 0;

  Object.keys(byChannel).forEach(ch => {
    const items = byChannel[ch].sort((a, b) => a.day.localeCompare(b.day));
    const isDirect = ch.toLowerCase().includes('direct');

    items.forEach((it, i) => {
      let baseline = 0;
      let isBot = false;
      let uvExclBot = it.uvRaw;
      let botExcluded = 0;

      if (isDirect) {
        baseline = Math.round(directCleanDailyBaseline);
        if (it.uvRaw > directDailyCap) {
          isBot = true;
          uvExclBot = Math.round(directCleanDailyBaseline);
          botExcluded = Math.max(0, it.uvRaw - uvExclBot);
        }
      } else {
        const winStart = Math.max(0, i - 30);
        const winVals = items.slice(winStart, i).map(x => x.uvRaw).filter(v => v > 0).sort((a, b) => a - b);
        if (winVals.length >= 7) {
          const mid = Math.floor(winVals.length / 2);
          baseline = winVals.length % 2 === 0
            ? (winVals[mid - 1] + winVals[mid]) / 2
            : winVals[mid];
          if (it.uvRaw > baseline * 3 && (it.uvRaw - baseline) > 15000) {
            isBot = true;
            uvExclBot = Math.round(baseline);
            botExcluded = Math.max(0, it.uvRaw - uvExclBot);
          }
        } else {
          baseline = it.uvRaw;
        }
      }

      if (isBot) {
        flaggedCount++;
        totalBotExcluded += botExcluded;
      }

      data[it.idx][5] = uvExclBot;
      data[it.idx][6] = botExcluded;
      data[it.idx][11] = isBot;
      data[it.idx][12] = Math.round(baseline);
    });
  });

  sh.getRange(2, 1, data.length, numCols).setValues(data);
  Logger.log(`Bot Filter Complete | Direct Clean Baseline: ${Math.round(directCleanDailyBaseline)}/day | Flagged rows: ${flaggedCount} | Total Bot Excluded: ${Math.round(totalBotExcluded).toLocaleString()}`);
}

/**
 * Media Boost Importer
 * - รองรับ GAM > AS > *.csv (Google Ads Manager)
 * - รองรับ META > MEDIA > *.csv, META_2026.csv และ Autospinn.Fans-*.csv (Meta)
 * - รองรับ Tiktok Ads*.csv (TikTok)
 * - แยก Category และ AC_Code อัตโนมัติ:
 *     • มี IO                    → Client Promoted (Media · 60-8501-000)
 *     • มี O2C / O2C-AC / O2C-BA → In-house (one2car) (Meta: 60-3112-000, TikTok: 60-3110-000)
 *     • อื่นๆ                    → In-house / Editorial (Media · 60-8501-000 หรือ Meta: 60-3112-000)
 * - ตัดรหัส IO ออกจากคอลัมน์ Campaign_Name อัตโนมัติ
 */
function importMediaBoostFile_(file, ss) {
  const name = file.getName();
  const isMeta = /meta/i.test(name);
  const isGAM = /gam/i.test(name);
  const isTikTok = /tiktok/i.test(name);
  if (!isMeta && !isGAM && !isTikTok) return { matched: false };

  let sh = ss.getSheetByName('Fact_Media_Boost');
  if (!sh) {
    sh = ss.insertSheet('Fact_Media_Boost');
    sh.appendRow([
      'Date', 'Year_Month', 'Platform', 'Category',
      'IO_ID', 'Campaign_Name', 'Spend_THB', 'Source_File', 'AC_Code'
    ]);
  }

  const content = file.getBlob().getDataAsString('UTF-8');
  const rows = Utilities.parseCsv(content);
  if (rows.length < 2) return { matched: true, count: 0 };

  let headerIdx = -1;
  for (let i = 0; i < Math.min(10, rows.length); i++) {
    const line = rows[i].map(c => String(c || '').trim().toLowerCase());
    if (isGAM && line.includes('day') && line.includes('campaign') && line.includes('cost')) {
      headerIdx = i; break;
    }
    if (isMeta && line.includes('campaign name') && line.some(c => c.includes('amount spent'))) {
      headerIdx = i; break;
    }
    if (isTikTok && line.includes('by day') && line.includes('campaign name') && line.includes('spend')) {
      headerIdx = i; break;
    }
  }
  if (headerIdx === -1) return { matched: true, count: 0, error: 'ไม่พบ Header ที่รองรับ' };

  const headers = rows[headerIdx].map(h => String(h || '').trim().toLowerCase());
  const idx = (pred) => headers.findIndex(pred);

  let cDate = -1;
  if (isGAM) {
    cDate = idx(h => h === 'day');
  } else if (isTikTok) {
    cDate = idx(h => h === 'by day');
  } else {
    cDate = idx(h => h === 'day');
    if (cDate === -1) cDate = idx(h => h === 'starts' || h === 'reporting starts');
  }

  const cCamp = isGAM
    ? idx(h => h === 'campaign')
    : idx(h => h === 'campaign name');
  const cAdSet = isMeta ? idx(h => h === 'ad set name') : -1;
  const cSpend = isGAM
    ? idx(h => h === 'cost')
    : (isTikTok ? idx(h => h === 'spend') : idx(h => h.includes('amount spent')));

  const platformName = isGAM ? 'Google Ads Manager' : (isTikTok ? 'TikTok' : 'Meta');
  const outRows = [];

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.length <= Math.max(cCamp, cSpend)) continue;

    const rawDate = cDate >= 0 ? String(row[cDate] || '').trim().slice(0, 10) : '';
    const camp = String(row[cCamp] || '').trim();
    const adSet = cAdSet >= 0 ? String(row[cAdSet] || '').trim() : '';
    const spend = Number(String(row[cSpend] || 0).replace(/,/g, '')) || 0;
    if (!camp || spend <= 0) continue;

    const fullText = `${camp} ${adSet}`;
    const hasIO = /\bIO\b|-IO-|IO-/i.test(fullText);
    const hasO2C = /o2c|o2c-ac|o2c-ba|one2car/i.test(fullText);

    const ioMatch = fullText.match(/(\d+-IO-[A-Z]+-\d+(?:-\d+)?|IO-[A-Z]+-\d{4}-\d+)/i);
    const ioId = hasIO ? (ioMatch ? ioMatch[1].toUpperCase() : 'IO-UNSPECIFIED') : '';

    let category = 'In-house / Editorial';
    let acCode = '60-8501-000';

    if (hasIO) {
      category = 'Client Promoted';
      acCode = '60-8501-000';
    } else if (hasO2C) {
      category = 'In-house (one2car)';
      acCode = isMeta ? '60-3112-000' : '60-3110-000';
    } else if (isMeta) {
      category = 'In-house / Editorial';
      acCode = '60-3112-000';
    }

    let cleanCamp = camp;
    if (ioId && ioId !== 'IO-UNSPECIFIED') {
      const escaped = ioId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      cleanCamp = cleanCamp.replace(new RegExp(escaped, 'gi'), '');
    }
    cleanCamp = cleanCamp.replace(/^[\s:>\-–]+/, '').replace(/\s{2,}/g, ' ').trim();

    const ym = rawDate ? rawDate.slice(0, 7) : '';

    outRows.push([
      rawDate,
      ym,
      platformName,
      category,
      ioId,
      cleanCamp,
      spend,
      name,
      acCode
    ]);
  }

  if (outRows.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, outRows.length, outRows[0].length).setValues(outRows);
  }
  return { matched: true, count: outRows.length };
}

/**
 * ตัดรหัส IO ออกจากคอลัมน์ F (Campaign_Name) ในแท็บ Fact_Media_Boost
 */
function cleanCampaignNamesInBoost() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Fact_Media_Boost');
  if (!sh) return;

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;

  const rangeEF = sh.getRange(2, 5, lastRow - 1, 2);
  const values = rangeEF.getValues();

  const cleanedF = values.map(([ioId, campName]) => {
    let name = String(campName || '').trim();
    const io = String(ioId || '').trim();

    if (io && io !== 'IO-UNSPECIFIED') {
      const escaped = io.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      name = name.replace(new RegExp(escaped, 'gi'), '');
    }
    name = name.replace(/^[\s:>\-–]+/, '').replace(/\s{2,}/g, ' ').trim();
    return [name];
  });

  sh.getRange(2, 6, cleanedF.length, 1).setValues(cleanedF);
  Logger.log(`✅ ล้างรหัส IO ออกจากคอลัมน์ F เรียบร้อยแล้ว (${cleanedF.length} แถว)`);
}
