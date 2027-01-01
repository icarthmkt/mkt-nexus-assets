/**
 * ============================================================
 * Sync_Reconcile.gs
 * 1. syncInvoiceFromActual()  -> ดึงยอด Invoice จริงจาก Y26 Actual / Y27 Actual
 *    เข้า Fact_Budget เป็น Record_Type = 'Invoice_Final' (แบบ Batch Write + Upsert)
 * 2. importNonPlatformBase()  -> ดึงฐานข้อมูล Non-Platform (Trade Marketing, Tools, Offline)
 *    จาก Y26 Daily เข้า Fact_Budget (ข้าม Meta, Google Ads, RTB, Affle กันซ้ำ)
 * 3. appendManualBudgetRow()  -> รับข้อมูลจากหน้าฟอร์ม Daily Input ใน Dashboard.html
 * ============================================================
 */

const RECON_CFG = {
  BUDGET_SS_ID: '10GQwZjiYb2cvKrU6d26tltv3ZZwy41V8fFiYLK2mUdI', // <-- ใส่ ID ไฟล์ Marketing Budget
  FACT_BUDGET_SHEET: 'Fact_Budget',
  ACTUAL_TABS: [
    { sheetName: 'Y26 Actual', year: '2026' },
    { sheetName: 'Y27 Actual', year: '2027' }
  ],
  DAILY_BASE_TAB: 'Y26 Daily',
  // กรองออกด้วยเลข Index จากคอลัมน์ A โดยตรง (GAM, META, RTB)
  SKIP_INDICES: [1, 5, 10, 11, 12, 13, 15, 29],
  // กรองสำรองด้วยคำสำคัญ (กันกรณี Affle/Newton หรือรายการใหม่ที่ยังไม่มี Index)
  SKIP_KEYWORDS: ['google', 'sem-google', 'meta', 'fb ad', 'facebook', 'rtb', 'affle', 'newton', 'boost youtube']
};

/**
 * 1) ปุ่ม Sync Invoice: ดึงยอดรายเดือนจาก Y26/Y27 Actual -> Fact_Budget (Invoice_Final)
 */
function syncInvoiceFromActual() {
  const hubSS = SpreadsheetApp.getActiveSpreadsheet();
  const budgetSS = SpreadsheetApp.openById(RECON_CFG.BUDGET_SS_ID);
  const monthNames = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  const records = [];
  RECON_CFG.ACTUAL_TABS.forEach(cfg => {
    const sh = budgetSS.getSheetByName(cfg.sheetName);
    if (!sh) return;
    const rows = sh.getDataRange().getValues();
    if (rows.length < 4) return;

    // หาแถว Header ที่มีชื่อเดือน (Jan..Dec)
    let hIdx = -1;
    for (let i = 0; i < Math.min(10, rows.length); i++) {
      const joined = rows[i].map(c => String(c).trim().toLowerCase()).join('|');
      if (joined.includes('jan') && joined.includes('feb')) { hIdx = i; break; }
    }
    if (hIdx === -1) return;

    const headers = rows[hIdx].map(h => String(h).trim().toLowerCase());
    const monthCols = {};
    monthNames.forEach((m, idx) => {
      const cIdx = headers.findIndex(h => h.startsWith(m));
      if (cIdx !== -1) monthCols[idx] = cIdx;
    });

    for (let r = hIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      const infoRaw = String(row[1] || '').trim(); // Col B: AC Code + Name
      const descRaw = String(row[2] || '').trim(); // Col C: Description
      if (!infoRaw || !/\d{2}-\d{4}-\d{3}/.test(infoRaw)) continue;

      const acMatch = infoRaw.match(/(\d{2}-\d{4}-\d{3})/);
      const acCode = acMatch ? acMatch[1] : '';
      const mapped = mapBuProductByDesc_(descRaw, infoRaw);

      Object.keys(monthCols).forEach(mIdxStr => {
        const mIdx = Number(mIdxStr);
        const val = toNum_(row[monthCols[mIdx]]);
        if (val === 0) return;

        // --- Auto-Cutoff: บังคับรอวันออกบิลเฉพาะกลุ่ม GAM, META, RTB ---
        const today = new Date();
        const idxVal = Number(row[0]);
        const isPlatformGAMMeta = [1, 5, 10, 11, 12, 13, 15].includes(idxVal) || /google|sem-google|fb ad|facebook|meta/i.test(`${infoRaw} ${descRaw}`);
        const isPlatformRTB = idxVal === 29 || /rtb/i.test(`${infoRaw} ${descRaw}`);

        if (isPlatformGAMMeta) {
          const readyDate = new Date(Number(cfg.year), mIdx + 1, 4); // หลังวันที่ 3
          if (today < readyDate) return;
        }
        if (isPlatformRTB) {
          const readyDate = new Date(Number(cfg.year), mIdx + 1, 8); // หลังวันที่ 7
          if (today < readyDate) return;
        }
        // รายการอื่นๆ (Trade Marketing / Offline / Tools): ไม่ติดเงื่อนไข ดึงตามรอบที่ Finance ปิดยอดได้เลย
        // ------------------------------------------------------------------
        

        // ใช้วันสิ้นเดือนเป็น Date ของ Invoice_Final
        const lastDay = new Date(Number(cfg.year), mIdx + 1, 0);
        const dayStr = Utilities.formatDate(lastDay, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        const key = `${dayStr}|INV|${acCode}|${descRaw}`;

        records.push({
          key,
          row: toBudgetRow13_(
            dayStr,
            mapped.bu,
            mapped.product,
            acCode,
            `${acCode} ${descRaw}`.trim(),
            mapped.costType,
            'Invoice_Final',
            val,
            '', '',
            `Sync Invoice from ${cfg.sheetName}`
          )
        });
      });
    }
  });

  const count = upsertSheet_(
    hubSS,
    RECON_CFG.FACT_BUDGET_SHEET,
    FACT_BUDGET_HEADERS,
    records,
    r => `${toIsoDate_(r[0])}|INV|${r[3]}|${String(r[4] || '').replace(/^\d{2}-\d{4}-\d{3}\s*/, '').trim()}`
  );
  return { ok: true, count, message: `Sync Invoice สำเร็จ: อัปเดต ${count} รายการ (Invoice_Final)` };
}

/**
 * 2) ดึงฐานข้อมูล Non-Platform จาก Y26 Daily -> Fact_Budget (Daily_Tracking)
 *    ข้ามยอดแพลตฟอร์มที่ AutoImport ดึงอยู่แล้ว เพื่อกันยอดเบิ้ล
 */
function importNonPlatformBaseFromY26Daily() {
  const hubSS = SpreadsheetApp.getActiveSpreadsheet();
  const budgetSS = SpreadsheetApp.openById(RECON_CFG.BUDGET_SS_ID);
  const sh = budgetSS.getSheetByName(RECON_CFG.DAILY_BASE_TAB);
  if (!sh) return { ok: false, message: `ไม่พบแท็บ ${RECON_CFG.DAILY_BASE_TAB}` };

  const rows = sh.getDataRange().getValues();
  const records = [];
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    const indexVal = Number(row[0]); // Col A: Index
    if (RECON_CFG.SKIP_INDICES.includes(indexVal)) continue;
    const infoRaw = String(row[1] || '').trim(); // Col B: AC Code + Name
    const descRaw = String(row[2] || '').trim(); // Col C: Description
    const dayStr = toIsoDate_(row[3]);           // Col D: Date
    const amount = toNum_(row[4]);               // Col E: Amount
    const note = String(row[5] || '').trim();    // Col F: Remark/Note

    if (!dayStr || amount === 0) continue;
    const combined = `${infoRaw} ${descRaw}`.toLowerCase();
    // ข้ามแพลตฟอร์มที่ AutoImport เก็บรายวันอยู่แล้ว
    if (RECON_CFG.SKIP_KEYWORDS.some(k => combined.includes(k))) continue;

    const acMatch = infoRaw.match(/(\d{2}-\d{4}-\d{3})/);
    const acCode = acMatch ? acMatch[1] : '';
    const mapped = mapBuProductByDesc_(descRaw, infoRaw);
    const fullDesc = `${acCode} ${descRaw}${note ? ' - ' + note : ''}`.trim();
    const key = `${dayStr}|BASE|${acCode}|${fullDesc}`;

    records.push({
      key,
      row: toBudgetRow13_(
        dayStr,
        mapped.bu,
        mapped.product,
        acCode,
        fullDesc,
        mapped.costType,
        'Daily_Tracking',
        amount,
        '', '',
        'Base from Y26 Daily'
      )
    });
  }

  const count = upsertSheet_(
    hubSS,
    RECON_CFG.FACT_BUDGET_SHEET,
    FACT_BUDGET_HEADERS,
    records,
    r => `${toIsoDate_(r[0])}|BASE|${r[3]}|${r[4]}`
  );
  return { ok: true, count, message: `ดึงฐาน Non-Platform จาก Y26 Daily สำเร็จ: ${count} รายการ` };
}

/**
 * 3) บันทึกยอด Daily Input จากฟอร์มหน้า Dashboard.html -> Fact_Budget (13 คอลัมน์)
 */
function appendManualBudgetRow(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(RECON_CFG.FACT_BUDGET_SHEET);
  if (!sh) {
    sh = ss.insertSheet(RECON_CFG.FACT_BUDGET_SHEET);
    sh.getRange(1, 1, 1, FACT_BUDGET_HEADERS.length).setValues([FACT_BUDGET_HEADERS]);
  }

  const day = toIsoDate_(payload.date);
  const amount = toNum_(payload.amount);
  if (!day || amount <= 0) {
    return { ok: false, message: 'กรุณาระบุวันที่และจำนวนเงินที่มากกว่า 0' };
  }

  const row = toBudgetRow13_(
    day,
    payload.bu || 'Classified',
    payload.product || 'one2car (Trade Marketing)',
    payload.acCode || '',
    payload.description || '',
    payload.costType || 'Offline/Tools',
    payload.recordType || 'Daily_Tracking',
    amount,
    payload.ioId || '',
    payload.brand || '',
    payload.note || 'Manual Daily Input'
  );

  sh.appendRow(row);
  return { ok: true, message: `บันทึกเรียบร้อย: ${day} | ${payload.acCode} | ฿${amount.toLocaleString()}` };
}

/**
 * Helper: แปลง Description -> BU / Product_Line / Cost_Type อัตโนมัติ
 */
function mapBuProductByDesc_(descRaw, infoRaw) {
  const s = `${descRaw} ${infoRaw}`.toLowerCase();
  if (s.includes('lead gen')) return { bu: 'Media', product: 'Lead Gen', costType: 'Lead Gen' };
  if (s.includes('boost') || s.includes('live by client')) return { bu: 'Media', product: 'Boost Post', costType: 'Boost Post' };
  if (s.includes('as ') || s.includes('autospinn')) return { bu: 'Media', product: 'Autospinn', costType: 'Media' };
  if (s.includes('o2c > tm') || s.includes('tm dealers') || s.includes('offline')) {
    return { bu: 'Classified', product: 'one2car (Trade Marketing)', costType: 'Trade Marketing' };
  }
  if (s.includes('ic -') || s.includes('marketing tools') || s.includes('subscription')) {
    return { bu: 'CENTER', product: 'Center / Shared Cost', costType: 'Tools & Subscription' };
  }
  if (s.includes('rtb') || s.includes('affle')) return { bu: 'Paid_Partner', product: s.includes('affle') ? 'Affle' : 'RTB House', costType: 'Paid Partner' };
  return { bu: 'Classified', product: 'one2car', costType: 'Online Marketing' };
}
