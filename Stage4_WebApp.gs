/**
 * Stage4_WebApp.gs — ตัวหลักสำหรับ Web App (Marketing Nexus)
 * ทำหน้าที่ให้บริการหน้าเว็บ Dashboard.html และดึงข้อมูลจากทุกแท็บที่เกี่ยวข้อง
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Marketing Nexus | iCarAsia Thailand')
    .setFaviconUrl('https://raw.githubusercontent.com/icarthmkt/mkt-nexus-assets/main/favicon.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();

  const toNum_ = v => Number(String(v || 0).replace(/,/g, '')) || 0;

  const readSheet = (name) => {
    const targetName = String(name).trim().toLowerCase();
    const sh = ss.getSheets().find(s => s.getName().trim().toLowerCase() === targetName);
    if (!sh) return [];
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers = data[0].map(h => String(h).trim());

    return data.slice(1)
      .filter(row => row.some(cell => cell !== '' && cell !== null))
      .map(row => {
        const obj = {};
        headers.forEach((h, i) => {
          let v = row[i];
          if (v instanceof Date) {
            v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
          }
          obj[h] = v;
        });
        return obj;
      });
  };

  const summary = readSheet('Summary_Monthly');
  const allPerf = readSheet('Fact_Performance');
  const perf = allPerf.slice(-350); // ใช้แสดงกราฟรายวันใน Bot Monitor
  const partners = readSheet('Fact_Paid_Partner');
  const targets = readSheet('Fact_Target_Monthly');
  const ioList = readSheet('Dim_Agency_IO');
  const acMapping = readSheet('Dim_AC_Mapping');
  const acMaster = readSheet('Dim_AC_Master');
  const budgetAC = readSheet('Fact_Budget_AC');
  const autospinnPerf = readSheet('Fact_Autospinn_Perf');
  const mediaBoost = readSheet('Fact_Media_Boost');

  // สร้าง Map รวมยอดรายเดือนจาก allPerf (Fact_Performance ทั้งหมด ไม่ตัด 350 แถว)
  const perfMonthlyMap = {};
  allPerf.forEach(r => {
    const ym = String(r.Date || '').slice(0, 7);
    if (!ym) return;
    const ch = String(r.OS_or_Channel || r.Channel || 'Others').trim();
    // แก้บั๊ก: ตัดคำว่า app ออก และกันคำว่า non-app ไม่ให้ถูกจัดเป็น App
    const grp = (!/non-app/i.test(ch) && /ios|android/i.test(ch)) ? 'App' : 'Non-App';
    const key = `${ym}|${grp}|${ch}`;
    if (!perfMonthlyMap[key]) {
      perfMonthlyMap[key] = {
        Year_Month: ym,
        Group: grp,
        Channel: ch,
        UV_Raw: 0,
        UV_Excl_Bot: 0,
        Bot_Excluded: 0,
        Leads_L1: 0
      };
    }
    const raw = toNum_(r.UV_Raw);
    const clean = toNum_(r.UV_Excl_Bot);
    const excl = toNum_(r.Bot_Excluded);
    perfMonthlyMap[key].UV_Raw += raw > 0 ? raw : clean;
    perfMonthlyMap[key].UV_Excl_Bot += clean;
    perfMonthlyMap[key].Bot_Excluded += excl > 0 ? excl : Math.max(0, raw - clean);
    perfMonthlyMap[key].Leads_L1 += toNum_(r.Leads_L1);
  });

  let channelMonthly = readSheet('Summary_Channel_Monthly');
  if (channelMonthly.length === 0 && allPerf.length > 0) {
    channelMonthly = Object.values(perfMonthlyMap);
  } else {
    // เติม UV_Raw และ Bot_Excluded จาก Fact_Performance เข้า Summary_Channel_Monthly
    channelMonthly = channelMonthly.map(r => {
      const ym = String(r.Year_Month || '').slice(0, 7);
      const ch = String(r.Channel || '').trim();
      const rawGrp = String(r.Group || '').trim();
      const grp = rawGrp === 'App' && !/non-app/i.test(ch) ? 'App' : (!/non-app/i.test(ch) && /ios|android/i.test(ch) ? 'App' : 'Non-App');
      const key = `${ym}|${grp}|${ch}`;
      const pf = perfMonthlyMap[key];

      const uvClean = toNum_(r.UV_Excl_Bot);
      const uvRaw = r.UV_Raw !== undefined && r.UV_Raw !== ''
        ? toNum_(r.UV_Raw)
        : (pf ? pf.UV_Raw : uvClean);
      const botExcl = r.Bot_Excluded !== undefined && r.Bot_Excluded !== ''
        ? toNum_(r.Bot_Excluded)
        : (pf ? pf.Bot_Excluded : Math.max(0, uvRaw - uvClean));

      return {
        ...r,
        Year_Month: ym,
        Group: grp,
        UV_Raw: uvRaw,
        UV_Excl_Bot: uvClean,
        Bot_Excluded: botExcl,
        Leads_L1: toNum_(r.Leads_L1)
      };
    });
  }

  return {
    lastUpdated: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss'),
    summary: summary,
    perf: perf,
    partners: partners,
    targets: targets,
    channelMonthly: channelMonthly,
    ioList: ioList,
    acMapping: acMapping,
    acMaster: acMaster,
    budgetAC: budgetAC,
    autospinnPerf: autospinnPerf,
    mediaBoost: mediaBoost
  };
}

/**
 * บันทึก IO / Order ใหม่จากหน้า Dashboard เข้าแท็บ Dim_Agency_IO
 */
function appendNewIO(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Dim_Agency_IO');
    if (!sh) {
      sh = ss.insertSheet('Dim_Agency_IO');
      sh.appendRow([
        'IO_ID', 'Brand', 'Agency_Name', 'IO_Type', 'Campaign_Period',
        'Total_Contract_Value_THB', 'Budget_Cap_75_THB', 'Actual_Spend_THB',
        'Lead_Target', 'Lead_Actual', 'Status'
      ]);
    }

    const rev = Number(String(payload.revenue || 0).replace(/,/g, '')) || 0;
    const cap75 = Math.round(rev * 0.75 * 100) / 100;
    const spend = Number(String(payload.actualSpend || 0).replace(/,/g, '')) || 0;
    const lTgt = Number(String(payload.leadTarget || 0).replace(/,/g, '')) || 0;
    const lAct = Number(String(payload.leadActual || 0).replace(/,/g, '')) || 0;

    sh.appendRow([
      String(payload.ioId || '').trim(),
      String(payload.brand || '').trim(),
      String(payload.agency || '').trim(),
      String(payload.ioType || 'Lead Gen').trim(),
      String(payload.period || '').trim(),
      rev,
      cap75,
      spend,
      lTgt,
      lAct,
      String(payload.status || 'Active').trim()
    ]);

    return { ok: true, message: `บันทึก IO ${payload.ioId} (${payload.brand}) สำเร็จ!` };
  } catch (err) {
    return { ok: false, message: err.message || String(err) };
  }
}
