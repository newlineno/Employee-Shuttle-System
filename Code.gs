
function checkDriverSession(token) {
  if (!token || typeof token !== 'string') {
    return { success: false };
  }

  const cache = CacheService.getScriptCache();
  const key = 'DRIVER_SESSION_' + token;
  const saved = cache.get(key);

  if (!saved) {
    return { success: false };
  }

  try {
    const session = JSON.parse(saved);

    if (
      session.role !== 'DRIVER' ||
      !session.username
    ) {
      cache.remove(key);
      return { success: false };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีคนขับ');

    if (!sheet || sheet.getLastRow() < 2) {
      cache.remove(key);
      return { success: false };
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 8
    ).getValues();

    const account = rows.find(row =>
      String(row[0] || '').trim().toLowerCase() ===
      String(session.username || '').trim().toLowerCase()
    );

    // ตรวจสอบบัญชีและสถานะ
    if (
      !account ||
      String(account[5] || '').trim() !== 'เปิดใช้งาน'
    ) {
      cache.remove(key);
      return { success: false };
    }

    // ตรวจสอบชื่อคนขับและรถกับข้อมูลบัญชีล่าสุด
    const currentDriverName = String(
      account[3] || ''
    ).trim();

    const currentVehicleId = String(
      account[4] || ''
    ).trim();

    const sessionDriverName = String(
      session.driverName || ''
    ).trim();

    const sessionVehicleId = String(
      session.vehicleId || ''
    ).trim();

    if (
      currentDriverName !== sessionDriverName ||
      currentVehicleId !== sessionVehicleId
    ) {
      // ข้อมูลบัญชีเปลี่ยน ให้ยกเลิก Session เดิม
      cache.remove(key);
      return { success: false };
    }

    return {
      success: true,
      username: session.username,
      driverName: currentDriverName,
      vehicleId: currentVehicleId
    };

  } catch (error) {
    cache.remove(key);
    return { success: false };
  }
}
