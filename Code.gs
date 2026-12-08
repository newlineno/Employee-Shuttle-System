function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ss.setSpreadsheetTimeZone('Asia/Vientiane');
  ss.setSpreadsheetLocale('th_TH');

  const tables = {
    'หน้าหลัก': [
      'รายการสรุป', 'จำนวน'
    ],

    'พุธ-พฤหัส': [
      'วันที่เดินทาง', 'รอบรถ', 'เส้นทาง', 'รถ',
      'คนขับ', 'จำนวนผู้จอง', 'รายชื่อผู้โดยสาร', 'สถานะ'
    ],

    'ศุกร์-เสาร์': [
      'วันที่เดินทาง', 'รอบรถ', 'เส้นทาง', 'รถ',
      'คนขับ', 'จำนวนผู้จอง', 'รายชื่อผู้โดยสาร', 'สถานะ'
    ],

    'ข้อมูลการจอง': [
      'เวลาจอง', 'รหัสการจอง', 'ประเภทผู้จอง',
      'ชื่อ-นามสกุล', 'เบอร์โทรศัพท์', 'วันที่เดินทาง',
      'รหัสรอบ', 'ชื่อรอบ', 'จุดขึ้นรถ', 'จุดลงรถ',
      'จำนวนผู้โดยสาร', 'สถานะ', 'หมายเหตุ',
      'รหัสรถที่เลือก'
    ],                
    'จัดการทีม': [
      'รหัสทีม',
      'ชื่อทีม',
      'สถานะ',
      'วันที่สร้าง',
      'แก้ไขล่าสุด'
    ],
    'ประวัติการจอง': [
      'เวลาจอง', 'รหัสการจอง', 'ประเภทผู้จอง',
      'ชื่อ-นามสกุล', 'เบอร์โทรศัพท์', 'วันที่เดินทาง',
      'รหัสรอบ', 'ชื่อรอบ', 'จุดขึ้นรถ', 'จุดลงรถ',
      'จำนวนผู้โดยสาร', 'สถานะ', 'หมายเหตุ',
      'รหัสรถที่เลือก'
    ],  

    'ประวัติการเดินทาง': [
      'รหัสรายการมอบหมาย',
      'วันที่เดินทาง',
      'ประเภทรอบ',
      'รหัสรอบ',
      'ชื่อรอบ',
      'ชื่อคนขับ',
      'ทิศทาง',
      'จำนวนผู้โดยสาร',
      'รายชื่อผู้โดยสาร',
      'เวลาออก',
      'เวลาถึง',
      'วันที่บันทึกประวัติ'
    ],
    'รายชื่อพนักงาน': [
      'รหัสพนักงาน', 'ชื่อ-นามสกุล', 'แผนก',
      'สถานที่ทำงาน', 'สถานะ'
    ],

    'ข้อมูลรถ': [
      'รหัสรถ', 'ทะเบียนรถ', 'ชื่อคนขับ',
      'จำนวนที่นั่งอ้างอิง', 'สถานะรถ'
    ],

    'จุดขึ้น-ลง': [
      'รหัสจุด',
      'ชื่อจุด',
      'จังหวัด/พื้นที่',
      'รายละเอียดเพิ่มเติม',
      'สถานะ',
      'ทิศทาง'
    ],
    'ลำดับเส้นทาง': [
      'ทิศทาง',
      'ลำดับ',
      'จังหวัด/พื้นที่',  
      'สถานะ'
    ],
    'รอบเดินรถ': [
      'รหัสรอบ', 'วันประจำสัปดาห์', 'ชื่อวัน',
      'ชื่อรอบ', 'ทิศทาง', 'จุดเริ่มต้น',
      'จุดหมาย', 'เวลาออก', 'เวลาถึง',
      'รหัสรถ', 'คนขับ', 'สถานะ', 'หมายเหตุ'
    ],

    'บัญชีผู้ดูแล': [
      'ชื่อผู้ใช้', 'ชื่อผู้ดูแล', 'Salt',
      'Password Hash', 'สิทธิ์', 'สถานะ',
      'วันที่สร้าง', 'เข้าสู่ระบบล่าสุด'
    ],

    'บัญชีคนขับ': [
      'ชื่อผู้ใช้', 'รหัสผ่าน Hash', 'Salt',
      'ชื่อคนขับ', 'รหัสรถ', 'สถานะ',
      'วันที่สร้าง', 'เข้าสู่ระบบล่าสุด',
      'เบอร์โทรศัพท์'
    ],

    'ยอดผู้โดยสาร': [
      'รหัสรายการ', 'วันที่เดินทาง', 'รหัสรอบ',
      'ชื่อรอบ', 'จำนวนผู้โดยสารเริ่มต้น',
      'จำนวนผู้โดยสารคงเหลือ', 'สถานะรอบ',
      'อัปเดตล่าสุด', 'ผู้แก้ไขล่าสุด'
    ],

    'ประวัติยอดผู้โดยสาร': [
      'เวลาที่แก้ไข', 'รหัสรายการ', 'วันที่เดินทาง',
      'รหัสรอบ', 'จำนวนก่อนแก้ไข',
      'จำนวนหลังแก้ไข', 'ผู้แก้ไข', 'รายละเอียด'
    ],

    'มอบหมายรถ': [
      'รหัสรายการ', 'วันที่เดินทาง', 'รหัสรอบ',
      'ชื่อรอบ', 'รหัสรถ', 'ชื่อคนขับ',
      'เวลาออก', 'เวลาถึง', 'สถานะ', 'หมายเหตุ'
    ],

    'รอบพิเศษ': [
      'รหัสรอบพิเศษ', 'วันที่เดินทาง', 'ชื่อรอบ',
      'ทิศทาง', 'จุดเริ่มต้น', 'จุดหมาย',
      'เวลาออก', 'เวลาถึง', 'รหัสรถ',
      'คนขับ', 'สถานะ', 'หมายเหตุ'
    ],
    'การแจ้งเตือน': [
      'รหัสแจ้งเตือน', 'วันที่เดินทาง', 'รหัสรอบ',
      'ชื่อรอบ', 'ประเภทการแจ้งเตือน', 'รายละเอียด',
      'จำนวนผู้โดยสาร', 'ความจุรถ', 'สถานะ'
      ],

    'ประกาศข่าวสาร': [
      'รหัสประกาศ',
      'ข้อความประกาศ',
      'ชื่อผู้ประกาศ',
      'ประเภทผู้ประกาศ',
      'วันที่ประกาศ',
      'สถานะ'
      ],
  };

  Object.entries(tables).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);

    if (!sheet) {
      sheet = ss.insertSheet(name);
    }

    // เพิ่มหัวตารางเฉพาะชีตที่ยังว่างเท่านั้น
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length)
        .setValues([headers]);
    }

    sheet.setFrozenRows(1);

    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#D9EAD3')
      .setWrap(true);
  });

  // ==========================================
  // MIGRATE BOOKING TEAM COLUMN
  // เพิ่มคอลัมน์ทีมโดยรักษาข้อมูลเดิม
  // ==========================================

  const bookingTeamSheet = ss.getSheetByName('ข้อมูลการจอง');

  if (bookingTeamSheet) {
    const teamHeaderCell = bookingTeamSheet.getRange(1, 15);

    if (!String(teamHeaderCell.getValue() || '').trim()) {
      teamHeaderCell
        .setValue('ทีม')
        .setFontWeight('bold')
        .setBackground('#D9EAD3')
        .setWrap(true);
    }
  }

  // ==========================================
// MIGRATE BOOKING ARCHIVE TEAM COLUMN
// ==========================================

const bookingArchiveSheet = ss.getSheetByName('ประวัติการจอง');

if (bookingArchiveSheet) {

  const archiveDateHeader = bookingArchiveSheet.getRange(1, 15);
  const archiveTeamHeader = bookingArchiveSheet.getRange(1, 16);

  if (!String(archiveDateHeader.getValue() || '').trim()) {
    archiveDateHeader
      .setValue('วันที่สำรอง')
      .setFontWeight('bold')
      .setBackground('#D9EAD3')
      .setWrap(true);
  }

  if (!String(archiveTeamHeader.getValue() || '').trim()) {
    archiveTeamHeader
      .setValue('ทีม')
      .setFontWeight('bold')
      .setBackground('#D9EAD3')
      .setWrap(true);
  }
}

  // ==========================================
  // เตรียมทีมเริ่มต้น เฉพาะเมื่อยังไม่มีข้อมูล
  // ==========================================

  const teamSheet = ss.getSheetByName('จัดการทีม');

  if (teamSheet && teamSheet.getLastRow() === 1) {
    const now = new Date();

    const defaultTeams = [
      [
        'TEAM-CMA',
        'ทีม CMA',
        'เปิดใช้งาน',
        now,
        now
      ],
      [
        'TEAM-BELT',
        'ทีม สายพาน',
        'เปิดใช้งาน',
        now,
        now
      ],
      [
        'TEAM-CMS-FGD',
        'ทีม CMS FGD',
        'เปิดใช้งาน',
        now,
        now
      ]
    ];

    teamSheet.getRange(
      2, 1, defaultTeams.length, 5
    ).setValues(defaultTeams);
  }

  // ==========================================
  // เพิ่มหัวคอลัมน์ผู้สร้างรอบ โดยรักษาข้อมูลเดิม
  // ==========================================

  const tripOwnerHeaders = [
    {
      sheetName: 'รอบเดินรถ',
      column: 14,
      header: 'ชื่อผู้ใช้ผู้สร้างรอบ'
    },
    {
      sheetName: 'รอบพิเศษ',
      column: 13,
      header: 'ชื่อผู้ใช้ผู้สร้างรอบ'
    }
  ];

  tripOwnerHeaders.forEach(function(item) {
    const sheet = ss.getSheetByName(item.sheetName);

    if (!sheet) return;

    const headerCell = sheet.getRange(1, item.column);

    if (!String(headerCell.getValue() || '').trim()) {
      headerCell
        .setValue(item.header)
        .setFontWeight('bold')
        .setBackground('#D9EAD3')
        .setWrap(true);
    }
  });


      // =====================================
  // MIGRATE PICKUP / DROPOFF DIRECTIONS
  // =====================================

  const pickupSheet = ss.getSheetByName('จุดขึ้น-ลง');

  if (pickupSheet) {
    const lastColumn = pickupSheet.getLastColumn();

    const headers = lastColumn > 0
      ? pickupSheet.getRange(1, 1, 1, lastColumn)
          .getValues()[0]
          .map(value => String(value).trim())
      : [];

    if (!headers.includes('ทิศทาง')) {
      const directionColumn = lastColumn + 1;

      pickupSheet.getRange(1, directionColumn)
        .setValue('ทิศทาง')
        .setFontWeight('bold')
        .setBackground('#D9EAD3')
        .setWrap(true);

      const lastRow = pickupSheet.getLastRow();

      // รักษาจุดเดิมให้ยังใช้งานได้ทั้งสองทิศทาง
      if (lastRow >= 2) {
        pickupSheet.getRange(
          2,
          directionColumn,
          lastRow - 1,
          1
        ).setValue('ทั้งสองทิศทาง');
      }
    }

    pickupSheet.setFrozenRows(1);
  }

// =====================================
// เตรียมเส้นทางมาตรฐานเริ่มต้น
// =====================================

const routeSheet = ss.getSheetByName('ลำดับเส้นทาง');

if (routeSheet && routeSheet.getLastRow() === 1) {

  const defaultRoutes = [
    ['ขาไป', 1, 'ลำปาง', 'เปิดใช้งาน'],
    ['ขาไป', 2, 'แพร่', 'เปิดใช้งาน'],
    ['ขาไป', 3, 'น่าน', 'เปิดใช้งาน'],
    ['ขาไป', 4, 'ลาว', 'เปิดใช้งาน'],

    ['ขากลับ', 1, 'ลาว', 'เปิดใช้งาน'],
    ['ขากลับ', 2, 'น่าน', 'เปิดใช้งาน'],
    ['ขากลับ', 3, 'แพร่', 'เปิดใช้งาน'],
    ['ขากลับ', 4, 'ลำปาง', 'เปิดใช้งาน']
  ];

  routeSheet.getRange(
    2, 1, defaultRoutes.length, 4
  ).setValues(defaultRoutes);

}

  // เพิ่มรอบประจำเริ่มต้นเฉพาะกรณีที่ยังไม่มีข้อมูลรอบ
  const tripSheet = ss.getSheetByName('รอบเดินรถ');

  // หากชีตยังไม่มีข้อมูล ให้เพิ่มรอบเดิม R001-R004 ก่อน
  if (tripSheet.getLastRow() === 1) {
    const trips = [
      ['R001', 3, 'วันพุธ', 'พุธขาไป', 'ขาไป',
        'ลำปาง', 'ลาว', '', '', '', '', 'เปิดใช้งาน', ''],

      ['R002', 4, 'วันพฤหัสบดี', 'พฤหัสขากลับ', 'ขากลับ',
        'ลาว', 'ลำปาง', '', '', '', '', 'เปิดใช้งาน', ''],

      ['R003', 5, 'วันศุกร์', 'ศุกร์ขาไป', 'ขาไป',
        'ลำปาง', 'ลาว', '', '', '', '', 'เปิดใช้งาน', ''],

      ['R004', 6, 'วันเสาร์', 'เสาร์ขากลับ', 'ขากลับ',
        'ลาว', 'ลำปาง', '', '', '', '', 'เปิดใช้งาน', '']
    ];

    tripSheet.getRange(2, 1, trips.length, 13)
      .setValues(trips);
  }

  // เพิ่ม R005 และ R006 เฉพาะรหัสที่ยังไม่มีในชีต
  const existingTripIds = tripSheet.getLastRow() >= 2
    ? tripSheet.getRange(
        2, 1, tripSheet.getLastRow() - 1, 1
      ).getValues().flat().map(id => String(id).trim())
    : [];

  const newTrips = [
    ['R005', 1, 'วันจันทร์', 'จันทร์ขากลับ', 'ขากลับ',
      'ลาว', 'ลำปาง', '', '', '', '', 'เปิดใช้งาน', ''],

    ['R006', 0, 'วันอาทิตย์', 'อาทิตย์ขาไป', 'ขาไป',
      'ลำปาง', 'ลาว', '', '', '', '', 'เปิดใช้งาน', '']
  ];

  const tripsToAdd = newTrips.filter(
    trip => !existingTripIds.includes(trip[0])
  );

  if (tripsToAdd.length > 0) {
    const startRow = tripSheet.getLastRow() + 1;

    tripSheet.getRange(
      startRow, 1, tripsToAdd.length, 13
    ).setValues(tripsToAdd);
  }


  SpreadsheetApp.getUi().alert(
    'ตรวจสอบและเตรียมฐานข้อมูล Employee Shuttle เรียบร้อยแล้ว'
  );
}
// เปิดหน้าเว็บไซต์จองรถ
function doGet(e) {
  const page = e && e.parameter ? e.parameter.page : '';

  if (page === 'adminSetup') {
    return HtmlService.createHtmlOutputFromFile('AdminSetup')
      .setTitle('ตั้งค่าผู้ดูแลระบบ');
  }

  if (page === 'adminLogin') {
    return HtmlService.createHtmlOutputFromFile('AdminLogin')
      .setTitle('เข้าสู่ระบบผู้ดูแล');
  }

  if (page === 'adminDashboard') {
    return HtmlService.createHtmlOutputFromFile('AdminDashboard')
      .setTitle('ระบบจัดการรถตู้บริษัท');
  }

    if (page === 'superAdmin') {
    return HtmlService.createHtmlOutputFromFile('SuperAdmin')
      .setTitle('ผู้ดูแลระบบหลัก');
  }

  if (page === 'driver') {
  return HtmlService.createHtmlOutputFromFile('Driver')
    .setTitle('ระบบสำหรับคนขับรถ');
}

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Employee Shuttle');
}

// บันทึกข้อมูลการจอง

function saveBooking(data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const tripSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');
    const alertSheet = ss.getSheetByName('การแจ้งเตือน');

    if (!bookingSheet || !tripSheet || !specialSheet ||
    !assignmentSheet || !vehicleSheet || !alertSheet) {
  throw new Error('ไม่พบชีตฐานข้อมูลที่จำเป็น');
}
    // 1. รับข้อมูลจากหน้าจอง
    const bookingType = String(data.bookingType || '').trim();
    const fullName = String(data.fullName || '').trim();
    const phone = String(data.phone || '').trim();
    const normalizedPhone = phone.replace(/\D/g, '');

if (normalizedPhone.length < 7 || normalizedPhone.length > 15) {
  throw new Error('กรุณาตรวจสอบเบอร์โทรศัพท์ให้ถูกต้อง');
}
    const passengerCount = Number(data.passengerCount);
    const travelDate = String(data.travelDate || '').trim();
    const tripId = String(data.trip || data.tripId || '').trim();
    const selectedVehicleId = String(data.vehicleId || '').trim();

// ชื่อจุดขึ้นและจุดลงรถ
const pickup = String(data.pickup || '').trim();
const dropoff = String(data.dropoff || '').trim();

// พื้นที่ของจุดขึ้นและจุดลงรถ
const pickupArea = String(data.pickupArea || '').trim();
const dropoffArea = String(data.dropoffArea || '').trim();

const note = String(data.note || '').trim();

// ข้อมูลทีมสำหรับผู้จองประเภทพนักงาน
let teamName = '';

if (bookingType === 'พนักงาน') {
  teamName = String(data.team || '').trim();

  if (teamName) {
    const teamSheet = ss.getSheetByName('จัดการทีม');

    if (!teamSheet || teamSheet.getLastRow() < 2) {
      throw new Error('ไม่พบรายการทีม กรุณาติดต่อผู้ดูแลระบบ');
    }

    const teamRows = teamSheet.getRange(
      2, 1, teamSheet.getLastRow() - 1, 5
    ).getValues();

    const activeTeam = teamRows.some(row =>
      String(row[1] || '').trim() === teamName &&
      String(row[2] || '').trim() === 'เปิดใช้งาน'
    );

    if (!activeTeam) {
      throw new Error('ทีมที่เลือกไม่มีอยู่หรือถูกปิดใช้งานแล้ว กรุณาเลือกทีมใหม่');
    }
  }
}


    if (
      !bookingType ||
      !fullName ||
      !phone ||
      !travelDate ||
      !tripId ||
      !selectedVehicleId ||
      !pickup ||
      !dropoff ||
      !pickupArea ||
      !dropoffArea
    ) {
      throw new Error('กรุณากรอกข้อมูลการจองและพื้นที่ขึ้น-ลงรถให้ครบ');
    }

    if (!['พนักงาน', 'บุคคลภายนอก'].includes(bookingType)) {
      throw new Error('ประเภทผู้จองไม่ถูกต้อง');
    }

    if (fullName.length > 150 || phone.length > 30) {
      throw new Error('ชื่อหรือเบอร์โทรศัพท์ยาวเกินกำหนด');
    }

    if (!Number.isInteger(passengerCount) ||
        passengerCount < 1 || passengerCount > 100) {
      throw new Error('จำนวนผู้โดยสารต้องเป็นจำนวนเต็มตั้งแต่ 1-100 คน');
    }

    if (pickup.toLowerCase() === dropoff.toLowerCase()) {
      throw new Error('จุดขึ้นรถและจุดลงรถต้องไม่เหมือนกัน');
    }

    // 2. ตรวจสอบวันที่
    const match = travelDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);

    if (!match) {
      throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    }

    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);

    const date = new Date(year, month - 1, day);

    if (
      date.getFullYear() !== year ||
      date.getMonth() !== month - 1 ||
      date.getDate() !== day
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }
    const todayString = Utilities.formatDate(
  new Date(),
  'Asia/Vientiane',
  'yyyy-MM-dd'
);

if (travelDate < todayString) {
  throw new Error('ไม่สามารถจองวันที่ผ่านมาแล้วได้');
}

    // 3. ค้นหารอบประจำก่อน
    const regularRows = tripSheet.getDataRange().getValues();

    let trip = regularRows.find((row, index) =>
      index > 0 && String(row[0]).trim() === tripId
    );

    let tripName = '';
    let isSpecial = false;
    let specialTrip = null;

    if (trip) {
      if (String(trip[11]).trim() !== 'เปิดใช้งาน') {
        throw new Error('รอบรถนี้ยังไม่เปิดให้จอง');
      }

      if (date.getDay() !== Number(trip[1])) {
        throw new Error('วันที่เลือกไม่ตรงกับวันเดินรถของรอบนี้');
      }

      tripName = String(trip[3]).trim();

    } else {
      // 4. ถ้าไม่พบรอบประจำ ให้ค้นหารอบพิเศษ
      const specialRows = specialSheet.getDataRange().getValues();

      specialTrip = specialRows.find((row, index) => {
        if (index === 0) return false;

        const savedDate = row[1] instanceof Date
          ? Utilities.formatDate(
              row[1], 'Asia/Vientiane', 'yyyy-MM-dd'
            )
          : String(row[1]).trim();

        return (
          String(row[0]).trim() === tripId &&
          savedDate === travelDate
        );
      });

      if (!specialTrip) {
        throw new Error('ไม่พบรอบรถในวันที่เลือก');
      }

      if (String(specialTrip[10]).trim() !== 'เปิดใช้งาน') {
        throw new Error('รอบพิเศษนี้ยังไม่เปิดให้จอง');
      }

      isSpecial = true;
      tripName = String(specialTrip[2]).trim();
    }

        // ป้องกันการจองรอบที่ถูกยกเลิกฉุกเฉินในวันที่เลือก
    const emergencyType = isSpecial ? 'special' : 'regular';

    if (
      isEmergencyTripCancelled_(
        emergencyType,
        tripId,
        travelDate
      )
    ) {
      throw new Error(
        'รอบรถนี้ถูกยกเลิกฉุกเฉินในวันที่เลือกแล้ว กรุณาเลือกรอบอื่น'
      );
    }

    // =========================================
    // 5. ตรวจสอบลำดับพื้นที่ขึ้น-ลงตามเส้นทางรถ
    // =========================================

    // อ่านทิศทางและพื้นที่ต้นทาง-ปลายทางของรอบรถ
    const tripDirection = isSpecial
      ? String(specialTrip[3]).trim()
      : String(trip[4]).trim();

    const tripStart = isSpecial
      ? String(specialTrip[4]).trim()
      : String(trip[5]).trim();

    const tripDestination = isSpecial
      ? String(specialTrip[5]).trim()
      : String(trip[6]).trim();

    // โหลดข้อมูลลำดับเส้นทาง
    const routeSheet = ss.getSheetByName('ลำดับเส้นทาง');

    if (!routeSheet) {
      throw new Error('ไม่พบชีตลำดับเส้นทาง');
    }

    if (routeSheet.getLastRow() < 2) {
      throw new Error('ยังไม่มีข้อมูลลำดับเส้นทาง');
    }

    const routeRows = routeSheet.getRange(
      2, 1, routeSheet.getLastRow() - 1, 4
    ).getDisplayValues();

    // เรียงพื้นที่ตามลำดับที่ผู้ดูแลกำหนด
    const routeAreas = routeRows
      .filter(function(row) {
        return (
          String(row[0]).trim() === tripDirection &&
          String(row[3]).trim() === 'เปิดใช้งาน' &&
          String(row[2]).trim() !== ''
        );
      })
      .sort(function(a, b) {
        return Number(a[1]) - Number(b[1]);
      })
      .map(function(row) {
        return String(row[2]).trim();
      });

    // ตรวจสอบว่าต้นทางและปลายทางของรอบรถอยู่ในเส้นทาง
    const startIndex = routeAreas.indexOf(tripStart);
    const destinationIndex = routeAreas.indexOf(tripDestination);

    if (
      startIndex === -1 ||
      destinationIndex === -1
    ) {
      throw new Error(
        'ไม่พบเส้นทางของรอบรถ กรุณาตรวจสอบการตั้งค่าลำดับเส้นทาง'
      );
    }

    // ตรวจสอบพื้นที่ขึ้นรถและลงรถ
    const pickupIndex = routeAreas.indexOf(pickupArea);
    const dropoffIndex = routeAreas.indexOf(dropoffArea);

    if (
      pickupIndex === -1 ||
      dropoffIndex === -1
    ) {
      throw new Error(
        'ไม่พบพื้นที่จุดขึ้นรถหรือจุดลงรถในเส้นทางนี้'
      );
    }

    // พื้นที่ขึ้นและลงต้องอยู่ภายในช่วงต้นทาง-ปลายทางของรอบ
    if (
      pickupIndex < startIndex ||
      pickupIndex > destinationIndex ||
      dropoffIndex < startIndex ||
      dropoffIndex > destinationIndex
    ) {
      throw new Error(
        'พื้นที่ขึ้นรถหรือจุดลงรถอยู่นอกเส้นทางของรอบนี้'
      );
    }

    // จุดลงรถต้องอยู่หลังจุดขึ้นรถเท่านั้น
    if (dropoffIndex <= pickupIndex) {
      throw new Error(
        'จุดลงรถต้องอยู่ถัดจากจุดขึ้นรถตามลำดับเส้นทาง'
      );
    }

    // 5. ตรวจสอบการจองซ้ำด้วยเบอร์โทรศัพท์
    const lastRow = bookingSheet.getLastRow();

    if (lastRow >= 2) {
      const bookings = bookingSheet
        .getRange(2, 1, lastRow - 1, 13)
        .getValues();

      const duplicate = bookings.some(row => {
        const savedDate = row[5] instanceof Date
          ? Utilities.formatDate(
              row[5], 'Asia/Vientiane', 'yyyy-MM-dd'
            )
          : String(row[5]).trim();

        return (
          String(row[4] || '').replace(/\D/g, '') === normalizedPhone &&
          savedDate === travelDate &&
          String(row[6]).trim() === tripId &&
          String(row[11]).trim() !== 'ยกเลิก'
        );
      });

      if (duplicate) {
        throw new Error('เบอร์โทรศัพท์นี้มีรายการจองรอบนี้แล้ว');
      }
    }

        // 6. ตรวจสอบรถที่ผู้จองเลือก
    const assignmentRows = assignmentSheet.getDataRange().getValues();

    // ค้นหารถทั้งหมดที่ได้รับมอบหมายในวันและรอบนี้
    const activeAssignments = assignmentRows.filter((row, index) => {
      if (index === 0) return false;

      const savedDate = row[1] instanceof Date
        ? Utilities.formatDate(
            row[1],
            'Asia/Vientiane',
            'yyyy-MM-dd'
          )
        : String(row[1]).trim();

      return (
        savedDate === travelDate &&
        String(row[2]).trim() === tripId &&
        String(row[8]).trim() === 'เปิดใช้งาน'
      );
    });

    let vehicleId = '';
    let driverName = '';

    if (activeAssignments.length > 0) {

      // กรณีมีรถที่ได้รับมอบหมาย ต้องเลือกรถจากรายการนี้เท่านั้น
      const selectedAssignment = activeAssignments.find(row =>
        String(row[4]).trim() === selectedVehicleId
      );

      if (!selectedAssignment) {
        throw new Error(
          'รถที่เลือกไม่ได้รับมอบหมายให้วิ่งในรอบและวันที่นี้'
        );
      }

      vehicleId = String(selectedAssignment[4]).trim();
      driverName = String(selectedAssignment[5]).trim();

    } else {

      // กรณีไม่มีการมอบหมายรถ ให้ใช้รถประจำรอบ
      let defaultVehicleId = '';
      let defaultDriverName = '';

      if (isSpecial) {
        defaultVehicleId = String(specialTrip[8]).trim();
        defaultDriverName = String(specialTrip[9]).trim();
      } else {
        defaultVehicleId = String(trip[9]).trim();
        defaultDriverName = String(trip[10]).trim();
      }

      if (!defaultVehicleId ||
          selectedVehicleId !== defaultVehicleId) {
        throw new Error(
          'รถที่เลือกไม่ตรงกับรถประจำรอบนี้ กรุณาโหลดรายการรถใหม่'
        );
      }

      vehicleId = defaultVehicleId;
      driverName = defaultDriverName;
    }

    // ตรวจสอบว่ารถที่เลือกมีอยู่จริงและเปิดใช้งาน
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const selectedVehicle = vehicleRows.find((row, index) =>
      index > 0 &&
      String(row[0]).trim() === vehicleId &&
      String(row[4]).trim() === 'เปิดใช้งาน'
    );

    if (!selectedVehicle) {
      throw new Error(
        'รถที่เลือกไม่มีอยู่ในระบบหรือไม่ได้เปิดใช้งาน'
      );
    }
    // ค้นหาเบอร์โทรศัพท์ของคนขับที่ได้รับมอบหมาย
const driverAccountSheet = ss.getSheetByName('บัญชีคนขับ');

let driverPhone = '';

if (driverAccountSheet && driverAccountSheet.getLastRow() >= 2) {
  const driverAccounts = driverAccountSheet
    .getRange(2, 1, driverAccountSheet.getLastRow() - 1, 9)
    .getValues();

  const matchedDrivers = driverAccounts.filter(row =>
    String(row[3] || '').trim() === driverName &&
    String(row[4] || '').trim() === vehicleId &&
    String(row[5] || '').trim() === 'เปิดใช้งาน'
  );

  if (matchedDrivers.length === 1) {
    driverPhone = String(matchedDrivers[0][8] || '').trim();
  }
}

        // 7. ตรวจสอบความจุรถที่เลือก
    const capacity = Number(selectedVehicle[3]) || 0;

    // รวมยอดผู้โดยสารเฉพาะรถคันที่เลือก
    let alreadyBooked = 0;

    if (lastRow >= 2) {
      const bookings = bookingSheet
        .getRange(2, 1, lastRow - 1, 14)
        .getValues();

      bookings.forEach(row => {
        const savedDate = row[5] instanceof Date
          ? Utilities.formatDate(
              row[5],
              'Asia/Vientiane',
              'yyyy-MM-dd'
            )
          : String(row[5]).trim();

        const savedVehicleId = String(row[13] || '').trim();

        if (
          savedDate === travelDate &&
          String(row[6]).trim() === tripId &&
          String(row[11]).trim() !== 'ยกเลิก' &&
          savedVehicleId === vehicleId
        ) {
          alreadyBooked += Number(row[10]) || 0;
        }
      });
    }

    const totalPassengers = alreadyBooked + passengerCount;

    const overCapacity =
      capacity > 0 && totalPassengers > capacity;

    
    // 8. สร้างรหัสการจองแบบไม่ซ้ำ
    const bookingId = 'BK-' +
      Utilities.formatDate(
        new Date(),
        'Asia/Vientiane',
        'yyyyMMdd'
      ) + '-' +
      Utilities.getUuid().replace(/-/g, '').substring(0, 8).toUpperCase();

    const nextRow = bookingSheet.getLastRow() + 1;


        
        // 9. บันทึกข้อมูล 15 คอลัมน์
        bookingSheet.getRange(nextRow, 1, 1, 15).setValues([[
          new Date(),
          bookingId,
          bookingType,
          fullName,
          phone,
          date,
          tripId,
          tripName,
          pickup,
          dropoff,
          passengerCount,
          'จองสำเร็จ',
          note,
          vehicleId,
          teamName
        ]]);

    // บันทึกคำเตือนเมื่อผู้โดยสารเกินความจุรถ
let alertError = '';

if (overCapacity) {
  try {
    upsertOverCapacityAlert_(
      alertSheet,
      travelDate,
      tripId,
      tripName,
      totalPassengers,
      capacity
    );
  } catch (error) {
    alertError = error.message;
  }
}

    // 10. ส่งผลกลับไปยังหน้าจอง
    return {
      success: true,
      bookingId: bookingId,
      fullName: fullName,
      travelDate: travelDate,
      tripName: tripName,
      pickup: pickup,
      dropoff: dropoff,
      passengerCount: passengerCount,
      totalPassengers: totalPassengers,
      capacity: capacity,
      vehicleId: vehicleId,
      plate: String(selectedVehicle[1]).trim(),
      driverName: driverName,
      driverPhone: driverPhone,
      team: teamName,
      overCapacity: overCapacity,
      warning: overCapacity
        ? 'คำเตือน: จำนวนผู้โดยสาร ' + totalPassengers +
          ' คน เกินความจุรถ ' + capacity + ' ที่นั่ง'
        : '',
      alertError: alertError
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ดึงรายชื่อผู้จองในวันและรอบรถเดียวกัน

// ดึงรายชื่อผู้จองในวันและรอบรถเดียวกัน

function getTripPassengers(travelDate, tripId, vehicleId) {
  try {
    if (!travelDate || !tripId || !vehicleId) {
      throw new Error('กรุณาเลือกวันที่ รอบรถ และรถที่ต้องการ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ข้อมูลการจอง');

    if (!sheet) {
      throw new Error('ไม่พบชีตข้อมูลการจอง');
    }

    const values = sheet.getDataRange().getValues();
    const timezone = 'Asia/Vientiane';
    const passengers = [];
    let totalPassengers = 0;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];

      let savedDate = '';

      if (row[5] instanceof Date) {
        savedDate = Utilities.formatDate(
          row[5],
          timezone,
          'yyyy-MM-dd'
        );
      } else if (row[5]) {
        savedDate = String(row[5]).trim();
      }

      const savedTripId = String(row[6] || '').trim();
      const status = String(row[11] || '').trim();
      const savedVehicleId = String(row[13] || '').trim();

      // กรองเฉพาะวัน รอบรถ และรถคันเดียวกัน
      // ไม่แสดงรายการที่ยกเลิก
      if (
        savedDate !== String(travelDate).trim() ||
        savedTripId !== String(tripId).trim() ||
        savedVehicleId !== String(vehicleId).trim() ||
        status !== 'จองสำเร็จ'
      ) {
        continue;
      }

      const count = Number(row[10]) || 0;

      passengers.push({
        bookingType: String(row[2] || ''),
        fullName: String(row[3] || ''),
        team: String(row[14] || ''),
        pickup: String(row[8] || ''),
        dropoff: String(row[9] || ''),
        passengerCount: count
      });

      totalPassengers += count;
    }

    return {
      success: true,
      passengers: passengers,
      totalPassengers: totalPassengers,
      bookingCount: passengers.length
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}




function generateAdminSetupKey() {
  const props = PropertiesService.getScriptProperties();

  if (props.getProperty('ADMIN_SETUP_KEY')) {
    throw new Error('มีรหัสสมัครผู้ดูแลอยู่แล้ว');
  }

  const key =
    Utilities.getUuid().replace(/-/g, '') +
    Utilities.getUuid().replace(/-/g, '');

  props.setProperty('ADMIN_SETUP_KEY', key);

  return {
    success: true,
    setupKey: key,
    message: 'สร้างรหัสสมัครผู้ดูแลแล้ว กรุณาเก็บรักษาไว้เป็นความลับ'
  };
}

function createFirstAdmin(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const props = PropertiesService.getScriptProperties();
    const setupKey = props.getProperty('ADMIN_SETUP_KEY');

    if (!setupKey || data.setupKey !== setupKey) {
      throw new Error('รหัสอนุญาตไม่ถูกต้องหรือหมดอายุ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
    }

    if (sheet.getLastRow() > 1) {
      throw new Error('มีบัญชีผู้ดูแลอยู่แล้ว');
    }

    const username = String(data.username || '').trim();
    const adminName = String(data.adminName || '').trim();
    const password = String(data.password || '');

    if (!/^[a-zA-Z0-9_]{4,30}$/.test(username)) {
      throw new Error('ชื่อผู้ใช้ต้องมี 4-30 ตัว ใช้ภาษาอังกฤษ ตัวเลข หรือ _');
    }

    if (!adminName || adminName.length > 100) {
      throw new Error('กรุณากรอกชื่อผู้ดูแลให้ถูกต้อง');
    }

    if (password.length < 12 || password.length > 128) {
      throw new Error('รหัสผ่านต้องมีความยาว 12-128 ตัวอักษร');
    }

    const salt = Utilities.getUuid() + Utilities.getUuid();
    const pepper = Utilities.getUuid() + Utilities.getUuid();

    const hash = hashAdminPassword_(password, salt, pepper);

    props.setProperty('ADMIN_PASSWORD_PEPPER', pepper);

    sheet.appendRow([
      username,
      adminName,
      salt,
      hash,
      'SUPER_ADMIN',
      'เปิดใช้งาน',
      new Date(),
      ''
    ]);

    props.deleteProperty('ADMIN_SETUP_KEY');

    return {
      success: true,
      message: 'สร้างบัญชีผู้ดูแลหลักสำเร็จ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    lock.releaseLock();
  }
}
function hashAdminPassword_(password, salt, pepper) {
  let hash = salt + password;

  for (let i = 0; i < 10000; i++) {
    hash = Utilities.base64Encode(
      Utilities.computeHmacSha256Signature(
        hash,
        pepper,
        Utilities.Charset.UTF_8
      )
    );
  }

  return hash;
}

function loginAdmin(data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const username = String(data.username || '').trim().toLowerCase();
    const password = String(data.password || '');

    if (!username || !password) {
      throw new Error('กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ระบบตรวจสอบรหัสผ่านยังไม่พร้อม');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 8
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[0]).trim().toLowerCase() === username
    );

    if (index === -1) {
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }

    const row = rows[index];

    if (
      String(row[5]).trim() !== 'เปิดใช้งาน' ||
      !['SUPER_ADMIN', 'SUB_ADMIN'].includes(
        String(row[4]).trim()
      )
    ) {
      throw new Error('บัญชีนี้ไม่มีสิทธิ์เข้าสู่ระบบ');
    }

    const salt = String(row[2]);
    const savedHash = String(row[3]);
    const enteredHash = hashAdminPassword_(
      password, salt, pepper
    );

    if (savedHash !== enteredHash) {
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }

    const token =
      Utilities.getUuid().replace(/-/g, '') +
      Utilities.getUuid().replace(/-/g, '');

    const session = {
      username: String(row[0]),
      adminName: String(row[1]),
      role: String(row[4])
    };

    CacheService.getScriptCache().put(
      'ADMIN_SESSION_' + token,
      JSON.stringify(session),
      21600
    );

    sheet.getRange(index + 2, 8).setValue(new Date());

    return {
      success: true,
      token: token,
      adminName: session.adminName,
      message: 'เข้าสู่ระบบสำเร็จ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function checkAdminSession(token) {
  if (!token || typeof token !== 'string') {
    return { success: false };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'ADMIN_SESSION_' + token;
  const session = cache.get(cacheKey);

  if (!session) {
    return { success: false };
  }

  try {
    const data = JSON.parse(session);

    const allowedRoles = ['SUPER_ADMIN', 'SUB_ADMIN'];

    if (
      !data.username ||
      !allowedRoles.includes(data.role)
    ) {
      cache.remove(cacheKey);
      return { success: false };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      cache.remove(cacheKey);
      return { success: false };
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 8
    ).getValues();

    const account = rows.find(row =>
      String(row[0]).trim().toLowerCase() ===
      String(data.username).trim().toLowerCase()
    );

    if (
      !account ||
      String(account[5]).trim() !== 'เปิดใช้งาน' ||
      String(account[4]).trim() !== data.role
    ) {
      cache.remove(cacheKey);
      return { success: false };
    }

    return {
      success: true,
      adminName: String(account[1]),
      username: String(account[0]),
      role: String(account[4])
    };

  } catch (error) {
    cache.remove(cacheKey);
    return { success: false };
  }
}


/**
 * ==========================================
 * ADMIN IDENTITY & PERMISSION CORE
 * ระบบตรวจสอบตัวตนและสิทธิ์ผู้ดูแล
 * ==========================================
 */

// ค้นหาบัญชีผู้ดูแลจากชื่อผู้ใช้
function getAdminAccountRecord_(username) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('บัญชีผู้ดูแล');

  if (!sheet || sheet.getLastRow() < 2) {
    return null;
  }

  const rows = sheet.getRange(
    2, 1, sheet.getLastRow() - 1, 10
  ).getValues();

  const index = rows.findIndex(row =>
    String(row[0]).trim().toLowerCase() ===
    String(username || '').trim().toLowerCase()
  );

  if (index === -1) {
    return null;
  }

  const row = rows[index];

  return {
    rowNumber: index + 2,
    username: String(row[0] || ''),
    adminName: String(row[1] || ''),
    role: String(row[4] || ''),
    status: String(row[5] || ''),
    accountId: String(row[8] || ''),
    profileImageId: String(row[9] || '')
  };
}


// ตรวจสอบตัวตนของผู้ดูแลทุกระดับ
// ใช้สำหรับระบบใหม่เท่านั้นในขั้นนี้
function checkAdminIdentity_(token) {
  if (!token || typeof token !== 'string') {
    return { success: false };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'ADMIN_SESSION_' + token;
  const sessionText = cache.get(cacheKey);

  if (!sessionText) {
    return { success: false };
  }

  try {
    const session = JSON.parse(sessionText);

    if (!session.username) {
      cache.remove(cacheKey);
      return { success: false };
    }

    const account = getAdminAccountRecord_(session.username);

    if (
      !account ||
      account.status !== 'เปิดใช้งาน' ||
      !['SUPER_ADMIN', 'SUB_ADMIN'].includes(account.role) ||
      account.role !== session.role
    ) {
      cache.remove(cacheKey);
      return { success: false };
    }

    return {
      success: true,
      username: account.username,
      adminName: account.adminName,
      role: account.role,
      accountId: account.accountId,
      profileImageId: account.profileImageId
    };

  } catch (error) {
    cache.remove(cacheKey);
    return { success: false };
  }
}


// ตรวจสอบสิทธิ์รายเมนู / รายคำสั่ง
// Super Admin ผ่านทุกสิทธิ์
// Sub Admin ที่ไม่มีข้อมูลสิทธิ์จะถูกปฏิเสธ


// โหลดข้อมูลโปรไฟล์ของบัญชี Sub Admin ที่เข้าสู่ระบบ
function getMySubAdminProfile(token) {
  try {
    const admin = checkAdminIdentity_(token);

    if (!admin.success) {
      throw new Error('กรุณาเข้าสู่ระบบใหม่');
    }

    if (admin.role !== 'SUB_ADMIN') {
      throw new Error('ฟังก์ชันนี้สำหรับบัญชี Sub Admin เท่านั้น');
    }

    return {
      success: true,
      profile: {
        accountId: admin.accountId,
        username: admin.username,
        adminName: admin.adminName,
        role: admin.role,
        profileImageId: admin.profileImageId || ''
      }
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// Sub Admin แก้ไขชื่อผู้ใช้และชื่อโปรไฟล์ของตัวเอง
function updateMySubAdminProfile(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = checkAdminIdentity_(token);

    if (!actor.success || actor.role !== 'SUB_ADMIN') {
      throw new Error('เฉพาะ Sub Admin ที่เข้าสู่ระบบเท่านั้น');
    }

    data = data || {};

    const username = String(data.username || '')
      .trim()
      .toLowerCase();

    const adminName = String(data.adminName || '').trim();

    if (!/^[a-zA-Z0-9_]{4,30}$/.test(username)) {
      throw new Error('ชื่อผู้ใช้ต้องมี 4-30 ตัว ใช้ภาษาอังกฤษ ตัวเลข หรือ _');
    }

    if (!adminName || adminName.length > 100) {
      throw new Error('กรุณากรอกชื่อโปรไฟล์ให้ถูกต้อง');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === actor.accountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชีของคุณในระบบ');
    }

    const duplicate = rows.some(row =>
      String(row[8] || '').trim() !== actor.accountId &&
      String(row[0] || '').trim().toLowerCase() === username
    );

    if (duplicate) {
      throw new Error('ชื่อผู้ใช้นี้ถูกใช้แล้ว กรุณาเลือกชื่ออื่น');
    }

    const rowNumber = index + 2;
    const oldUsername = actor.username;
    const oldAdminName = actor.adminName;

    sheet.getRange(rowNumber, 1).setValue(username);
    sheet.getRange(rowNumber, 2).setValue(adminName);

    // อัปเดต Session เพื่อให้ใช้ชื่อผู้ใช้ใหม่ต่อได้
    const cache = CacheService.getScriptCache();
    const cacheKey = 'ADMIN_SESSION_' + token;
    const sessionText = cache.get(cacheKey);

    if (!sessionText) {
      throw new Error('Session หมดอายุ กรุณาเข้าสู่ระบบใหม่');
    }

    const session = JSON.parse(sessionText);
    session.username = username;
    session.adminName = adminName;

    cache.put(
      cacheKey,
      JSON.stringify(session),
      21600
    );

    logAdminSecurityEvent_(
      actor,
      'UPDATE_MY_SUB_ADMIN_PROFILE',
      {
        accountId: actor.accountId,
        username: username
      },
      'แก้ไขโปรไฟล์จาก ' + oldUsername +
      ' เป็น ' + username +
      ' และชื่อจาก ' + oldAdminName +
      ' เป็น ' + adminName
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'บันทึกโปรไฟล์เรียบร้อยแล้ว',
      profile: {
        accountId: actor.accountId,
        username: username,
        adminName: adminName
      }
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// Sub Admin เปลี่ยนรหัสผ่านของตัวเอง
function changeMySubAdminPassword(token, currentPassword, newPassword) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = checkAdminIdentity_(token);

    if (!actor.success || actor.role !== 'SUB_ADMIN') {
      throw new Error('เฉพาะ Sub Admin ที่เข้าสู่ระบบเท่านั้น');
    }

    currentPassword = String(currentPassword || '');
    newPassword = String(newPassword || '');

    if (!currentPassword) {
      throw new Error('กรุณากรอกรหัสผ่านปัจจุบัน');
    }

    if (newPassword.length < 12 || newPassword.length > 128) {
      throw new Error('รหัสผ่านใหม่ต้องมีความยาว 12-128 ตัวอักษร');
    }

    if (currentPassword === newPassword) {
      throw new Error('รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสผ่านเดิม');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === actor.accountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชีของคุณในระบบ');
    }

    const row = rows[index];

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ระบบตรวจสอบรหัสผ่านยังไม่พร้อม');
    }

    const oldSalt = String(row[2] || '');
    const savedHash = String(row[3] || '');

    const enteredHash = hashAdminPassword_(
      currentPassword,
      oldSalt,
      pepper
    );

    if (enteredHash !== savedHash) {
      throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
    }

    const newSalt = Utilities.getUuid();

    const newHash = hashAdminPassword_(
      newPassword,
      newSalt,
      pepper
    );

    const rowNumber = index + 2;

    sheet.getRange(rowNumber, 3).setValue(newSalt);
    sheet.getRange(rowNumber, 4).setValue(newHash);

    logAdminSecurityEvent_(
      actor,
      'CHANGE_MY_SUB_ADMIN_PASSWORD',
      {
        accountId: actor.accountId,
        username: actor.username
      },
      'Sub Admin เปลี่ยนรหัสผ่านของตนเอง'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'เปลี่ยนรหัสผ่านเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// อัปโหลดรูปโปรไฟล์ของ Sub Admin
function uploadMySubAdminProfileImage(token, base64Data, mimeType) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = checkAdminIdentity_(token);

    if (!actor.success || actor.role !== 'SUB_ADMIN') {
      throw new Error('เฉพาะ Sub Admin ที่เข้าสู่ระบบเท่านั้น');
    }

    const allowedTypes = [
      'image/jpeg',
      'image/png',
      'image/webp'
    ];

    if (!allowedTypes.includes(mimeType)) {
      throw new Error('รองรับเฉพาะ JPG, PNG และ WebP');
    }

    const encoded = String(base64Data || '')
      .replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');

    if (!encoded) {
      throw new Error('ไม่พบข้อมูลรูปภาพ');
    }

    const bytes = Utilities.base64Decode(encoded);

    if (bytes.length === 0 || bytes.length > 4 * 1024 * 1024) {
      throw new Error('รูปภาพต้องมีขนาดมากกว่า 0 และไม่เกิน 4 MB');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === actor.accountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชีของคุณในระบบ');
    }

    const oldFileId = String(rows[index][9] || '');

    const properties = PropertiesService.getScriptProperties();

    let folderId = properties.getProperty('ADMIN_PROFILE_FOLDER_ID');
    let folder = null;

    if (folderId) {
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (error) {
        folder = null;
      }
    }

    if (!folder) {
      folder = DriveApp.createFolder('Employee Shuttle Admin Profiles');
      properties.setProperty(
        'ADMIN_PROFILE_FOLDER_ID',
        folder.getId()
      );
    }

    const extension = {
      'image/jpeg': 'jpg',
      'image/png': 'png',
      'image/webp': 'webp'
    }[mimeType];

    const blob = Utilities.newBlob(
      bytes,
      mimeType,
      actor.accountId + '.' + extension
    );

    const newFile = folder.createFile(blob);

    newFile.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

    // บันทึก File ID ในคอลัมน์ J
    sheet.getRange(index + 2, 10).setValue(newFile.getId());

    // ลบรูปเดิมหลังจากบันทึกรูปใหม่สำเร็จ
    if (oldFileId && oldFileId !== newFile.getId()) {
      try {
        DriveApp.getFileById(oldFileId).setTrashed(true);
      } catch (error) {
        // ไม่ให้การลบรูปเดิมกระทบการอัปโหลดรูปใหม่
      }
    }

    logAdminSecurityEvent_(
      actor,
      'UPDATE_MY_SUB_ADMIN_PROFILE_IMAGE',
      {
        accountId: actor.accountId,
        username: actor.username
      },
      'เปลี่ยนรูปโปรไฟล์บัญชี Sub Admin'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'เปลี่ยนรูปโปรไฟล์เรียบร้อยแล้ว',
      profileImageId: newFile.getId(),
      imageUrl: 'https://drive.google.com/thumbnail?id=' +
        newFile.getId() + '&sz=w400'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// Super Admin เปลี่ยนรูปโปรไฟล์ให้ Sub Admin
// ==========================================

function uploadSubAdminProfileImage(
  token,
  targetAccountId,
  base64Data,
  mimeType
) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบ Super Admin ฝั่งเซิร์ฟเวอร์
    const actor = requireSuperAdminSession_(token);

    targetAccountId = String(targetAccountId || '').trim();

    if (!targetAccountId) {
      throw new Error('ไม่พบรหัสบัญชีเป้าหมาย');
    }

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    const allowedTypes = [
      'image/jpeg',
      'image/png',
      'image/webp'
    ];

    if (!allowedTypes.includes(mimeType)) {
      throw new Error('รองรับเฉพาะ JPG, PNG และ WebP');
    }

    const encoded = String(base64Data || '')
      .replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');

    if (!encoded) {
      throw new Error('ไม่พบข้อมูลรูปภาพ');
    }

    const bytes = Utilities.base64Decode(encoded);

    if (bytes.length === 0 || bytes.length > 4 * 1024 * 1024) {
      throw new Error('รูปภาพต้องมีขนาดมากกว่า 0 และไม่เกิน 4 MB');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === targetAccountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชี Sub Admin ในชีต');
    }

    const oldFileId = String(rows[index][9] || '');

    const properties = PropertiesService.getScriptProperties();

    let folderId = properties.getProperty('ADMIN_PROFILE_FOLDER_ID');
    let folder = null;

    if (folderId) {
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (error) {
        folder = null;
      }
    }

    if (!folder) {
      folder = DriveApp.createFolder(
        'Employee Shuttle Admin Profiles'
      );

      properties.setProperty(
        'ADMIN_PROFILE_FOLDER_ID',
        folder.getId()
      );
    }

    const extension = {
      'image/jpeg': 'jpg',
      'image/png': 'png',
      'image/webp': 'webp'
    }[mimeType];

    const blob = Utilities.newBlob(
      bytes,
      mimeType,
      targetAccountId + '.' + extension
    );

    const newFile = folder.createFile(blob);

    newFile.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

    // บันทึก File ID ในคอลัมน์ J
    sheet.getRange(index + 2, 10).setValue(newFile.getId());

    // ลบรูปเดิมหลังจากบันทึกรูปใหม่สำเร็จ
    if (oldFileId && oldFileId !== newFile.getId()) {
      try {
        DriveApp.getFileById(oldFileId).setTrashed(true);
      } catch (error) {
        // ไม่ให้การลบรูปเดิมกระทบการอัปโหลดรูปใหม่
      }
    }

    logAdminSecurityEvent_(
      actor,
      'UPDATE_SUB_ADMIN_PROFILE_IMAGE',
      {
        accountId: targetAccountId,
        username: target.username
      },
      'Super Admin เปลี่ยนรูปโปรไฟล์ของ Sub Admin'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'เปลี่ยนรูปโปรไฟล์เรียบร้อยแล้ว',
      profileImageId: newFile.getId(),
      imageUrl:
        'https://drive.google.com/thumbnail?id=' +
        newFile.getId() + '&sz=w400'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



function checkAdminPermission_(token, permissionKey) {
  const admin = checkAdminIdentity_(token);

  if (!admin.success) {
    return {
      success: false,
      message: 'กรุณาเข้าสู่ระบบผู้ดูแล'
    };
  }

  // Super Admin มีสิทธิ์ทุกอย่าง
  if (admin.role === 'SUPER_ADMIN') {
    return {
      success: true,
      admin: admin
    };
  }

  permissionKey = String(permissionKey || '').trim();

  if (!permissionKey) {
    return {
      success: false,
      message: 'ไม่พบรหัสสิทธิ์ที่ต้องการตรวจสอบ'
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('สิทธิ์ผู้ดูแล');

  if (!sheet || sheet.getLastRow() < 2) {
    return {
      success: false,
      message: 'บัญชีนี้ยังไม่ได้รับสิทธิ์ใช้งาน'
    };
  }

  const rows = sheet.getRange(
    2, 1, sheet.getLastRow() - 1, 5
  ).getValues();

  // รวบรวมสิทธิ์ทั้งหมดของ Sub Admin บัญชีนี้
  const grantedPermissions = new Set();

  rows.forEach(function(row) {
    const accountId = String(row[0] || '').trim();
    const key = String(row[1] || '').trim();

    const allowed =
      row[2] === true ||
      String(row[2]).trim().toUpperCase() === 'TRUE' ||
      String(row[2]).trim() === 'อนุญาต';

    if (accountId === admin.accountId && allowed && key) {
      grantedPermissions.add(key);
    }
  });

  // ตรวจสิทธิ์ที่ร้องขอโดยตรงก่อน
  if (grantedPermissions.has(permissionKey)) {
    return {
      success: true,
      admin: admin
    };
  }

  // manage หรือ delete ให้มีสิทธิ์ดูข้อมูลในหมวดเดียวกันด้วย
  if (permissionKey.endsWith('.view')) {
    const group = permissionKey.slice(0, -5);

    const canManage = grantedPermissions.has(
      group + '.manage'
    );

    const canDelete = grantedPermissions.has(
      group + '.delete'
    );

    if (canManage || canDelete) {
      return {
        success: true,
        admin: admin
      };
    }
  }

  return {
    success: false,
    message: 'บัญชีนี้ไม่มีสิทธิ์ดำเนินการรายการนี้'
  };
}



// ใช้บังคับสิทธิ์ในฟังก์ชันที่ต้องการป้องกัน
function requireAdminPermission_(token, permissionKey) {
  const result = checkAdminPermission_(token, permissionKey);

  if (!result.success) {
    throw new Error(
      result.message || 'ไม่มีสิทธิ์ดำเนินการ'
    );
  }

  return result.admin;
}


// ==========================================
// BOOKING TEAM MANAGEMENT
// ระบบจัดการทีมผู้จอง
// ==========================================

// อ่านรายการทีมสำหรับหน้า booking
// ผู้จองทั่วไปสามารถอ่านเฉพาะทีมที่เปิดใช้งานได้
function getActiveBookingTeams() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('จัดการทีม');

    if (!sheet || sheet.getLastRow() < 2) {
      return {
        success: true,
        teams: []
      };
    }

    const values = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 5
    ).getValues();

    const teams = values
      .filter(row =>
        String(row[1] || '').trim() &&
        String(row[2] || '').trim() === 'เปิดใช้งาน'
      )
      .map(row => ({
        teamId: String(row[0] || ''),
        teamName: String(row[1] || '')
      }));

    return {
      success: true,
      teams: teams
    };

  } catch (error) {
    return {
      success: false,
      teams: [],
      message: error.message
    };
  }
}


// อ่านรายการทีมทั้งหมดสำหรับหน้า Admin
function getAdminBookingTeams(token) {
  try {
    requireAdminPermission_(token, 'booking.manage');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('จัดการทีม');

    if (!sheet) {
      throw new Error('ไม่พบชีตจัดการทีม กรุณาตรวจสอบฐานข้อมูล');
    }

    const teams = [];

    if (sheet.getLastRow() >= 2) {
      const values = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 5
      ).getValues();

      values.forEach(row => {
        const teamId = String(row[0] || '').trim();
        const teamName = String(row[1] || '').trim();

        if (!teamId || !teamName) return;

        teams.push({
          teamId: teamId,
          teamName: teamName,
          status: String(row[2] || 'เปิดใช้งาน'),
          createdAt: row[3] instanceof Date
        ? Utilities.formatDate(row[3], 'Asia/Vientiane', 'yyyy-MM-dd HH:mm:ss')
        : String(row[3] || ''),

      updatedAt: row[4] instanceof Date
        ? Utilities.formatDate(row[4], 'Asia/Vientiane', 'yyyy-MM-dd HH:mm:ss')
        : String(row[4] || '')
        });
      });
    }

    return {
      success: true,
      teams: teams
    };

  } catch (error) {
    return {
      success: false,
      teams: [],
      message: error.message
    };
  }
}


// เพิ่มทีม / เปลี่ยนชื่อทีม / เปิด-ปิดใช้งานทีม
function saveBookingTeam(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    requireAdminPermission_(token, 'booking.manage');

    data = data || {};

    const action = String(data.action || '').trim();
    const teamId = String(data.teamId || '').trim();
    const teamName = String(data.teamName || '').trim();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('จัดการทีม');

    if (!sheet) {
      throw new Error('ไม่พบชีตจัดการทีม กรุณาตรวจสอบฐานข้อมูล');
    }

    if (!['add', 'edit', 'status', 'delete'].includes(action)) {
      throw new Error('คำสั่งจัดการทีมไม่ถูกต้อง');
    }

    const lastRow = sheet.getLastRow();

    const values = lastRow >= 2
      ? sheet.getRange(2, 1, lastRow - 1, 5).getValues()
      : [];

    // เพิ่มทีมใหม่
    if (action === 'add') {
      if (!teamName || teamName.length > 80) {
        throw new Error('กรุณากรอกชื่อทีมไม่เกิน 80 ตัวอักษร');
      }

      const duplicate = values.some(row =>
        String(row[1] || '').trim().toLowerCase() ===
        teamName.toLowerCase()
      );

      if (duplicate) {
        throw new Error('มีชื่อทีมนี้อยู่แล้ว');
      }

      const now = new Date();
      const newTeamId = 'TEAM-' +
        Utilities.getUuid().replace(/-/g, '').substring(0, 12).toUpperCase();

      sheet.appendRow([
        newTeamId,
        teamName,
        'เปิดใช้งาน',
        now,
        now
      ]);

      return {
        success: true,
        message: 'เพิ่มทีมเรียบร้อยแล้ว',
        teamId: newTeamId
      };
    }

    // ค้นหาทีมเดิม
    const index = values.findIndex(row =>
      String(row[0] || '').trim() === teamId
    );

    if (index === -1 || !teamId) {
      throw new Error('ไม่พบทีมที่ต้องการแก้ไข');
    }

    const rowNumber = index + 2;

    // ลบทีมออกจากรายการจัดการทีม โดยไม่แก้ไขข้อมูลการจองย้อนหลัง
    if (action === 'delete') {
      sheet.deleteRow(rowNumber);

  return {
    success: true,
    message: 'ลบทีมเรียบร้อยแล้ว ข้อมูลการจองย้อนหลังยังคงอยู่'
  };
}

    // เปลี่ยนชื่อทีม
    if (action === 'edit') {
      if (!teamName || teamName.length > 80) {
        throw new Error('กรุณากรอกชื่อทีมไม่เกิน 80 ตัวอักษร');
      }

      const duplicate = values.some((row, i) =>
        i !== index &&
        String(row[1] || '').trim().toLowerCase() ===
        teamName.toLowerCase()
      );

      if (duplicate) {
        throw new Error('มีชื่อทีมนี้อยู่แล้ว');
      }

      sheet.getRange(rowNumber, 2).setValue(teamName);
      sheet.getRange(rowNumber, 5).setValue(new Date());

      return {
        success: true,
        message: 'แก้ไขชื่อทีมเรียบร้อยแล้ว'
      };
    }

    // เปิดหรือปิดใช้งานทีม
    if (action === 'status') {
      const newStatus = String(data.status || '').trim();

      if (!['เปิดใช้งาน', 'ปิดใช้งาน'].includes(newStatus)) {
        throw new Error('สถานะทีมไม่ถูกต้อง');
      }

      sheet.getRange(rowNumber, 3).setValue(newStatus);
      sheet.getRange(rowNumber, 5).setValue(new Date());

      return {
        success: true,
        message: newStatus === 'เปิดใช้งาน'
          ? 'เปิดใช้งานทีมเรียบร้อยแล้ว'
          : 'ปิดใช้งานทีมเรียบร้อยแล้ว'
      };
    }

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// ADMIN SESSION INFO
// ส่งข้อมูลบัญชีและสิทธิ์ให้หน้าเว็บ
// ==========================================



function getAdminSessionInfo(token) {
  try {
    const admin = checkAdminIdentity_(token);

    if (!admin.success) {
      throw new Error('หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่');
    }

    const permissions = {};

    if (admin.role === 'SUPER_ADMIN') {
      return {
        success: true,
        username: admin.username,
        adminName: admin.adminName,
        role: admin.role,
        accountId: admin.accountId,
        profileImageId: admin.profileImageId,
        permissions: permissions,
        isSuperAdmin: true
      };
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('สิทธิ์ผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตสิทธิ์ผู้ดูแล');
    }

    if (sheet.getLastRow() >= 2) {
      const rows = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 5
      ).getValues();

      rows.forEach(row => {
        const accountId = String(row[0] || '').trim();
        const permissionKey = String(row[1] || '').trim();

        const allowed =
          row[2] === true ||
          String(row[2]).trim().toUpperCase() === 'TRUE' ||
          String(row[2]).trim() === 'อนุญาต';

        if (
          accountId === admin.accountId &&
          permissionKey &&
          allowed
        ) {
          permissions[permissionKey] = true;
        }
      });
    }

    return {
      success: true,
      username: admin.username,
      adminName: admin.adminName,
      role: admin.role,
      accountId: admin.accountId,
      profileImageId: admin.profileImageId,
      permissions: permissions,
      isSuperAdmin: false
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ตรวจสอบว่าเป็น Super Admin เท่านั้น
function requireSuperAdminSession_(token) {
  const admin = checkAdminIdentity_(token);

  if (!admin.success || admin.role !== 'SUPER_ADMIN') {
    throw new Error('เฉพาะผู้ดูแลระบบหลักเท่านั้นที่ดำเนินการได้');
  }

  return admin;
}

// ตรวจสอบสิทธิ์ก่อนเปิดหน้า Super Admin
function checkSuperAdminPageAccess(token) {
  try {
    const admin = requireSuperAdminSession_(token);

    return {
      success: true,
      username: admin.username,
      adminName: admin.adminName
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

// บันทึกประวัติการเปลี่ยนแปลงด้านความปลอดภัย
function logAdminSecurityEvent_(
  actor,
  action,
  target,
  detail
) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('ประวัติความปลอดภัย');

  if (!sheet) {
    throw new Error('ไม่พบชีตประวัติความปลอดภัย');
  }

  sheet.appendRow([
    new Date(),
    actor ? actor.accountId : '',
    actor ? actor.username : '',
    String(action || ''),
    target ? target.accountId : '',
    target ? target.username : '',
    String(detail || '')
  ]);
}


// ==========================================
// ADMIN PERMISSION CATALOG
// รายการสิทธิ์มาตรฐานสำหรับ Super Admin
// ==========================================

function getAdminPermissionCatalog(token) {

  // อนุญาตเฉพาะ Super Admin ให้เรียกรายการสิทธิ์
  requireSuperAdminSession_(token);

  return [
    {
      group: 'dashboard',
      title: 'หน้าหลักและภาพรวม',
      items: [
        {
          key: 'dashboard.view',
          title: 'ดูข้อมูลภาพรวม'
        }
      ]
    },
    {
      group: 'booking',
      title: 'จัดการข้อมูลการจอง',
      items: [
        {
          key: 'booking.view',
          title: 'ดูข้อมูลการจอง'
        },
        {
          key: 'booking.manage',
          title: 'เพิ่มและแก้ไขข้อมูลการจอง'
        },
        {
          key: 'booking.delete',
          title: 'ลบข้อมูลการจอง'
        }
      ]
    },
    {
      group: 'trip',
      title: 'จัดการรอบเดินรถ',
      items: [
        {
          key: 'trip.view',
          title: 'ดูรอบประจำและรอบพิเศษ'
        },
        {
          key: 'trip.manage',
          title: 'เพิ่มและแก้ไขรอบเดินรถ'
        },
        {
          key: 'trip.delete',
          title: 'ลบรอบเดินรถ'
        }
      ]
    },
    {
      group: 'driver',
      title: 'จัดการบัญชีคนขับ',
      items: [
        {
          key: 'driver.view',
          title: 'ดูข้อมูลคนขับ'
        },
        {
          key: 'driver.manage',
          title: 'เพิ่มและแก้ไขข้อมูลคนขับ'
        },
        {
          key: 'driver.delete',
          title: 'ลบบัญชีคนขับ'
        }
      ]
    },
    {
      group: 'vehicle',
      title: 'จัดการข้อมูลรถ',
      items: [
        {
          key: 'vehicle.view',
          title: 'ดูข้อมูลรถ'
        },
        {
          key: 'vehicle.manage',
          title: 'เพิ่มและแก้ไขข้อมูลรถ'
        },
        {
          key: 'vehicle.delete',
          title: 'ลบข้อมูลรถ'
        }
      ]
    },
    {
      group: 'assignment',
      title: 'จัดการมอบหมายรถ',
      items: [
        {
          key: 'assignment.view',
          title: 'ดูรายการมอบหมายรถ'
        },
        {
          key: 'assignment.manage',
          title: 'เพิ่มและแก้ไขการมอบหมายรถ'
        },
        {
          key: 'assignment.delete',
          title: 'ลบรายการมอบหมายรถ'
        }
      ]
    },
    {
      group: 'history',
      title: 'ประวัติการเดินทาง',
      items: [
        {
          key: 'history.view',
          title: 'ดูประวัติการเดินทาง'
        }
      ]
    },
    {
      group: 'announcement',
      title: 'จัดการประกาศข่าวสาร',
      items: [
        {
          key: 'announcement.view',
          title: 'ดูประกาศข่าวสาร'
        },
        {
          key: 'announcement.manage',
          title: 'สร้างและแก้ไขประกาศ'
        },
        {
          key: 'announcement.delete',
          title: 'ลบประกาศ'
        }
      ]
    },
    {
      group: 'banner',
      title: 'จัดการแบนเนอร์หน้าจอง',
      items: [
        {
          key: 'banner.view',
          title: 'ดูแบนเนอร์'
        },
        {
          key: 'banner.manage',
          title: 'เพิ่มและแก้ไขแบนเนอร์'
        },
        {
          key: 'banner.delete',
          title: 'ลบแบนเนอร์'
        }
      ]
    },
    {
      group: 'pickup',
      title: 'จัดการจุดขึ้น-ลงรถ',
      items: [
        {
          key: 'pickup.view',
          title: 'ดูจุดขึ้น-ลงรถ'
        },
        {
          key: 'pickup.manage',
          title: 'เพิ่มและแก้ไขจุดขึ้น-ลงรถ'
        },
        {
          key: 'pickup.delete',
          title: 'ลบจุดขึ้น-ลงรถ'
        }
      ]
    },
    {
      group: 'alerts',
      title: 'การแจ้งเตือน',
      items: [
        {
          key: 'alerts.view',
          title: 'ดูการแจ้งเตือน'
        }
      ]
    },
    {
        group: 'route',
        title: 'ตั้งค่าเส้นทาง',
        items: [
          {
            key: 'route.view',
            title: 'ดูลำดับเส้นทาง'
          },
          {
            key: 'route.manage',
            title: 'เพิ่มและแก้ไขลำดับเส้นทาง'
          },
          {
            key: 'route.delete',
            title: 'ลบพื้นที่ในเส้นทาง'
          }
        ]
      },
    {
      group: 'bookingArchive',
      title: 'จัดการประวัติและสำรองข้อมูลการจอง',
      items: [
        {
          key: 'bookingArchive.view',
          title: 'ดูข้อมูลประวัติการจอง'
        },
        {
          key: 'bookingArchive.delete',
          title: 'ลบข้อมูลเก่าหลังสำรองข้อมูล'
        }
      ]
    }
  ];
}


// ==========================================
// SUB ADMIN PERMISSION MANAGEMENT
// จัดการสิทธิ์บัญชี Sub Admin
// ==========================================


// ค้นหาบัญชีผู้ดูแลด้วยรหัสประจำบัญชี
function getAdminAccountById_(accountId) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('บัญชีผู้ดูแล');

  if (!sheet || sheet.getLastRow() < 2) {
    return null;
  }

  const rows = sheet.getRange(
    2, 1, sheet.getLastRow() - 1, 10
  ).getValues();

  const row = rows.find(item =>
    String(item[8] || '').trim() ===
    String(accountId || '').trim()
  );

  if (!row) {
    return null;
  }

  return {
    username: String(row[0] || ''),
    adminName: String(row[1] || ''),
    role: String(row[4] || ''),
    status: String(row[5] || ''),
    accountId: String(row[8] || ''),
    profileImageId: String(row[9] || '')
  };
}


// โหลดรายชื่อบัญชี Sub Admin
function getSubAdminAccounts(token) {

  try {

    requireSuperAdminSession_(token);

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      return {
        success: true,
        accounts: []
      };
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const accounts = rows
      .filter(row =>
        String(row[4] || '').trim() === 'SUB_ADMIN'
      )
      .map(row => ({
        accountId: String(row[8] || ''),
        username: String(row[0] || ''),
        adminName: String(row[1] || ''),
        status: String(row[5] || ''),
        profileImageId: String(row[9] || '')
      }))
      .filter(account => account.accountId);

    return {
      success: true,
      accounts: accounts
    };

  } catch (error) {

    return {
      success: false,
      message: error.message,
      accounts: []
    };

  }
}


// เปลี่ยนสถานะบัญชี Sub Admin
function setSubAdminAccountStatus(token, targetAccountId, newStatus) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    targetAccountId = String(targetAccountId || '').trim();
    newStatus = String(newStatus || '').trim();

    if (!targetAccountId) {
      throw new Error('ไม่พบรหัสบัญชีที่ต้องการแก้ไข');
    }

    if (!['เปิดใช้งาน', 'ปิดใช้งาน'].includes(newStatus)) {
      throw new Error('สถานะบัญชีไม่ถูกต้อง');
    }

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === targetAccountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชี Sub Admin ในฐานข้อมูล');
    }

    const oldStatus = String(rows[index][5] || '').trim();

    if (oldStatus === newStatus) {
      return {
        success: true,
        message: 'บัญชีมีสถานะนี้อยู่แล้ว',
        status: newStatus
      };
    }

    // คอลัมน์ F คือสถานะบัญชี
    sheet.getRange(index + 2, 6).setValue(newStatus);

    logAdminSecurityEvent_(
      actor,
      newStatus === 'เปิดใช้งาน'
        ? 'ENABLE_SUB_ADMIN'
        : 'DISABLE_SUB_ADMIN',
      target,
      'เปลี่ยนสถานะจาก ' + oldStatus + ' เป็น ' + newStatus
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'เปลี่ยนสถานะบัญชีเรียบร้อยแล้ว',
      status: newStatus
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// แก้ไขชื่อผู้ใช้และชื่อผู้ดูแล Sub Admin
function updateSubAdminAccount(token, targetAccountId, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    targetAccountId = String(targetAccountId || '').trim();
    data = data || {};

    const username = String(data.username || '')
      .trim()
      .toLowerCase();

    const adminName = String(data.adminName || '').trim();

    if (!targetAccountId) {
      throw new Error('ไม่พบรหัสบัญชีที่ต้องการแก้ไข');
    }

    if (!/^[a-zA-Z0-9_]{4,30}$/.test(username)) {
      throw new Error('ชื่อผู้ใช้ต้องมี 4-30 ตัว ใช้ภาษาอังกฤษ ตัวเลข หรือ _');
    }

    if (!adminName || adminName.length > 100) {
      throw new Error('กรุณากรอกชื่อผู้ดูแลให้ถูกต้อง');
    }

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const duplicate = rows.some(row =>
      String(row[8] || '').trim() !== targetAccountId &&
      String(row[0] || '').trim().toLowerCase() === username
    );

    if (duplicate) {
      throw new Error('ชื่อผู้ใช้นี้ถูกใช้แล้ว กรุณาเลือกชื่ออื่น');
    }

    const rowNumber = rows.findIndex(row =>
      String(row[8] || '').trim() === targetAccountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    ) + 2;

    if (rowNumber < 2) {
      throw new Error('ไม่พบบัญชี Sub Admin ในฐานข้อมูล');
    }

    const oldUsername = target.username;
    const oldAdminName = target.adminName;

    sheet.getRange(rowNumber, 1).setValue(username);
    sheet.getRange(rowNumber, 2).setValue(adminName);

    logAdminSecurityEvent_(
      actor,
      'UPDATE_SUB_ADMIN',
      {
        accountId: targetAccountId,
        username: username
      },
      'แก้ไขข้อมูลบัญชี จากชื่อผู้ใช้ ' +
      oldUsername + ' เป็น ' + username +
      ' และชื่อผู้ดูแลจาก ' + oldAdminName +
      ' เป็น ' + adminName
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'แก้ไขข้อมูลบัญชีเรียบร้อยแล้ว',
      account: {
        accountId: targetAccountId,
        username: username,
        adminName: adminName,
        status: target.status
      }
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// รีเซ็ตรหัสผ่านบัญชี Sub Admin โดย Super Admin
function resetSubAdminPassword(token, targetAccountId, newPassword) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    targetAccountId = String(targetAccountId || '').trim();
    newPassword = String(newPassword || '');

    if (!targetAccountId) {
      throw new Error('ไม่พบรหัสบัญชีที่ต้องการรีเซ็ตรหัสผ่าน');
    }

    if (newPassword.length < 12 || newPassword.length > 128) {
      throw new Error('รหัสผ่านต้องมีความยาว 12-128 ตัวอักษร');
    }

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ไม่พบข้อมูลบัญชีผู้ดูแล');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[8] || '').trim() === targetAccountId &&
      String(row[4] || '').trim() === 'SUB_ADMIN'
    );

    if (index === -1) {
      throw new Error('ไม่พบบัญชี Sub Admin ในฐานข้อมูล');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ไม่พบค่าความปลอดภัยสำหรับระบบรหัสผ่าน');
    }

    const newSalt = Utilities.getUuid();

    const newPasswordHash = hashAdminPassword_(
      newPassword,
      newSalt,
      pepper
    );

    const rowNumber = index + 2;

    // คอลัมน์ C คือ Salt และ D คือ Password Hash
    sheet.getRange(rowNumber, 3).setValue(newSalt);
    sheet.getRange(rowNumber, 4).setValue(newPasswordHash);

    logAdminSecurityEvent_(
      actor,
      'RESET_SUB_ADMIN_PASSWORD',
      target,
      'Super Admin รีเซ็ตรหัสผ่านบัญชี Sub Admin'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'รีเซ็ตรหัสผ่านเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

function updateMySuperAdminName(token, newName) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    newName = String(newName || '').trim();

    if (!newName || newName.length > 100) {
      throw new Error('กรุณากรอกชื่อไม่เกิน 100 ตัวอักษร');
    }

    const account = getAdminAccountRecord_(actor.username);

    if (
      !account ||
      account.role !== 'SUPER_ADMIN' ||
      account.status !== 'เปิดใช้งาน' ||
      account.accountId !== actor.accountId
    ) {
      throw new Error('ไม่พบบัญชี Super Admin ที่กำลังใช้งาน');
    }

    if (newName === account.adminName) {
      throw new Error('ชื่อใหม่เหมือนกับชื่อเดิม');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
    }

    // คอลัมน์ B คือชื่อผู้ดูแล
    sheet.getRange(account.rowNumber, 2).setValue(newName);

    logAdminSecurityEvent_(
      actor,
      'CHANGE_SUPER_ADMIN_NAME',
      actor,
      'เปลี่ยนชื่อผู้ดูแลระบบหลักเป็น: ' + newName
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'เปลี่ยนชื่อผู้ดูแลระบบหลักเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// SUPER ADMIN เปลี่ยนรหัสผ่านของตัวเอง
// ==========================================

function changeMySuperAdminPassword(
  token,
  currentPassword,
  newPassword,
  confirmNewPassword
) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบเซสชันและบทบาทจากฝั่งเซิร์ฟเวอร์
    const actor = requireSuperAdminSession_(token);

    currentPassword = String(currentPassword || '');
    newPassword = String(newPassword || '');
    confirmNewPassword = String(confirmNewPassword || '');

    if (!currentPassword || !newPassword || !confirmNewPassword) {
      throw new Error('กรุณากรอกรหัสผ่านให้ครบทุกช่อง');
    }

    if (newPassword.length < 12 || newPassword.length > 128) {
      throw new Error('รหัสผ่านใหม่ต้องมีความยาว 12-128 ตัวอักษร');
    }

    if (newPassword !== confirmNewPassword) {
      throw new Error('รหัสผ่านใหม่และการยืนยันไม่ตรงกัน');
    }

    if (currentPassword === newPassword) {
      throw new Error('รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสผ่านปัจจุบัน');
    }

    // ค้นหาบัญชีจากตัวตนที่ผ่านการตรวจสอบแล้วเท่านั้น
    const account = getAdminAccountRecord_(actor.username);

    if (
      !account ||
      account.role !== 'SUPER_ADMIN' ||
      account.status !== 'เปิดใช้งาน' ||
      account.accountId !== actor.accountId
    ) {
      throw new Error('ไม่พบบัญชี Super Admin ที่กำลังใช้งาน');
    }

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('บัญชีผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
    }

    const rowNumber = account.rowNumber;

    // อ่าน Salt และ Password Hash ปัจจุบัน
    const accountData = sheet
      .getRange(rowNumber, 1, 1, 10)
      .getValues()[0];

    const savedSalt = String(accountData[2] || '');
    const savedHash = String(accountData[3] || '');

    if (!savedSalt || !savedHash) {
      throw new Error('ข้อมูลรหัสผ่านของบัญชีไม่สมบูรณ์');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ไม่พบค่าความปลอดภัยสำหรับระบบรหัสผ่าน');
    }

    // ตรวจสอบรหัสผ่านปัจจุบัน
    const currentHash = hashAdminPassword_(
      currentPassword,
      savedSalt,
      pepper
    );

    if (currentHash !== savedHash) {
      throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
    }

    // สร้าง Salt และ Hash ใหม่ด้วยระบบเดิม
    const newSalt =
      Utilities.getUuid() + Utilities.getUuid();

    const newPasswordHash = hashAdminPassword_(
      newPassword,
      newSalt,
      pepper
    );

    // ตรวจสอบว่าชีตประวัติความปลอดภัยพร้อมใช้งานก่อนบันทึก
    const auditSheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('ประวัติความปลอดภัย');

    if (!auditSheet) {
      throw new Error('ไม่พบชีตประวัติความปลอดภัย กรุณาตรวจสอบฐานข้อมูล');
    }

    // บันทึก Salt และ Hash ใหม่ลงคอลัมน์ C และ D
    sheet
      .getRange(rowNumber, 3, 1, 2)
      .setValues([[newSalt, newPasswordHash]]);

    // บันทึกประวัติ โดยไม่บันทึกรหัสผ่าน
    logAdminSecurityEvent_(
      actor,
      'CHANGE_SUPER_ADMIN_PASSWORD',
      actor,
      'Super Admin เปลี่ยนรหัสผ่านบัญชีของตัวเอง'
    );

    SpreadsheetApp.flush();

    // ยกเลิกเซสชันเดิม บังคับให้เข้าสู่ระบบใหม่
    CacheService.getScriptCache().remove(
      'ADMIN_SESSION_' + token
    );

    return {
      success: true,
      message: 'เปลี่ยนรหัสผ่านสำเร็จ กรุณาเข้าสู่ระบบใหม่'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// โหลดประวัติความปลอดภัยสำหรับ Super Admin
function getAdminSecurityHistory(token, limit) {
  try {
    requireSuperAdminSession_(token);

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('ประวัติความปลอดภัย');

    if (!sheet || sheet.getLastRow() < 2) {
      return {
        success: true,
        history: []
      };
    }

    limit = Number(limit) || 100;
    limit = Math.max(1, Math.min(limit, 300));

    const lastRow = sheet.getLastRow();
    const firstRow = Math.max(2, lastRow - limit + 1);
    const rowCount = lastRow - firstRow + 1;

    const rows = sheet.getRange(
      firstRow, 1, rowCount, 7
    ).getValues();

    const history = rows.reverse().map(row => ({
      date: row[0] instanceof Date
        ? row[0].toISOString()
        : String(row[0] || ''),
      actorAccountId: String(row[1] || ''),
      actorUsername: String(row[2] || ''),
      action: String(row[3] || ''),
      targetAccountId: String(row[4] || ''),
      targetUsername: String(row[5] || ''),
      detail: String(row[6] || '')
    }));

    return {
      success: true,
      history: history
    };

  } catch (error) {
    return {
      success: false,
      message: error.message,
      history: []
    };
  }
}


// ==========================================
// CREATE SUB ADMIN ACCOUNT
// สร้างบัญชีผู้ดูแลระบบย่อย
// ==========================================

function createSubAdminAccount(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    data = data || {};

    const username = String(data.username || '')
      .trim()
      .toLowerCase();

    const adminName = String(data.adminName || '').trim();
    const password = String(data.password || '');

    // ตรวจสอบชื่อผู้ใช้
    if (!/^[a-zA-Z0-9_]{4,30}$/.test(username)) {
      throw new Error(
        'ชื่อผู้ใช้ต้องมี 4-30 ตัว ใช้ภาษาอังกฤษ ตัวเลข หรือ _'
      );
    }

    // ตรวจสอบชื่อผู้ดูแล
    if (!adminName || adminName.length > 100) {
      throw new Error('กรุณากรอกชื่อผู้ดูแลให้ถูกต้อง');
    }

    // ตรวจสอบรหัสผ่าน
    if (password.length < 12 || password.length > 128) {
      throw new Error('รหัสผ่านต้องมีความยาว 12-128 ตัวอักษร');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ระบบเข้ารหัสรหัสผ่านยังไม่พร้อม');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
    }

    // ป้องกันชื่อผู้ใช้ซ้ำ
    if (sheet.getLastRow() >= 2) {
      const existingUsers = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 1
      ).getValues();

      const duplicated = existingUsers.some(row =>
        String(row[0] || '').trim().toLowerCase() === username
      );

      if (duplicated) {
        throw new Error('ชื่อผู้ใช้นี้มีอยู่ในระบบแล้ว');
      }
    }

    // สร้าง Salt และเข้ารหัสรหัสผ่าน
    const salt = Utilities.getUuid() + Utilities.getUuid();

    const passwordHash = hashAdminPassword_(
      password,
      salt,
      pepper
    );

    const accountId = 'ADM-' +
      Utilities.getUuid()
        .replace(/-/g, '')
        .substring(0, 12)
        .toUpperCase();

    // เพิ่มบัญชี Sub Admin
    sheet.appendRow([
      username,
      adminName,
      salt,
      passwordHash,
      'SUB_ADMIN',
      'เปิดใช้งาน',
      new Date(),
      '',
      accountId,
      ''
    ]);

    // บันทึกประวัติความปลอดภัย
    logAdminSecurityEvent_(
      actor,
      'CREATE_SUB_ADMIN',
      {
        accountId: accountId,
        username: username
      },
      'สร้างบัญชี Sub Admin ใหม่'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'สร้างบัญชี Sub Admin เรียบร้อยแล้ว',
      account: {
        accountId: accountId,
        username: username,
        adminName: adminName,
        status: 'เปิดใช้งาน'
      }
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// โหลดสิทธิ์ของ Sub Admin ที่เลือก
function getSubAdminPermissions(token, targetAccountId) {

  try {

    requireSuperAdminSession_(token);

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    const catalog = getAdminPermissionCatalog(token);

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('สิทธิ์ผู้ดูแล');

    const allowedKeys = [];

    if (sheet && sheet.getLastRow() >= 2) {

      const rows = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 5
      ).getValues();

      rows.forEach(row => {

        const sameAccount =
          String(row[0] || '').trim() === target.accountId;

        const isAllowed =
          row[2] === true ||
          String(row[2] || '').trim().toUpperCase() === 'TRUE' ||
          String(row[2] || '').trim() === 'อนุญาต';

        if (sameAccount && isAllowed) {
          allowedKeys.push(String(row[1] || '').trim());
        }

      });
    }

    const validKeys = new Set();

    catalog.forEach(group => {
      group.items.forEach(item => {
        validKeys.add(item.key);
      });
    });

    return {
      success: true,
      account: target,
      permissions: [...new Set(allowedKeys)]
        .filter(key => validKeys.has(key))
    };

  } catch (error) {

    return {
      success: false,
      message: error.message,
      permissions: []
    };

  }
}


// บันทึกสิทธิ์ Sub Admin
function saveSubAdminPermissions(
  token,
  targetAccountId,
  selectedPermissionKeys
) {

  const lock = LockService.getScriptLock();

  try {

    lock.waitLock(10000);

    const actor = requireSuperAdminSession_(token);

    const target = getAdminAccountById_(targetAccountId);

    if (!target || target.role !== 'SUB_ADMIN') {
      throw new Error('ไม่พบบัญชี Sub Admin ที่เลือก');
    }

    if (actor.accountId === target.accountId) {
      throw new Error('ไม่สามารถเปลี่ยนสิทธิ์บัญชีของตัวเองได้');
    }

    if (!Array.isArray(selectedPermissionKeys)) {
      throw new Error('รูปแบบข้อมูลสิทธิ์ไม่ถูกต้อง');
    }

    const catalog = getAdminPermissionCatalog(token);

    const validKeys = [];

    catalog.forEach(group => {
      group.items.forEach(item => {
        validKeys.push(item.key);
      });
    });

    const selected = [...new Set(
      selectedPermissionKeys.map(key =>
        String(key || '').trim()
      )
    )];

    const invalidKeys = selected.filter(key =>
      !validKeys.includes(key)
    );

    if (invalidKeys.length > 0) {
      throw new Error('พบรหัสสิทธิ์ที่ไม่ถูกต้อง');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheet = ss.getSheetByName('สิทธิ์ผู้ดูแล');

    if (!sheet) {
      throw new Error('ไม่พบชีตสิทธิ์ผู้ดูแล');
    }

    const lastRow = sheet.getLastRow();

    // เก็บเฉพาะข้อมูลของบัญชีอื่นไว้
    let otherRows = [];

    if (lastRow >= 2) {

      const existingRows = sheet.getRange(
        2, 1, lastRow - 1, 5
      ).getValues();

      otherRows = existingRows.filter(row =>
        String(row[0] || '').trim() !== target.accountId
      );

      sheet.getRange(
        2, 1, lastRow - 1, 5
      ).clearContent();

      if (otherRows.length > 0) {
        sheet.getRange(
          2, 1, otherRows.length, 5
        ).setValues(otherRows);
      }
    }

    // บันทึกทุกสิทธิ์ของบัญชีนี้
    // true = อนุญาต
    // false = ไม่อนุญาต
    const now = new Date();

    const newRows = validKeys.map(key => [
      target.accountId,
      key,
      selected.includes(key),
      actor.username,
      now
    ]);

    if (newRows.length > 0) {

      const startRow = sheet.getLastRow() + 1;

      sheet.getRange(
        startRow,
        1,
        newRows.length,
        5
      ).setValues(newRows);
    }

    // บันทึกประวัติความปลอดภัย
    logAdminSecurityEvent_(
      actor,
      'UPDATE_SUB_ADMIN_PERMISSIONS',
      target,
      'กำหนดสิทธิ์ใหม่ จำนวน ' +
      selected.length + ' รายการ'
    );

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'บันทึกสิทธิ์ Sub Admin เรียบร้อยแล้ว',
      permissionCount: selected.length
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };

  } finally {

    if (lock.hasLock()) {
      lock.releaseLock();
    }

  }
}


// ==========================================
// ROUTE AREA MANAGEMENT
// จัดการลำดับพื้นที่ขาไปและขากลับ
// ==========================================

// โหลดลำดับพื้นที่สำหรับหน้าแอดมิน
function getAdminRouteSettings(token) {
  try {
    // ตรวจสอบสิทธิ์ดูการตั้งค่าเส้นทาง
    const admin = requireAdminPermission_(
      token,
      'route.view'
    );

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('ลำดับเส้นทาง');

    if (!sheet) {
      throw new Error('ไม่พบชีตลำดับเส้นทาง กรุณาตรวจสอบฐานข้อมูล');
    }

    const lastRow = sheet.getLastRow();

    const result = {
      success: true,
      outbound: [],
      inbound: []
    };

    if (lastRow < 2) {
      return result;
    }

    const rows = sheet.getRange(
      2, 1, lastRow - 1, 4
    ).getDisplayValues();

    rows.forEach(function(row) {
      const direction = String(row[0] || '').trim();
      const area = String(row[2] || '').trim();
      const status = String(row[3] || '').trim();

      if (!area || status !== 'เปิดใช้งาน') {
        return;
      }

      if (direction === 'ขาไป') {
        result.outbound.push({
          order: Number(row[1]) || 0,
          area: area
        });
      }

      if (direction === 'ขากลับ') {
        result.inbound.push({
          order: Number(row[1]) || 0,
          area: area
        });
      }
    });

    result.outbound.sort((a, b) => a.order - b.order);
    result.inbound.sort((a, b) => a.order - b.order);

    return result;

  } catch (error) {
    return {
      success: false,
      message: error.message,
      outbound: [],
      inbound: []
    };
  }
}


// บันทึกลำดับพื้นที่ขาไปและขากลับ
function saveAdminRouteSettings(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์แก้ไขการตั้งค่าเส้นทาง
    const admin = requireAdminPermission_(
      token,
      'route.manage'
    );

    data = data || {};

    const outbound = Array.isArray(data.outbound)
      ? data.outbound : [];

    const inbound = Array.isArray(data.inbound)
      ? data.inbound : [];

    function cleanAreas(areas, direction) {
      const cleaned = areas.map(function(area) {
        return String(area || '').trim();
      });

      if (cleaned.length < 2) {
        throw new Error(
          direction + ' ต้องมีพื้นที่อย่างน้อย 2 พื้นที่'
        );
      }

      if (cleaned.length > 30) {
        throw new Error('กำหนดพื้นที่ได้ไม่เกิน 30 พื้นที่ต่อเส้นทาง');
      }

      if (cleaned.some(area => !area)) {
        throw new Error('กรุณากรอกชื่อพื้นที่ให้ครบ');
      }

      const normalized = cleaned.map(area => area.toLowerCase());

      if (new Set(normalized).size !== normalized.length) {
        throw new Error(
          'พบชื่อพื้นที่ซ้ำในเส้นทาง' + direction
        );
      }

      return cleaned;
    }

    const cleanOutbound = cleanAreas(outbound, 'ขาไป');
    const cleanInbound = cleanAreas(inbound, 'ขากลับ');

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('ลำดับเส้นทาง');

    if (!sheet) {
      throw new Error('ไม่พบชีตลำดับเส้นทาง');
    }


    // ตรวจสอบว่ามีการลบพื้นที่เดิมหรือไม่
    const existingLastRow = sheet.getLastRow();

    const existingRouteRows = existingLastRow >= 2
      ? sheet.getRange(
          2, 1, existingLastRow - 1, 4
        ).getDisplayValues()
      : [];

    const nextOutboundSet = new Set(
      cleanOutbound.map(area => area.trim().toLowerCase())
    );

    const nextInboundSet = new Set(
      cleanInbound.map(area => area.trim().toLowerCase())
    );

    const hasDeletedArea = existingRouteRows.some(function(row) {
      const direction = String(row[0] || '').trim();
      const oldArea = String(row[2] || '').trim().toLowerCase();
      const status = String(row[3] || '').trim();

      if (!oldArea || status !== 'เปิดใช้งาน') {
        return false;
      }

      if (direction === 'ขาไป') {
        return !nextOutboundSet.has(oldArea);
      }

      if (direction === 'ขากลับ') {
        return !nextInboundSet.has(oldArea);
      }

      return false;
    });

    // หากมีการลบพื้นที่ ต้องมีสิทธิ์ route.delete เพิ่มเติม
    if (hasDeletedArea) {
      requireAdminPermission_(
        token,
        'route.delete'
      );
    }


    const rows = [];

    cleanOutbound.forEach(function(area, index) {
      rows.push([
        'ขาไป',
        index + 1,
        area,
        'เปิดใช้งาน'
      ]);
    });

    cleanInbound.forEach(function(area, index) {
      rows.push([
        'ขากลับ',
        index + 1,
        area,
        'เปิดใช้งาน'
      ]);
    });

    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      sheet.getRange(
        2, 1, lastRow - 1, 4
      ).clearContent();
    }

    sheet.getRange(
      2, 1, rows.length, 4
    ).setValues(rows);

    return {
      success: true,
      message: 'บันทึกลำดับเส้นทางเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function logoutAdmin(token) {
  if (!token || typeof token !== 'string') {
    return { success: false };
  }

  CacheService.getScriptCache().remove(
    'ADMIN_SESSION_' + token
  );

  return { success: true };
}



function getAvailableTrips(dateString) {
  try {
    if (
      !dateString ||
      !/^\d{4}-\d{2}-\d{2}$/.test(dateString)
    ) {
      return {
        success: false,
        message: 'กรุณาเลือกวันที่เดินทาง'
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const parts = dateString.split('-').map(Number);

    const travelDate = new Date(
      parts[0], parts[1] - 1, parts[2]
    );

    if (
      travelDate.getFullYear() !== parts[0] ||
      travelDate.getMonth() !== parts[1] - 1 ||
      travelDate.getDate() !== parts[2]
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }

    const weekday = travelDate.getDay();

    function formatDate(value) {
      if (!value) return '';

      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      return String(value).trim();
    }

    function formatTime(value) {
      if (
        value === '' ||
        value === null ||
        value === undefined
      ) {
        return '';
      }

      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'HH:mm'
        );
      }

      if (typeof value === 'number') {
        const totalMinutes =
          Math.round(value * 1440) % 1440;

        return String(
          Math.floor(totalMinutes / 60)
        ).padStart(2, '0') + ':' +
        String(totalMinutes % 60).padStart(2, '0');
      }

      return String(value).trim();
    }

    const assignmentSheet =
      ss.getSheetByName('มอบหมายรถ');

    const regularSheet =
      ss.getSheetByName('รอบเดินรถ');

    const specialSheet =
      ss.getSheetByName('รอบพิเศษ');

    const vehicleSheet =
      ss.getSheetByName('ข้อมูลรถ');

    const driverAccountSheet =
      ss.getSheetByName('บัญชีคนขับ');

    const driverAccountData = driverAccountSheet
      ? driverAccountSheet.getDataRange().getValues()
    : [];

    if (
      !assignmentSheet ||
      !regularSheet ||
      !specialSheet ||
      !vehicleSheet
    ) {
      throw new Error('ไม่พบชีตฐานข้อมูลที่จำเป็น');
    }

    const assignmentData =
      assignmentSheet.getDataRange().getValues();

    const regularData =
      regularSheet.getDataRange().getValues();

    const specialData =
      specialSheet.getDataRange().getValues();

    const vehicleData =
      vehicleSheet.getDataRange().getValues();


    // ตรวจสอบประวัติการยกเลิกรอบฉุกเฉิน
    // ใช้รหัสรอบ + ประเภท + วันที่ เพื่อยกเลิกเฉพาะวัน
    const emergencyCancelSheet =
      ss.getSheetByName('ประวัติการยกเลิกรอบฉุกเฉิน');

    const cancelledTripKeys = new Set();

    if (emergencyCancelSheet &&
        emergencyCancelSheet.getLastRow() >= 2) {

      const cancelRows =
        emergencyCancelSheet.getDataRange().getValues();

      for (let i = 1; i < cancelRows.length; i++) {
        const row = cancelRows[i];

        const cancelledDate = formatDate(row[1]);
        const cancelledType = String(row[2] || '').trim();
        const cancelledTripId = String(row[3] || '').trim();
        
        const cancelStatus = String(
          row[11] || row[9] || ''
        ).trim();

        if (
          cancelledDate &&
          cancelledType &&
          cancelledTripId &&
          cancelStatus === 'ยกเลิกแล้ว'
        ) {
          cancelledTripKeys.add(
            cancelledDate + '|' +
            cancelledType + '|' +
            cancelledTripId
          );
        }
      }
    }

    const requestedDateCancelled = function(type, tripId) {
      return cancelledTripKeys.has(
        dateString + '|' + type + '|' + tripId
      );
    };


    // ค้นหาข้อมูลรถตามรหัสรถ
    function findVehicle(vehicleId) {
      return vehicleData.find((row, index) =>
        index > 0 &&
        String(row[0]).trim() === vehicleId &&
        String(row[4]).trim() === 'เปิดใช้งาน'
      );
    }
    // ค้นหาเบอร์โทรศัพท์ของคนขับ
  function findDriverPhone(driverName, vehicleId) {
  const name = String(driverName || '').trim();
  const vehicle = String(vehicleId || '').trim();

  if (!name || driverAccountData.length <= 1) {
    return '';
  }

  const matches = driverAccountData.slice(1).filter(row =>
    String(row[3] || '').trim() === name &&
    String(row[5] || '').trim() === 'เปิดใช้งาน'
  );

  if (matches.length === 1) {
    return String(matches[0][8] || '').trim();
  }

  // หากชื่อซ้ำ ให้ลองจับคู่ด้วยรหัสรถด้วย
  const vehicleMatch = matches.filter(row =>
    String(row[4] || '').trim() === vehicle
  );

  if (vehicleMatch.length === 1) {
    return String(vehicleMatch[0][8] || '').trim();
  }

  // หากระบุคนขับได้ไม่แน่ชัด จะไม่แสดงเบอร์ผิดคน
  return '';
}

    // ดึงรถทุกคันที่ได้รับมอบหมายในรอบนี้
    function getVehicleOptions(
      tripId,
      defaultVehicleId,
      defaultDriver,
      defaultDeparture,
      defaultArrival
    ) {
      const assignments = assignmentData.filter(
        (row, index) => {
          if (index === 0) return false;

          return (
            formatDate(row[1]) === dateString &&
            String(row[2]).trim() === tripId &&
            String(row[8]).trim() === 'เปิดใช้งาน'
          );
        }
      );

      const options = [];

      if (assignments.length > 0) {
        assignments.forEach(row => {
          const vehicleId = String(row[4] || '').trim();
          const vehicle = findVehicle(vehicleId);

          if (!vehicleId || !vehicle) return;

          options.push({
            vehicleId: vehicleId,
            driverName: String(row[5] || '').trim(),
            driverPhone: findDriverPhone(
              String(row[5] || '').trim(),
              vehicleId
            ),
            plate: String(vehicle[1] || '').trim(),
            capacity: Number(vehicle[3]) || 0,
            departure: formatTime(row[6]) ||
            formatTime(defaultDeparture),
            arrival: formatTime(row[7]) ||
            formatTime(defaultArrival)
          });
        });

      } else {
        // ถ้ายังไม่มีรายการมอบหมายรถ
        // ให้ใช้รถตั้งต้นจากรอบประจำหรือรอบพิเศษ
        const vehicleId =
          String(defaultVehicleId || '').trim();

        const vehicle = vehicleId
          ? findVehicle(vehicleId)
          : null;

        if (vehicle) {
          options.push({
            vehicleId: vehicleId,
            driverName: String(defaultDriver || '').trim(),
            driverPhone: findDriverPhone(
              String(defaultDriver || '').trim(),
            vehicleId
            ),
            plate: String(vehicle[1] || '').trim(),
            capacity: Number(vehicle[3]) || 0,
            departure: formatTime(defaultDeparture),
            arrival: formatTime(defaultArrival)
          });
        }
      }

      return options;
    }

    // โหลดลำดับพื้นที่ตามทิศทาง
    const routeSheet = ss.getSheetByName('ลำดับเส้นทาง');

    const routeRows = routeSheet && routeSheet.getLastRow() >= 2
      ? routeSheet.getRange(
          2, 1, routeSheet.getLastRow() - 1, 4
        ).getDisplayValues()
      : [];

    
    function getRouteAreas(direction, start, destination) {

      const routeDirection = String(direction || '').trim();

      const allAreas = routeRows
        .filter(row =>
          String(row[0] || '').trim() === routeDirection &&
          String(row[3] || '').trim() === 'เปิดใช้งาน' &&
          String(row[2] || '').trim() !== ''
        )
        .sort((a, b) => Number(a[1]) - Number(b[1]))
        .map(row => String(row[2]).trim());

      const startArea = String(start || '').trim();
      const endArea = String(destination || '').trim();

      const startIndex = allAreas.indexOf(startArea);
      const endIndex = allAreas.indexOf(endArea);

      // ตรวจสอบว่าพบต้นทางและปลายทางในลำดับเส้นทาง
      if (startIndex === -1 || endIndex === -1) {
        return [startArea, endArea].filter(Boolean);
      }

      // รองรับทั้งเส้นทางที่เรียงจากต้นทางไปปลายทาง
      // และเส้นทางที่เรียงย้อนกลับ
      const firstIndex = Math.min(startIndex, endIndex);
      const lastIndex = Math.max(startIndex, endIndex);

      const routeSegment = allAreas.slice(
        firstIndex,
        lastIndex + 1
      );

      // ให้ลำดับเริ่มจากต้นทางจริงเสมอ
      if (startIndex > endIndex) {
        routeSegment.reverse();
      }

      return routeSegment;
    }


    const trips = [];

    // โหลดรอบประจำ
    for (let i = 1; i < regularData.length; i++) {
      const row = regularData[i];

      if (
        Number(row[1]) !== weekday ||
        String(row[11]).trim() !== 'เปิดใช้งาน'
      ) {
        continue;
      }

      const tripId = String(row[0]).trim();

            if (
        isEmergencyTripCancelled_(
          'regular',
          tripId,
          dateString
        )
      ) {
        continue;
      }

      const vehicleOptions = getVehicleOptions(
        tripId,
        row[9],
        row[10],
        row[7],
        row[8]
      );

      trips.push({
        id: tripId,
        name: String(row[3]).trim(),
        direction: String(row[4]).trim(),
        start: String(row[5]).trim(),
        destination: String(row[6]).trim(),

          routeAreas: getRouteAreas(
            String(row[4]).trim(),
            String(row[5]).trim(),
            String(row[6]).trim()
          ),

        vehicleOptions: vehicleOptions,
        vehicleId: vehicleOptions.length
          ? vehicleOptions[0].vehicleId
          : '',
        driverName: vehicleOptions.length
          ? vehicleOptions[0].driverName
          : '',
        driverPhone: vehicleOptions.length
          ? vehicleOptions[0].driverPhone
          : '',
        departure: vehicleOptions.length
          ? vehicleOptions[0].departure
          : formatTime(row[7]),
        arrival: vehicleOptions.length
          ? vehicleOptions[0].arrival
          : formatTime(row[8]),
        type: 'regular'
      });
    }

    // โหลดรอบพิเศษ
    for (let i = 1; i < specialData.length; i++) {
      const row = specialData[i];

      if (
        formatDate(row[1]) !== dateString ||
        String(row[10]).trim() !== 'เปิดใช้งาน'
      ) {
        continue;
      }

      const tripId = String(row[0]).trim();

            if (
        isEmergencyTripCancelled_(
          'special',
          tripId,
          dateString
        )
      ) {
        continue;
      }

      const vehicleOptions = getVehicleOptions(
        tripId,
        row[8],
        row[9],
        row[6],
        row[7]
      );

      trips.push({
        id: tripId,
        name: String(row[2]).trim(),
        direction: String(row[3]).trim(),
        start: String(row[4]).trim(),
        destination: String(row[5]).trim(),

        routeAreas: getRouteAreas(
          String(row[3]).trim(),
          String(row[4]).trim(),
          String(row[5]).trim()
        ),

        vehicleOptions: vehicleOptions,
        vehicleId: vehicleOptions.length
          ? vehicleOptions[0].vehicleId
          : '',
        driverName: vehicleOptions.length
          ? vehicleOptions[0].driverName
          : '',
        driverPhone: vehicleOptions.length
          ? vehicleOptions[0].driverPhone
          : '',
        departure: vehicleOptions.length
          ? vehicleOptions[0].departure
          : formatTime(row[6]),
        arrival: vehicleOptions.length
          ? vehicleOptions[0].arrival
          : formatTime(row[7]),
        type: 'special'
      });
    }

    // ตรวจสอบรหัสรอบซ้ำ
    const ids = trips.map(trip => trip.id);

    if (new Set(ids).size !== ids.length) {
      throw new Error(
        'พบรหัสรอบซ้ำ กรุณาตรวจสอบชีตรอบเดินรถและรอบพิเศษ'
      );
    }

    return {
      success: true,
      trips: trips
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ตรวจสอบรอบที่ยังไม่ได้กำหนดรถหรือคนขับ
function getUnassignedTripWarnings(token) {
  try {
    // ตรวจสอบสิทธิ์ดูการแจ้งเตือนการมอบหมายรถ
    const session = requireAdminPermission_(
      token,
      'assignment.view'
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const tripSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');

    if (!tripSheet || !specialSheet || !assignmentSheet) {
      throw new Error('ไม่พบชีตข้อมูลรอบรถที่จำเป็น');
    }

    const warnings = [];

    const assignmentRows = assignmentSheet.getDataRange().getValues();
    const regularRows = tripSheet.getDataRange().getValues();
    const specialRows = specialSheet.getDataRange().getValues();

    const todayString = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const todayParts = todayString.split('-').map(Number);

    const today = Date.UTC(
      todayParts[0],
      todayParts[1] - 1,
      todayParts[2]
    );

    function formatDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value,
          timezone,
          'yyyy-MM-dd'
        );
      }

      const text = String(value || '').trim();

      if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
        return text;
      }

      return '';
    }

    function isFutureOrToday(dateString) {
      const parts = dateString.split('-').map(Number);

      if (
        parts.length !== 3 ||
        parts.some(isNaN)
      ) {
        return false;
      }

      const dateValue = Date.UTC(
        parts[0],
        parts[1] - 1,
        parts[2]
      );

      return dateValue >= today;
    }

    // ดึงรายการมอบหมายที่ยังเปิดใช้งานทั้งหมด
    // ของวันที่และรอบที่ระบุ ไม่ใช้ find() เพราะอาจมีหลายคัน
    function findAssignments(date, tripId) {
      return assignmentRows
        .slice(1)
        .filter(row =>
          formatDate(row[1]) === date &&
          String(row[2] || '').trim() === tripId &&
          String(row[8] || '').trim() === 'เปิดใช้งาน'
        );
    }

    function addWarning(
      date,
      tripId,
      tripName,
      vehicleId,
      driverName
    ) {
      const missingVehicle = !vehicleId;
      const missingDriver = !driverName;

      if (!missingVehicle && !missingDriver) {
        return;
      }

      warnings.push({
        date: date,
        tripId: tripId,
        tripName: tripName,
        vehicleId: vehicleId || '',
        driverName: driverName || '',
        message: missingVehicle && missingDriver
          ? 'ยังไม่ได้กำหนดรถและคนขับ'
          : missingVehicle
            ? 'ยังไม่ได้กำหนดรถ'
            : 'ยังไม่ได้กำหนดคนขับ'
      });
    }

    function checkWarning(
      date,
      tripId,
      tripName,
      defaultVehicle,
      defaultDriver
    ) {
      const assignments = findAssignments(date, tripId);

      if (assignments.length > 0) {
        // ถ้ามีการมอบหมายหลายคัน ให้ตรวจทีละคัน
        assignments.forEach(row => {
          const vehicleId = String(row[4] || '').trim();
          const driverName = String(row[5] || '').trim();

          addWarning(
            date,
            tripId,
            tripName,
            vehicleId,
            driverName
          );
        });

        return;
      }

      // ถ้ายังไม่มีรายการมอบหมายรถเลย
      // ให้ตรวจข้อมูลรถและคนขับที่ตั้งไว้ในรอบต้นทาง
      addWarning(
        date,
        tripId,
        tripName,
        String(defaultVehicle || '').trim(),
        String(defaultDriver || '').trim()
      );
    }

    // ==================================
    // ตรวจรอบประจำล่วงหน้า 30 วัน
    // ==================================

    for (let i = 1; i < regularRows.length; i++) {
      const row = regularRows[i];

      if (String(row[11] || '').trim() !== 'เปิดใช้งาน') {
        continue;
      }

      const tripId = String(row[0] || '').trim();

      if (!tripId) continue;

      for (let d = 0; d < 30; d++) {
        const dateValue = new Date(
          today + d * 86400000
        );

        const weekday = dateValue.getUTCDay();

        if (weekday !== Number(row[1])) {
          continue;
        }

        const dateString =
          dateValue.getUTCFullYear() + '-' +
          String(dateValue.getUTCMonth() + 1).padStart(2, '0') + '-' +
          String(dateValue.getUTCDate()).padStart(2, '0');

        checkWarning(
          dateString,
          tripId,
          String(row[3] || '').trim(),
          row[9],
          row[10]
        );
      }
    }

    // ==================================
    // ตรวจรอบพิเศษตั้งแต่วันนี้เป็นต้นไป
    // ==================================

    for (let i = 1; i < specialRows.length; i++) {
      const row = specialRows[i];

      if (String(row[10] || '').trim() !== 'เปิดใช้งาน') {
        continue;
      }

      const tripId = String(row[0] || '').trim();
      const dateString = formatDate(row[1]);

      if (!tripId || !dateString) continue;

      if (!isFutureOrToday(dateString)) {
        continue;
      }

      checkWarning(
        dateString,
        tripId,
        String(row[2] || '').trim(),
        row[8],
        row[9]
      );
    }

    return {
      success: true,
      warnings: warnings,
      count: warnings.length
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}
// บันทึกหรือปรับปรุงการแจ้งเตือนเมื่อผู้โดยสารเกินความจุรถ
function upsertOverCapacityAlert_(
  sheet,
  travelDate,
  tripId,
  tripName,
  totalPassengers,
  capacity
) {
  const alertId =
    'OVER_CAPACITY|' + travelDate + '|' + tripId;

  const detail =
    'จำนวนผู้โดยสาร ' + totalPassengers +
    ' คน เกินความจุรถ ' + capacity + ' ที่นั่ง';

  const lastRow = sheet.getLastRow();
  let targetRow = 0;
  let currentStatus = 'รอดำเนินการ';

  if (lastRow >= 2) {
    const ids = sheet.getRange(
      2, 1, lastRow - 1, 1
    ).getValues();

    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === alertId) {
        targetRow = i + 2;

        currentStatus = String(
          sheet.getRange(targetRow, 9).getValue() ||
          'รอดำเนินการ'
        ).trim();

        break;
      }
    }
  }

  const alertData = [[
    alertId,
    travelDate,
    tripId,
    tripName,
    'เกินความจุรถ',
    detail,
    totalPassengers,
    capacity,
    currentStatus
  ]];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 9)
      .setValues(alertData);
  } else {
    sheet.appendRow(alertData[0]);
  }
}
function getAdminAlerts(token) {
  try {
    // ตรวจสอบสิทธิ์ดูการแจ้งเตือน
    const session = requireAdminPermission_(
      token,
      'alerts.view'
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('การแจ้งเตือน');

    if (!sheet) {
      throw new Error('ไม่พบชีตการแจ้งเตือน');
    }

    const lastRow = sheet.getLastRow();
    const timezone = 'Asia/Vientiane';

    let alerts = [];

    if (lastRow >= 2) {
      const values = sheet
        .getRange(2, 1, lastRow - 1, 9)
        .getValues();

      alerts = values.map(function(row) {

        let date = '';

        if (row[1] instanceof Date) {
          date = Utilities.formatDate(
            row[1],
            timezone,
            'dd/MM/yyyy'
          );
        } else if (row[1]) {
          const dateText = String(row[1]).trim();

          const match = dateText.match(
            /^(\d{4})-(\d{2})-(\d{2})$/
          );

          date = match
            ? match[3] + '/' + match[2] + '/' + match[1]
            : dateText;
        }

        return {
          id: String(row[0] || ''),
          date: date,
          tripId: String(row[2] || ''),
          tripName: String(row[3] || ''),
          type: String(row[4] || ''),
          detail: String(row[5] || ''),
          totalPassengers: Number(row[6]) || 0,
          capacity: Number(row[7]) || 0,
          status: String(row[8] || '')
        };
      });
    }

    return {
      success: true,
      count: alerts.length,
      alerts: alerts
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

// ==========================================
// DRIVER SYSTEM : ระบบคนขับรถ
// ==========================================

// เข้าสู่ระบบคนขับ

function loginDriver(data) {
  try {
    const username = String(data.username || '').trim().toLowerCase();
    const password = String(data.password || '');

    if (!username || !password) {
      throw new Error('กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ระบบตรวจสอบรหัสผ่านยังไม่พร้อม');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีคนขับ');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('ยังไม่มีบัญชีคนขับในระบบ');
    }

    const rows = sheet.getRange(
      2, 1, sheet.getLastRow() - 1, 8
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[0]).trim().toLowerCase() === username
    );

    if (index === -1) {
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }

    const row = rows[index];

    if (String(row[5]).trim() !== 'เปิดใช้งาน') {
      throw new Error('บัญชีคนขับนี้ถูกปิดใช้งาน');
    }

    const enteredHash = hashAdminPassword_(
      password,
      String(row[2]),
      pepper
    );

    if (String(row[1]) !== enteredHash) {
      throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
    }

    const token =
      Utilities.getUuid().replace(/-/g, '') +
      Utilities.getUuid().replace(/-/g, '');

    const session = {
      username: String(row[0]),
      driverName: String(row[3]),
      vehicleId: String(row[4]),
      role: 'DRIVER'
    };

    CacheService.getScriptCache().put(
      'DRIVER_SESSION_' + token,
      JSON.stringify(session),
      21600
    );

    sheet.getRange(index + 2, 8).setValue(new Date());

    return {
      success: true,
      token: token,
      driverName: session.driverName,
      vehicleId: session.vehicleId,
      message: 'เข้าสู่ระบบสำเร็จ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ตรวจสอบเซสชันคนขับ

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



// ดึงข้อมูลรอบรถและผู้โดยสารทั้งหมดของบริษัท

function getDriverDashboardData(token) {
  try {
    const session = checkDriverSession(token);

    if (!session.success) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับก่อน');
    }

    updateCompletedDriverAssignments_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const tripSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (
      !bookingSheet ||
      !tripSheet ||
      !specialSheet ||
      !assignmentSheet ||
      !vehicleSheet
    ) {
      throw new Error('ไม่พบชีตข้อมูลที่จำเป็น');
    }

    function formatDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value,
          timezone,
          'yyyy-MM-dd'
        );
      }

      const text = String(value || '').trim();

      return /^\d{4}-\d{2}-\d{2}$/.test(text)
        ? text
        : '';
    }

    function formatTime(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value,
          timezone,
          'HH:mm'
        );
      }

      return String(value || '').trim();
    }

    // อ่านข้อมูลจากชีต
    const regularRows = tripSheet.getDataRange().getValues();
    const specialRows = specialSheet.getDataRange().getValues();
    const assignmentRows = assignmentSheet.getDataRange().getValues();
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    // อ่านครบ 15 คอลัมน์ เพื่อให้ได้รหัสรถและชื่อทีมของผู้จอง
    const bookings = bookingSheet.getLastRow() >= 2
      ? bookingSheet.getRange(
          2,
          1,
          bookingSheet.getLastRow() - 1,
          15
        ).getValues()
      : [];

    // ==================================
    // 1. สร้างข้อมูลรอบรถต้นทาง
    // ==================================

    const tripMap = {};

    regularRows.slice(1).forEach(row => {
      const tripId = String(row[0] || '').trim();

      if (!tripId) return;

      tripMap[tripId] = {
        type: 'regular',
        name: String(row[3] || ''),
        direction: String(row[4] || ''),
        start: String(row[5] || ''),
        destination: String(row[6] || ''),
        departure: formatTime(row[7]),
        arrival: formatTime(row[8]),
        vehicleId: String(row[9] || '').trim(),
        driverName: String(row[10] || '').trim()
      };
    });

    specialRows.slice(1).forEach(row => {
      const tripId = String(row[0] || '').trim();

      if (!tripId) return;

      tripMap[tripId] = {
        type: 'special',
        name: String(row[2] || ''),
        direction: String(row[3] || ''),
        start: String(row[4] || ''),
        destination: String(row[5] || ''),
        departure: formatTime(row[6]),
        arrival: formatTime(row[7]),
        vehicleId: String(row[8] || '').trim(),
        driverName: String(row[9] || '').trim()
      };
    });

    // ==================================
    // 2. สร้างข้อมูลรถ
    // ==================================

    const vehicleMap = {};

    vehicleRows.slice(1).forEach(row => {
      const vehicleId = String(row[0] || '').trim();

      if (!vehicleId) return;

      vehicleMap[vehicleId] = {
        plate: String(row[1] || ''),
        driver: String(row[2] || ''),
        capacity: Number(row[3]) || 0
      };
    });

    // ==================================
    // 3. สร้างกลุ่มรอบจากการมอบหมายรถ
    //    ใช้ วันที่ + รหัสรอบ + รหัสรถ
    // ==================================

    const tripGroups = {};
    const groupsByTrip = {};

    const myDriverName = String(
      session.driverName || ''
    ).trim();

    assignmentRows.slice(1).forEach(row => {
      if (String(row[8] || '').trim() !== 'เปิดใช้งาน') {
        return;
      }

      const date = formatDate(row[1]);
      const tripId = String(row[2] || '').trim();
      const vehicleId = String(row[4] || '').trim();
      const driverName = String(row[5] || '').trim();

      if (!date || !tripId || !vehicleId) return;

      // แสดงเฉพาะงานที่มอบหมายให้คนขับที่เข้าสู่ระบบ
      if (driverName !== myDriverName) return;

      // แยกรถแต่ละคันออกจากกัน
      const key = date + '|' + tripId + '|' + vehicleId;

      // ป้องกันรายการมอบหมายซ้ำของรถคันเดิมในรอบเดียวกัน
      if (tripGroups[key]) return;

      const base = tripMap[tripId] || {};
      const vehicle = vehicleMap[vehicleId] || {};

      const group = {
        date: date,
        tripId: tripId,
        type: base.type || '',
        typeName: base.type === 'regular'
          ? 'รอบประจำ'
          : 'รอบพิเศษ',
        tripName: String(row[3] || base.name || ''),
        direction: base.direction || '',
        start: base.start || '',
        destination: base.destination || '',
        departure: formatTime(row[6]) || base.departure || '',
        arrival: formatTime(row[7]) || base.arrival || '',
        vehicleId: vehicleId,
        plate: vehicle.plate || '',
        driverName: driverName || vehicle.driver || '',
        capacity: vehicle.capacity || 0,
        passengerCount: 0,
        passengers: []
      };

      tripGroups[key] = group;

      const tripKey = date + '|' + tripId;

      if (!groupsByTrip[tripKey]) {
        groupsByTrip[tripKey] = [];
      }

      groupsByTrip[tripKey].push(group);
    });

    // ==================================
    // 4. นำผู้โดยสารเข้ากลุ่มรถที่เลือก
    // ==================================

    bookings.forEach(row => {
      if (String(row[11] || '').trim() === 'ยกเลิก') {
        return;
      }

      const date = formatDate(row[5]);
      const tripId = String(row[6] || '').trim();
      const bookingVehicleId = String(row[13] || '').trim();

      if (!date || !tripId) return;

      const tripKey = date + '|' + tripId;
      const matchingGroups = groupsByTrip[tripKey] || [];

      if (!matchingGroups.length) return;

      let group = null;

      if (bookingVehicleId) {
        // จับคู่กับรถที่ผู้จองเลือกโดยตรง
        group = matchingGroups.find(item =>
          item.vehicleId === bookingVehicleId
        );
      } else if (matchingGroups.length === 1) {
        // รองรับข้อมูลจองเก่าที่ไม่มีรหัสรถ
        // ใช้ได้เฉพาะกรณีที่วันและรอบนั้นมีรถที่ได้รับมอบหมายเพียงคันเดียว
        group = matchingGroups[0];
      }

      // หากไม่มีรถตรงกัน หรือมีหลายคันแต่ข้อมูลจองเก่าไม่มีรหัสรถ
      // จะไม่เอาผู้โดยสารไปใส่ผิดคัน
      if (!group) return;

      const count = Number(row[10]) || 0;

      group.passengerCount += count;

      group.passengers.push({
        bookingId: String(row[1] || ''),
        bookingType: String(row[2] || ''),
        fullName: String(row[3] || ''),
        team: String(row[14] || ''),
        phone: String(row[4] || ''),
        pickup: String(row[8] || ''),
        dropoff: String(row[9] || ''),
        passengerCount: count,
        status: String(row[11] || ''),
        note: String(row[12] || ''),
        creatorUsername: String(row[13] || ''),
        isOwner: !!(driver && driver.success &&
        isDriverTripOwner_(row, 'regular', driver))
      });
    });

    // ==================================
    // 5. เรียงลำดับรอบรถ
    // ==================================

    const trips = Object.values(tripGroups).sort((a, b) => {
      const dateCompare = a.date.localeCompare(b.date);

      if (dateCompare !== 0) return dateCompare;

      return a.departure.localeCompare(b.departure);
    });

    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const todayTrips = trips.filter(
      trip => trip.date === today
    );

    const todayPassengers = todayTrips.reduce(
      (sum, trip) => sum + trip.passengerCount,
      0
    );

    return {
      success: true,
      driverName: session.driverName,
      vehicleId: session.vehicleId,

      totalTrips: trips.length,
      totalPassengers: trips.reduce(
        (sum, trip) => sum + trip.passengerCount,
        0
      ),

      todayTrips: todayTrips,
      todayPassengers: todayPassengers,
      totalAssignedTrips: trips.length,

      trips: trips
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}



// ออกจากระบบคนขับ
function logoutDriver(token) {
  if (!token || typeof token !== 'string') {
    return { success: false };
  }

  CacheService.getScriptCache().remove(
    'DRIVER_SESSION_' + token
  );

  return { success: true };
}

// ==========================================
// สร้างบัญชีคนขับโดยผู้ดูแลระบบ
// ==========================================

function createDriverAccount(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์เพิ่มและแก้ไขบัญชีคนขับ
    const admin = requireAdminPermission_(
      token,
      'driver.manage'
    );

    const username = String(data.username || '').trim();
    const password = String(data.password || '');
    const driverName = String(data.driverName || '').trim();
    const vehicleId = String(data.vehicleId || '').trim();
    const phone = String(data.phone || '').trim();

    if (!username || !password || !driverName || !vehicleId || !phone) {
      throw new Error('กรุณากรอกข้อมูลให้ครบทุกช่อง');
    }

    const phoneDigits = phone.replace(/\D/g, '');

    if (phoneDigits.length < 7 || phoneDigits.length > 15) {
      throw new Error('กรุณาตรวจสอบเบอร์โทรศัพท์ ต้องมีตัวเลข 7-15 หลัก');
    }

    if (!/^[a-zA-Z0-9_]{4,30}$/.test(username)) {
      throw new Error('ชื่อผู้ใช้ต้องมี 4-30 ตัว ใช้ภาษาอังกฤษ ตัวเลข หรือ _');
    }

    if (password.length < 12 || password.length > 128) {
      throw new Error('รหัสผ่านต้องมีความยาว 12-128 ตัวอักษร');
    }

    if (driverName.length > 100) {
      throw new Error('ชื่อคนขับยาวเกินกำหนด');
    }

    const props = PropertiesService.getScriptProperties();
    const pepper = props.getProperty('ADMIN_PASSWORD_PEPPER');

    if (!pepper) {
      throw new Error('ระบบรหัสผ่านยังไม่พร้อม กรุณาตรวจสอบบัญชีผู้ดูแล');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const accountSheet = ss.getSheetByName('บัญชีคนขับ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (!accountSheet || !vehicleSheet) {
      throw new Error('ไม่พบชีตบัญชีคนขับหรือข้อมูลรถ');
    }

    // ตรวจสอบชื่อผู้ใช้ซ้ำ
    const accounts = accountSheet.getDataRange().getValues();

    const duplicate = accounts.slice(1).some(row =>
      String(row[0]).trim().toLowerCase() === username.toLowerCase()
    );

    if (duplicate) {
      throw new Error('ชื่อผู้ใช้นี้มีอยู่ในระบบแล้ว');
    }

    // ตรวจสอบรหัสรถ
    const vehicles = vehicleSheet.getDataRange().getValues();

    const vehicle = vehicles.slice(1).find(row =>
      String(row[0]).trim() === vehicleId &&
      String(row[4]).trim() === 'เปิดใช้งาน'
    );

    if (!vehicle) {
      throw new Error('ไม่พบรถที่เปิดใช้งาน กรุณาตรวจสอบรหัสรถ');
    }

    // สร้าง Salt และ Hash
    const salt = Utilities.getUuid() + Utilities.getUuid();

    const passwordHash = hashAdminPassword_(
      password,
      salt,
      pepper
    );

    // บันทึกบัญชีคนขับ
    accountSheet.appendRow([
     username,
     passwordHash,
    salt,
    driverName,
    vehicleId,
    'เปิดใช้งาน',
    new Date(),
    '',
    phone
  ]);
    return {
      success: true,
      message: 'สร้างบัญชีคนขับสำเร็จ',
      username: username,
      driverName: driverName,
      vehicleId: vehicleId
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ==========================================
// ดึงข้อมูลบัญชีคนขับและรถ สำหรับผู้ดูแล
// ==========================================

function getDriverManagementData(token) {
  try {
    // ตรวจสอบสิทธิ์ดูข้อมูลคนขับ
    const admin = requireAdminPermission_(
      token,
      'driver.view'
    );
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const accountSheet = ss.getSheetByName('บัญชีคนขับ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (!accountSheet || !vehicleSheet) {
      throw new Error('ไม่พบชีตบัญชีคนขับหรือข้อมูลรถ');
    }

    const accountRows = accountSheet.getDataRange().getValues();
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const accounts = accountRows.slice(1)
      .filter(row => row[0])
      .map(row => ({
       username: String(row[0]),
      driverName: String(row[3]),
      vehicleId: String(row[4]),
      status: String(row[5]),
      phone: String(row[8] || '')
    }));

    const vehicles = vehicleRows.slice(1)
      .filter(row =>
        row[0] &&
        String(row[4]).trim() === 'เปิดใช้งาน'
      )
      .map(row => ({
        vehicleId: String(row[0]),
        plate: String(row[1])
      }));

    return {
      success: true,
      accounts: accounts,
      vehicles: vehicles
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

// ==========================================
// แก้ไขเบอร์โทรศัพท์คนขับ
// ==========================================
function updateDriverPhone(token, username, phone) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์แอดมิน
    // ตรวจสอบสิทธิ์แก้ไขข้อมูลคนขับ
    const admin = requireAdminPermission_(
      token,
      'driver.manage'
    );

    username = String(username || '').trim();
    phone = String(phone || '').trim();

    if (!username) {
      throw new Error('ไม่พบชื่อผู้ใช้ของบัญชีคนขับ');
    }

    if (!phone) {
      throw new Error('กรุณากรอกเบอร์โทรศัพท์');
    }

    const phoneDigits = phone.replace(/\D/g, '');

    if (phoneDigits.length < 7 || phoneDigits.length > 15) {
      throw new Error('กรุณาตรวจสอบเบอร์โทรศัพท์ ต้องมีตัวเลข 7-15 หลัก');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีคนขับ');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีคนขับ');
    }

    if (sheet.getLastRow() < 2) {
      throw new Error('ยังไม่มีบัญชีคนขับในระบบ');
    }

    const accounts = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues();

    const matchedRows = [];

    accounts.forEach((row, index) => {
      if (String(row[0] || '').trim() === username) {
        matchedRows.push(index + 2);
      }
    });

    if (matchedRows.length === 0) {
      throw new Error('ไม่พบบัญชีคนขับที่ต้องการแก้ไข');
    }

    if (matchedRows.length > 1) {
      throw new Error('พบชื่อผู้ใช้ซ้ำ กรุณาตรวจสอบข้อมูลบัญชี');
    }

    // บันทึกเฉพาะคอลัมน์ I (เบอร์โทรศัพท์)
    sheet.getRange(matchedRows[0], 9).setValue(phone);

    return {
      success: true,
      message: 'แก้ไขเบอร์โทรศัพท์เรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    lock.releaseLock();
  }
}


function deleteDriverAccount(token, username) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์ลบบัญชีคนขับ
    const admin = requireAdminPermission_(
      token,
      'driver.delete'
    );

    username = String(username || '').trim();

    if (!username) {
      throw new Error('ไม่พบชื่อผู้ใช้ของบัญชีคนขับ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('บัญชีคนขับ');

    if (!sheet) {
      throw new Error('ไม่พบชีตบัญชีคนขับ');
    }

    if (sheet.getLastRow() < 2) {
      throw new Error('ยังไม่มีบัญชีคนขับในระบบ');
    }

    // ค้นหาบัญชีจากคอลัมน์ A
    const accounts = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues();

    const matchedRows = [];

    accounts.forEach((row, index) => {
      if (
        String(row[0] || '').trim().toLowerCase() ===
        username.toLowerCase()
      ) {
        matchedRows.push(index + 2);
      }
    });

    if (matchedRows.length === 0) {
      throw new Error('ไม่พบบัญชีคนขับที่ต้องการลบ');
    }

    if (matchedRows.length > 1) {
      throw new Error('พบชื่อผู้ใช้ซ้ำ กรุณาตรวจสอบข้อมูลบัญชี');
    }

    // ลบเฉพาะแถวบัญชีคนขับ
    sheet.deleteRow(matchedRows[0]);

    return {
      success: true,
      message: 'ลบบัญชีคนขับเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// คืนค่า URL ของ Web App
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}


// ==========================================
// จัดการข้อมูลรถ
// ==========================================

// โหลดรายการรถทั้งหมด
function getVehicleManagementData(token) {
  try {
    // ตรวจสอบสิทธิ์ดูข้อมูลรถ
    const admin = requireAdminPermission_(
      token,
      'vehicle.view'
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ข้อมูลรถ');

    if (!sheet) {
      throw new Error('ไม่พบชีตข้อมูลรถ');
    }

    const rows = sheet.getDataRange().getValues();

    const vehicles = rows.slice(1)
      .filter(row => row[0])
      .map(row => ({
      vehicleId: String(row[0]),
      plate: String(row[1]),
      seats: Number(row[3])
    }));

    return {
      success: true,
      vehicles: vehicles
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// เพิ่มรถใหม่
function createVehicle(token, data) {
  try {
    // ตรวจสอบสิทธิ์เพิ่มและแก้ไขข้อมูลรถ
    const admin = requireAdminPermission_(
      token,
      'vehicle.manage'
    );

    if (!data) {
      throw new Error('ไม่พบข้อมูลรถ');
    }

    const vehicleId = String(data.vehicleId || '').trim();
    const plate = String(data.plate || '').trim();
    const seats = Number(data.seats);

    if (!vehicleId || !plate) {
      throw new Error('กรุณากรอกรหัสรถและทะเบียนรถให้ครบ');
    }

    if (!Number.isInteger(seats) || seats < 1) {
      throw new Error('จำนวนที่นั่งต้องเป็นจำนวนเต็มตั้งแต่ 1 ขึ้นไป');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ข้อมูลรถ');

    if (!sheet) {
      throw new Error('ไม่พบชีตข้อมูลรถ');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      const rows = sheet.getDataRange().getValues();

      const duplicateId = rows.slice(1).some(row =>
        String(row[0]).trim().toLowerCase() === vehicleId.toLowerCase()
      );

      if (duplicateId) {
        throw new Error('รหัสรถนี้มีอยู่ในระบบแล้ว');
      }

      const duplicatePlate = rows.slice(1).some(row =>
        String(row[1]).trim().toLowerCase() === plate.toLowerCase()
      );

      if (duplicatePlate) {
        throw new Error('ทะเบียนรถนี้มีอยู่ในระบบแล้ว');
      }

      sheet.appendRow([
        vehicleId,
        plate,
        '',
        seats,
        'เปิดใช้งาน'
      ]);

    } finally {
      lock.releaseLock();
    }

    return {
      success: true,
      message: 'เพิ่มข้อมูลรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


function deleteVehicle(token, vehicleId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์ลบข้อมูลรถ
    const admin = requireAdminPermission_(
      token,
      'vehicle.delete'
    );

    vehicleId = String(vehicleId || '').trim();

    if (!vehicleId) {
      throw new Error('ไม่พบรหัสรถที่ต้องการลบ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ข้อมูลรถ');

    if (!sheet) {
      throw new Error('ไม่พบชีตข้อมูลรถ');
    }

    if (sheet.getLastRow() < 2) {
      throw new Error('ยังไม่มีข้อมูลรถในระบบ');
    }

    // ค้นหารถจากคอลัมน์ A (รหัสรถ)
    const vehicles = sheet
      .getRange(2, 1, sheet.getLastRow() - 1, 1)
      .getValues();

    const matchedRows = [];

    vehicles.forEach((row, index) => {
      if (
        String(row[0] || '').trim().toLowerCase() ===
        vehicleId.toLowerCase()
      ) {
        matchedRows.push(index + 2);
      }
    });

    if (matchedRows.length === 0) {
      throw new Error('ไม่พบข้อมูลรถที่ต้องการลบ');
    }

    if (matchedRows.length > 1) {
      throw new Error('พบรหัสรถซ้ำ กรุณาตรวจสอบข้อมูล');
    }

    // ลบเฉพาะแถวข้อมูลรถ
    sheet.deleteRow(matchedRows[0]);

    return {
      success: true,
      message: 'ลบข้อมูลรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



function archiveBookingRows_(rows) {
  if (!rows || rows.length === 0) {
    return {
      newlyArchived: 0,
      verified: 0
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const archiveSheet = ss.getSheetByName('ประวัติการจอง');
  const timezone = 'Asia/Vientiane';

  if (!archiveSheet) {
    throw new Error('ไม่พบชีตประวัติการจอง');
  }

  if (archiveSheet.getLastColumn() < 14) {
    throw new Error('ชีตประวัติการจองต้องมีข้อมูลอย่างน้อย 14 คอลัมน์');
  }

  // เปรียบเทียบค่าให้รองรับวันที่และค่าว่าง
  function normalizeValue(value) {
    if (value instanceof Date && !isNaN(value.getTime())) {
      return 'DATE:' + Utilities.formatDate(
        value,
        timezone,
        "yyyy-MM-dd'T'HH:mm:ss.SSS"
      );
    }

    if (value === null || value === '') {
      return '';
    }

    return typeof value + ':' + String(value);
  }

  // เปรียบเทียบข้อมูลต้นฉบับกับข้อมูลสำรอง
  // A:N ต้องตรงกัน และทีมใน O ของต้นฉบับต้องตรงกับ P ของประวัติ
  function rowsMatch(originalRow, archivedRow) {
    if (!originalRow || !archivedRow) {
      return false;
    }

    if (originalRow.length !== 14 && originalRow.length !== 15) {
      return false;
    }

    if (archivedRow.length < 16) {
      return false;
    }

    for (let i = 0; i < 14; i++) {
      if (
        normalizeValue(originalRow[i]) !==
        normalizeValue(archivedRow[i])
      ) {
        return false;
      }
    }

    const originalTeam = originalRow.length >= 15
      ? originalRow[14]
      : '';

    const archivedTeam = archivedRow[15];

    return normalizeValue(originalTeam) ===
      normalizeValue(archivedTeam);
  }

  // อ่านข้อมูลประวัติ A:P
  // คอลัมน์ O เป็นวันที่สำรอง จึงต้องไม่เขียนทับ
  const existingRows = archiveSheet.getLastRow() >= 2
    ? archiveSheet.getRange(
        2, 1, archiveSheet.getLastRow() - 1, 16
      ).getValues()
    : [];

  const existingMap = new Map();

  existingRows.forEach(row => {
    const id = String(row[1] || '').trim();

    if (id) {
      if (!existingMap.has(id)) {
        existingMap.set(id, []);
      }

      existingMap.get(id).push(row);
    }
  });

  const newRows = [];
  const candidateMap = new Map();

  // ตรวจสอบข้อมูลก่อนสำรอง
  rows.forEach(row => {
    if (!row || (row.length !== 14 && row.length !== 15)) {
      throw new Error('ข้อมูลการจองต้องมี 14 หรือ 15 คอลัมน์');
    }

    const bookingId = String(row[1] || '').trim();

    if (!bookingId) {
      throw new Error('พบรายการที่ไม่มีรหัสการจอง');
    }

    // ป้องกันรหัสซ้ำในชุดข้อมูลที่กำลังสำรอง
    if (candidateMap.has(bookingId)) {
      if (!rowsMatch(candidateMap.get(bookingId), [
        ...row.slice(0, 14),
        '',
        row.length >= 15 ? row[14] : ''
      ])) {
        // ตรวจสอบซ้ำโดยเทียบข้อมูลต้นฉบับกับต้นฉบับ
        const previous = candidateMap.get(bookingId);
        let same = true;

        for (let i = 0; i < 14; i++) {
          if (normalizeValue(previous[i]) !== normalizeValue(row[i])) {
            same = false;
            break;
          }
        }

        const previousTeam = previous.length >= 15 ? previous[14] : '';
        const currentTeam = row.length >= 15 ? row[14] : '';

        if (
          !same ||
          normalizeValue(previousTeam) !== normalizeValue(currentTeam)
        ) {
          throw new Error(
            'พบข้อมูลรหัสการจองซ้ำแต่รายละเอียดไม่ตรงกัน: ' +
            bookingId
          );
        }
      }

      return;
    }

    candidateMap.set(bookingId, row);

    // ถ้ามีรหัสนี้ในประวัติแล้ว ต้องตรวจสอบว่าข้อมูลตรงกัน
    if (existingMap.has(bookingId)) {
      const archivedCopies = existingMap.get(bookingId);

      const hasMatchingRow = archivedCopies.some(
        archivedRow => rowsMatch(row, archivedRow)
      );

      if (!hasMatchingRow) {
        throw new Error(
          'ข้อมูลสำรองเดิมไม่ตรงกับต้นฉบับ: ' + bookingId
        );
      }
    } else {
      newRows.push(row);
    }
  });

  // เขียนข้อมูลใหม่ A:N และ P แยกกัน
  // เพื่อรักษาคอลัมน์ O ซึ่งเป็นวันที่สำรอง
  if (newRows.length > 0) {
    const startRow = archiveSheet.getLastRow() + 1;

    const originalData = newRows.map(row => row.slice(0, 14));

    const teamData = newRows.map(row => [
      row.length >= 15 ? row[14] : ''
    ]);

    archiveSheet.getRange(
      startRow, 1, originalData.length, 14
    ).setValues(originalData);

    archiveSheet.getRange(
      startRow, 16, teamData.length, 1
    ).setValues(teamData);

    SpreadsheetApp.flush();
  }

  // อ่านข้อมูลกลับมาตรวจสอบ A:P
  const verifiedRows = archiveSheet.getLastRow() >= 2
    ? archiveSheet.getRange(
        2, 1, archiveSheet.getLastRow() - 1, 16
      ).getValues()
    : [];

  const verifiedMap = new Map();

  verifiedRows.forEach(row => {
    const id = String(row[1] || '').trim();

    if (id) {
      if (!verifiedMap.has(id)) {
        verifiedMap.set(id, []);
      }

      verifiedMap.get(id).push(row);
    }
  });

  // ต้องตรวจสอบพบข้อมูลสำรองที่ตรงกันทุกแถวก่อนถือว่าสำเร็จ
  candidateMap.forEach((originalRow, bookingId) => {
    const archivedCopies = verifiedMap.get(bookingId) || [];

    const hasMatchingRow = archivedCopies.some(
      archivedRow => rowsMatch(originalRow, archivedRow)
    );

    if (!hasMatchingRow) {
      throw new Error(
        'ตรวจสอบข้อมูลสำรองไม่ผ่าน รหัสการจอง: ' +
        bookingId
      );
    }
  });

  return {
    newlyArchived: newRows.length,
    verified: candidateMap.size
  };
}



function cleanupOldBookings() {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const archiveSheet = ss.getSheetByName('ประวัติการจอง');

    if (!bookingSheet || !archiveSheet) {
      throw new Error('ไม่พบชีตข้อมูลการจองหรือประวัติการจอง');
    }

    if (bookingSheet.getLastRow() < 2) {
      return 'ไม่มีข้อมูลการจองให้ตรวจสอบ';
    }

    const timeZone = 'Asia/Vientiane';

    // ใช้วันที่ปัจจุบันตามเวลาเวียงจันทน์
    const todayText = Utilities.formatDate(
      new Date(),
      timeZone,
      'yyyy-MM-dd'
    );

    const lastRow = bookingSheet.getLastRow();

    const rows = bookingSheet.getRange(
  2, 1, lastRow - 1, 15
).getValues();

    const rowsToArchive = [];
    const sheetRowsToDelete = [];

        // เลือกเฉพาะรายการที่วันเดินทางผ่านไปแล้ว
    // และมีสถานะเดินทางเสร็จสิ้นหรือยกเลิกเท่านั้น
    rows.forEach((row, index) => {
      const travelDate = row[5];
      const bookingStatus = String(row[11] || '').trim();

      if (!(travelDate instanceof Date) ||
          isNaN(travelDate.getTime())) {
        return;
      }

      const travelDateText = Utilities.formatDate(
        travelDate,
        timeZone,
        'yyyy-MM-dd'
      );

      const isEligibleStatus =
        bookingStatus === 'เดินทางเสร็จสิ้น' ||
        bookingStatus === 'ยกเลิก';

      if (travelDateText < todayText && isEligibleStatus) {
        rowsToArchive.push(row);
        sheetRowsToDelete.push(index + 2);
      }
    });

    if (rowsToArchive.length === 0) {
      return 'ยังไม่มีรายการที่พ้นวันที่เดินทาง';
    }

    // สำรองข้อมูลก่อนลบ
    const archiveResult = archiveBookingRows_(rowsToArchive);

    // ต้องตรวจสอบข้อมูลสำรองให้ครบทุกแถวก่อน
    if (
      !archiveResult ||
      archiveResult.verified !== rowsToArchive.length
    ) {
      throw new Error(
        'ตรวจสอบข้อมูลสำรองไม่ครบ จึงยกเลิกการลบต้นฉบับ'
      );
    }

    // ตรวจสอบข้อมูลสำรองและบันทึกวันที่สำรองในคอลัมน์ O
    archiveSheet.getRange(1, 15)
      .setValue('วันที่สำรอง');

    const archiveLastRow = archiveSheet.getLastRow();

    const archivedRows = archiveSheet.getRange(
  2, 1, archiveLastRow - 1, 16
).getValues();

    function normalizeValue(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return 'DATE:' + Utilities.formatDate(
          value,
          timeZone,
          "yyyy-MM-dd'T'HH:mm:ss.SSS"
        );
      }

      if (value === null || value === '') {
        return '';
      }

      return typeof value + ':' + String(value);
    }

    function rowsMatch(a, b) {
  // ตรวจสอบข้อมูลเดิม A:N
  for (let col = 0; col < 14; col++) {
    if (
      normalizeValue(a[col]) !==
      normalizeValue(b[col])
    ) {
      return false;
    }
  }

  // ตรวจสอบทีม: ต้นฉบับคอลัมน์ O เทียบกับประวัติคอลัมน์ P
  const originalTeam = a.length >= 15 ? a[14] : '';
  const archivedTeam = b[15];

  return normalizeValue(originalTeam) ===
    normalizeValue(archivedTeam);
}

    const archiveRowsToTimestamp = [];

    rowsToArchive.forEach(originalRow => {
      const bookingId = String(originalRow[1] || '').trim();

      const index = archivedRows.findIndex(archivedRow =>
        String(archivedRow[1] || '').trim() === bookingId &&
        rowsMatch(originalRow, archivedRow)
      );

      if (index === -1) {
        throw new Error(
          'ไม่พบข้อมูลสำรองที่ตรงกับต้นฉบับ: ' + bookingId
        );
      }

      if (
        !(archivedRows[index][14] instanceof Date) ||
        isNaN(archivedRows[index][14].getTime())
      ) {
        archiveRowsToTimestamp.push(index + 2);
      }
    });

    // บันทึกวันสำรองให้ครบก่อนลบต้นฉบับ
    archiveRowsToTimestamp.forEach(rowNumber => {
      archiveSheet.getRange(rowNumber, 15).setValue(new Date());
    });

    SpreadsheetApp.flush();

    // ลบจากล่างขึ้นบน หลังสำรองและตรวจสอบเรียบร้อยแล้วเท่านั้น
    sheetRowsToDelete.reverse().forEach(rowNumber => {
      bookingSheet.deleteRow(rowNumber);
    });

    SpreadsheetApp.flush();

    // บันทึกประวัติการล้างข้อมูล
    writeBookingCleanupLog_({
      cutoffDate: todayText,
      eligible: rowsToArchive.length,
      backedUp: archiveResult.newlyArchived,
      verified: archiveResult.verified,
      deleted: rowsToArchive.length,
      result: 'สำเร็จ',
      details: 'สำรองและลบรายการที่พ้นวันที่เดินทางแล้วเรียบร้อย'
    });

    return 'สำรองและลบรายการที่พ้นวันที่เดินทางแล้ว จำนวน ' +
      rowsToArchive.length + ' รายการ';

  } catch (error) {

    try {
      writeBookingCleanupLog_({
        result: 'ไม่สำเร็จ',
        details: error.message
      });
    } catch (logError) {
      Logger.log(
        'บันทึกประวัติข้อผิดพลาดไม่สำเร็จ: ' +
        logError.message
      );
    }

    throw new Error('ล้างข้อมูลไม่สำเร็จ: ' + error.message);

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function installBookingCleanupTrigger() {
  // ลบ Trigger เก่าและใหม่ เพื่อป้องกันการทำงานซ้ำ
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {
    const handler = trigger.getHandlerFunction();

    if (
      handler === 'cleanupOldBookings' ||
      handler === 'cleanupOldBookings_'
    ) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // ตั้งให้ตรวจสอบทุกวัน เวลาประมาณ 02:00 น.
 ScriptApp.newTrigger('cleanupOldBookings')
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();

  return 'ตั้งเวลาตรวจสอบข้อมูลเก่าสำเร็จ';
}

function deleteOldBookingsManually(token, travelDate, tripId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // ตรวจสอบสิทธิ์แอดมินหรือคนขับรถ
    const admin = checkAdminIdentity_(token);

    const driver = admin.success
      ? null
      : checkDriverSession(token);

    // แอดมินต้องมีสิทธิ์ลบข้อมูลประวัติการจอง
    if (admin.success) {
      requireAdminPermission_(
        token,
        'bookingArchive.delete'
      );
    } else if (!driver || !driver.success) {
      throw new Error('หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่');
    }

    // ตรวจสอบรูปแบบวันที่
    const dateText = String(travelDate || '').trim();

    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateText)) {
      throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = ss.getSpreadsheetTimeZone();

    const selectedDate = new Date(dateText + 'T12:00:00');

    if (
      isNaN(selectedDate.getTime()) ||
      Utilities.formatDate(selectedDate, timeZone, 'yyyy-MM-dd') !== dateText
    ) {
      throw new Error('วันที่ที่เลือกไม่ถูกต้อง');
    }

    const todayText = Utilities.formatDate(
      new Date(), timeZone, 'yyyy-MM-dd'
    );

    // ห้ามลบข้อมูลของวันนี้หรือวันในอนาคต
    if (dateText >= todayText) {
      throw new Error('ลบได้เฉพาะข้อมูลที่วันเดินทางผ่านไปแล้วอย่างน้อย 1 วัน');
    }

    const selectedTripId = String(tripId || '').trim();

    // คนขับต้องระบุรอบ และต้องเป็นรอบที่ได้รับมอบหมาย
    if (!admin.success) {
      if (!selectedTripId) {
        throw new Error('คนขับต้องเลือกรอบรถที่ตนเองได้รับมอบหมาย');
      }

      const assignmentSheet = ss.getSheetByName('มอบหมายรถ');

      if (!assignmentSheet || assignmentSheet.getLastRow() < 2) {
        throw new Error('ไม่พบข้อมูลการมอบหมายรถ');
      }

      const assignments = assignmentSheet.getRange(
        2, 1, assignmentSheet.getLastRow() - 1, 10
      ).getValues();

      const isAssigned = assignments.some(row => {
        if (!(row[1] instanceof Date)) return false;

        const assignmentDate = Utilities.formatDate(
          row[1], timeZone, 'yyyy-MM-dd'
        );

        return (
          assignmentDate === dateText &&
          String(row[2]).trim() === selectedTripId &&
          String(row[4]).trim() === String(driver.vehicleId).trim() &&
          String(row[5]).trim() === String(driver.driverName).trim() &&
          String(row[8]).trim() === 'เปิดใช้งาน'
        );
      });

      if (!isAssigned) {
        throw new Error('คุณไม่มีสิทธิ์ลบข้อมูลของรอบรถนี้');
      }
    }

    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const archiveSheet = ss.getSheetByName('ประวัติการจอง');

    if (!bookingSheet || !archiveSheet) {
      throw new Error('ไม่พบชีตข้อมูลการจองหรือประวัติการจอง');
    }

    if (bookingSheet.getLastRow() < 2) {
      return {
        success: true,
        count: 0,
        message: 'ไม่มีข้อมูลการจองในวันที่เลือก'
      };
    }

    const rows = bookingSheet.getRange(
  2, 1, bookingSheet.getLastRow() - 1, 15
).getValues();

    const rowsToArchive = [];
    const rowsToDelete = [];

        rows.forEach((row, index) => {
      if (!(row[5] instanceof Date)) return;

      const bookingDate = Utilities.formatDate(
        row[5], timeZone, 'yyyy-MM-dd'
      );

      const bookingStatus = String(row[11] || '').trim();

      const sameDate = bookingDate === dateText;
      const sameTrip = !selectedTripId ||
        String(row[6]).trim() === selectedTripId;

      const isEligibleStatus =
        bookingStatus === 'เดินทางเสร็จสิ้น' ||
        bookingStatus === 'ยกเลิก';

      if (sameDate && sameTrip && isEligibleStatus) {
        rowsToArchive.push(row);
        rowsToDelete.push(index + 2);
      }
    });

    if (rowsToDelete.length === 0) {
      return {
        success: true,
        count: 0,
        message: 'ไม่พบข้อมูลการจองที่ตรงกับเงื่อนไข'
      };
    }

        // สำรองข้อมูลก่อนลบ
    const archiveResult = archiveBookingRows_(rowsToArchive);

    // ต้องตรวจสอบว่าข้อมูลสำรองครบทุกแถวก่อนลบต้นฉบับ
    if (
      !archiveResult ||
      archiveResult.verified !== rowsToArchive.length
    ) {
      throw new Error(
        'ตรวจสอบข้อมูลสำรองไม่ครบ จึงยกเลิกการลบต้นฉบับ'
      );
    }

    // ลบจากล่างขึ้นบน
    rowsToDelete.reverse().forEach(rowNumber => {
      bookingSheet.deleteRow(rowNumber);
    });

    return {
      success: true,
      count: rowsToDelete.length,
      message: 'สำรองและลบข้อมูลเรียบร้อย'
    };

  } catch (error) {
    return {
      success: false,
      count: 0,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}
// ==========================================
// DRIVER ASSIGNMENT : ดึงข้อมูลการมอบหมายรถ
// ==========================================

function getDriverAssignmentData(token) {
  try {
    const session = checkDriverSession(token);

    if (!session.success) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับก่อน');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (!assignmentSheet || !vehicleSheet) {
      throw new Error('ไม่พบชีตข้อมูลการมอบหมายหรือข้อมูลรถ');
    }

    function formatDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      return String(value || '').trim();
    }

    function formatTime(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'HH:mm'
        );
      }

      return String(value || '').trim();
    }

    // วันที่วันนี้ถึงอีก 7 วัน
    const todayText = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    const parts = todayText.split('-').map(Number);

    const today = new Date(Date.UTC(
      parts[0], parts[1] - 1, parts[2]
    ));

    const endDate = new Date(today);
    endDate.setUTCDate(endDate.getUTCDate() + 7);

    function toDateNumber(dateText) {
      const p = dateText.split('-').map(Number);

      if (p.length !== 3 || p.some(isNaN)) {
        return null;
      }

      return Date.UTC(p[0], p[1] - 1, p[2]);
    }

    const startNumber = today.getTime();
    const endNumber = endDate.getTime();

    // ==================================
    // 1. ดึงรถที่เปิดใช้งาน
    // ==================================

    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const vehicles = vehicleRows.slice(1)
      .filter(row =>
        row[0] &&
        String(row[4]).trim() === 'เปิดใช้งาน'
      )
      .map(row => ({
        vehicleId: String(row[0]).trim(),
        plate: String(row[1] || '').trim(),
        capacity: Number(row[3]) || 0
      }));

    // ==================================
    // 2. ดึงรายการมอบหมายรถ
    // ==================================

    const assignmentRows = assignmentSheet.getDataRange().getValues();

    const assignments = assignmentRows.slice(1)
      .map(row => {
        const date = formatDate(row[1]);

        return {
          assignmentId: String(row[0] || '').trim(),
          date: date,
          tripId: String(row[2] || '').trim(),
          tripName: String(row[3] || '').trim(),
          vehicleId: String(row[4] || '').trim(),
          driverName: String(row[5] || '').trim(),
          departure: formatTime(row[6]),
          arrival: formatTime(row[7]),
          status: String(row[8] || '').trim(),
          note: String(row[9] || '').trim()
        };
      })
      .filter(item => {
        const dateNumber = toDateNumber(item.date);

        return (
          item.assignmentId &&
          dateNumber !== null &&
          dateNumber >= startNumber &&
          dateNumber <= endNumber &&
          item.status !== 'ยกเลิก'
        );
      });

    // ==================================
    // 3. แยกรอบที่คนขับรับผิดชอบ
    // ==================================

    const myAssignments = assignments.filter(item =>
  String(item.driverName).trim() ===
  String(session.driverName).trim()
);

    return {
      success: true,
      driverName: session.driverName,
      today: todayText,
      vehicles: vehicles,
      assignments: assignments,
      myAssignments: myAssignments
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}
// ==========================================
// บันทึกการมอบหมายรถโดยคนขับ
// ==========================================

function saveDriverAssignment(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const session = checkDriverSession(token);

    if (!session.success) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับก่อน');
    }

    if (!data) {
      throw new Error('ไม่พบข้อมูลการมอบหมาย');
    }

    const date = String(data.date || '').trim();
    const tripId = String(data.tripId || '').trim();
    const vehicleId = String(data.vehicleId || '').trim();
    const departure = String(data.departure || '').trim();
    const arrival = String(data.arrival || '').trim();
    const note = String(data.note || '').trim();

    if (!date || !tripId || !vehicleId ||
        !departure || !arrival) {
      throw new Error('กรุณากรอกข้อมูลให้ครบทุกช่อง');
    }

    // ตรวจสอบวันที่
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    }

    const parts = date.split('-').map(Number);
    const selectedDate = new Date(
      parts[0], parts[1] - 1, parts[2]
    );

    if (
      selectedDate.getFullYear() !== parts[0] ||
      selectedDate.getMonth() !== parts[1] - 1 ||
      selectedDate.getDate() !== parts[2]
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const todayText = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    const todayParts = todayText.split('-').map(Number);
    const today = new Date(Date.UTC(
      todayParts[0], todayParts[1] - 1, todayParts[2]
    ));

    const selected = new Date(Date.UTC(
      parts[0], parts[1] - 1, parts[2]
    ));

    const dayDifference =
      Math.round((selected.getTime() - today.getTime()) / 86400000);

    if (dayDifference < 0 || dayDifference > 14) {
      throw new Error('เลือกวันที่ได้ตั้งแต่วันนี้ถึง 14 วันข้างหน้าเท่านั้น');
    }

    // ตรวจสอบเวลา
    function timeToMinutes(value) {
      const match = value.match(/^([01]\d|2[0-3]):([0-5]\d)$/);

      if (!match) return null;

      return Number(match[1]) * 60 + Number(match[2]);
    }

    const startMinutes = timeToMinutes(departure);
    const endMinutes = timeToMinutes(arrival);

    if (startMinutes === null || endMinutes === null) {
      throw new Error('รูปแบบเวลาไม่ถูกต้อง กรุณาใช้ HH:mm');
    }

    if (endMinutes <= startMinutes) {
      throw new Error('เวลาถึงต้องอยู่หลังเวลาออกเดินทาง');
    }

    if (note.length > 500) {
      throw new Error('หมายเหตุยาวเกิน 500 ตัวอักษร');
    }

    const tripSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');

    if (!tripSheet || !specialSheet ||
        !vehicleSheet || !assignmentSheet) {
      throw new Error('ไม่พบชีตข้อมูลที่จำเป็น');
    }

    // ตรวจสอบรอบรถ
    const availableResult = getAvailableTrips(date);

    if (!availableResult.success) {
      throw new Error(availableResult.message);
    }

    const trip = availableResult.trips.find(item =>
      item.id === tripId
    );

    if (!trip) {
      throw new Error('ไม่พบรอบรถที่เลือก หรือรอบนี้ไม่ได้เปิดใช้งาน');
    }

    // ตรวจสอบรถ
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const vehicle = vehicleRows.slice(1).find(row =>
      String(row[0]).trim() === vehicleId &&
      String(row[4]).trim() === 'เปิดใช้งาน'
    );

    if (!vehicle) {
      throw new Error('รถคันนี้ไม่ได้เปิดใช้งาน');
    }

    // อ่านรายการมอบหมายเดิม
    const lastRow = assignmentSheet.getLastRow();

    const rows = lastRow >= 2
      ? assignmentSheet.getRange(
          2, 1, lastRow - 1, 10
        ).getValues()
      : [];

    function formatSavedDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      return String(value || '').trim();
    }

    function savedTimeToMinutes(value) {
      if (value instanceof Date) {
        return Number(
          Utilities.formatDate(value, timezone, 'H')
        ) * 60 + Number(
          Utilities.formatDate(value, timezone, 'm')
        );
      }

      return timeToMinutes(String(value || '').trim());
    }

    
    // ตรวจสอบเวลาทับซ้อน
    rows.forEach(row => {
      if (
        formatSavedDate(row[1]) !== date ||
        String(row[8]).trim() !== 'เปิดใช้งาน'
      ) {
        return;
      }

      const oldVehicle = String(row[4]).trim();
      const oldDriver = String(row[5]).trim();

      const oldStart = savedTimeToMinutes(row[6]);
      const oldEnd = savedTimeToMinutes(row[7]);

      if (oldStart === null || oldEnd === null) {
        throw new Error(
          'พบข้อมูลเวลาเดิมไม่ถูกต้องในชีตมอบหมายรถ กรุณาให้ผู้ดูแลตรวจสอบ'
        );
      }

      const overlap =
        startMinutes < oldEnd &&
        oldStart < endMinutes;

      if (!overlap) return;

      if (oldVehicle === vehicleId) {
        throw new Error('รถคันนี้มีรอบเดินรถในช่วงเวลาดังกล่าวแล้ว');
      }

      if (oldDriver === session.driverName) {
        throw new Error('คุณมีรอบเดินรถอื่นในช่วงเวลานี้แล้ว');
      }
    });

    // สร้างรหัสรายการ
    const assignmentId =
      'AS-' + Utilities.getUuid().replace(/-/g, '').substring(0, 12).toUpperCase();

    // บันทึกข้อมูล
    assignmentSheet.appendRow([
      assignmentId,
      selectedDate,
      tripId,
      trip.name,
      vehicleId,
      session.driverName,
      departure,
      arrival,
      'เปิดใช้งาน',
      note
    ]);

    return {
      success: true,
      message: 'มอบหมายรถสำเร็จ',
      assignmentId: assignmentId
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ==========================================
// แก้ไขการมอบหมายรถโดยคนขับ
// ==========================================

function updateDriverAssignment(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const session = checkDriverSession(token);

    if (!session.success) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับก่อน');
    }

    if (!data || !data.assignmentId) {
      throw new Error('ไม่พบรหัสรายการมอบหมาย');
    }

    const assignmentId = String(data.assignmentId).trim();
    const date = String(data.date || '').trim();
    const tripId = String(data.tripId || '').trim();
    const vehicleId = String(data.vehicleId || '').trim();
    const departure = String(data.departure || '').trim();
    const arrival = String(data.arrival || '').trim();
    const note = String(data.note || '').trim();

    if (!date || !tripId || !vehicleId ||
        !departure || !arrival) {
      throw new Error('กรุณากรอกข้อมูลให้ครบทุกช่อง');
    }

    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    }

    const parts = date.split('-').map(Number);
    const selectedDate = new Date(
      parts[0], parts[1] - 1, parts[2]
    );

    if (
      selectedDate.getFullYear() !== parts[0] ||
      selectedDate.getMonth() !== parts[1] - 1 ||
      selectedDate.getDate() !== parts[2]
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }

    const timezone = 'Asia/Vientiane';

    const todayText = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    const todayParts = todayText.split('-').map(Number);
    const today = new Date(Date.UTC(
      todayParts[0], todayParts[1] - 1, todayParts[2]
    ));

    const selected = new Date(Date.UTC(
      parts[0], parts[1] - 1, parts[2]
    ));

    const dayDifference = Math.round(
      (selected.getTime() - today.getTime()) / 86400000
    );

    if (dayDifference < 0 || dayDifference > 14) {
      throw new Error('เลือกวันที่ได้ตั้งแต่วันนี้ถึง 14 วันข้างหน้าเท่านั้น');
    }

    function timeToMinutes(value) {
      const match = value.match(/^([01]\d|2[0-3]):([0-5]\d)$/);

      if (!match) return null;

      return Number(match[1]) * 60 + Number(match[2]);
    }

    const startMinutes = timeToMinutes(departure);
    const endMinutes = timeToMinutes(arrival);

    if (startMinutes === null || endMinutes === null) {
      throw new Error('รูปแบบเวลาไม่ถูกต้อง กรุณาใช้ HH:mm');
    }

    if (endMinutes <= startMinutes) {
      throw new Error('เวลาถึงต้องอยู่หลังเวลาออกเดินทาง');
    }

    if (note.length > 500) {
      throw new Error('หมายเหตุยาวเกิน 500 ตัวอักษร');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (!assignmentSheet || !vehicleSheet) {
      throw new Error('ไม่พบชีตข้อมูลการมอบหมายหรือข้อมูลรถ');
    }

    const lastRow = assignmentSheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบรายการมอบหมายรถ');
    }

    const rows = assignmentSheet.getRange(
      2, 1, lastRow - 1, 10
    ).getValues();

    function formatDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      return String(value || '').trim();
    }

    function savedTimeToMinutes(value) {
      if (value instanceof Date) {
        return Number(
          Utilities.formatDate(value, timezone, 'H')
        ) * 60 + Number(
          Utilities.formatDate(value, timezone, 'm')
        );
      }

      return timeToMinutes(String(value || '').trim());
    }

    // ค้นหารายการที่ต้องการแก้ไข
    const index = rows.findIndex(row =>
      String(row[0]).trim() === assignmentId
    );

    if (index === -1) {
      throw new Error('ไม่พบรายการมอบหมายรถนี้');
    }

    const oldRow = rows[index];

    // คนขับแก้ไขได้เฉพาะรายการของตัวเอง
    if (String(oldRow[5]).trim() !== session.driverName) {
      throw new Error('คุณไม่มีสิทธิ์แก้ไขรายการของคนขับคนอื่น');
    }

    if (String(oldRow[8]).trim() !== 'เปิดใช้งาน') {
      throw new Error('รายการนี้ไม่ได้อยู่ในสถานะเปิดใช้งาน');
    }

    // ห้ามแก้ไขเมื่อถึงเวลาออกเดินทาง
    const oldDate = formatDate(oldRow[1]);
    const oldDeparture = String(oldRow[6]).trim();

    const departureDateTime = new Date(
      oldDate + 'T' + oldDeparture + ':00+07:00'
    );

    if (
      isNaN(departureDateTime.getTime()) ||
      new Date().getTime() >= departureDateTime.getTime()
    ) {
      throw new Error('เลยเวลาออกเดินทางแล้ว ไม่สามารถแก้ไขได้');
    }

    // ตรวจสอบรอบรถที่เลือก
    const availableResult = getAvailableTrips(date);

    if (!availableResult.success) {
      throw new Error(availableResult.message);
    }

    const trip = availableResult.trips.find(item =>
      item.id === tripId
    );

    if (!trip) {
      throw new Error('ไม่พบรอบรถที่เลือก หรือรอบนี้ไม่ได้เปิดใช้งาน');
    }

    // ตรวจสอบรถที่เลือก
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const vehicle = vehicleRows.slice(1).find(row =>
      String(row[0]).trim() === vehicleId &&
      String(row[4]).trim() === 'เปิดใช้งาน'
    );

    if (!vehicle) {
      throw new Error('รถคันนี้ไม่ได้เปิดใช้งาน');
    }

    // ตรวจสอบรายการอื่น โดยไม่นับรายการที่กำลังแก้ไข
    rows.forEach((row, i) => {
      if (i === index) return;

      if (
        formatDate(row[1]) !== date ||
        String(row[8]).trim() !== 'เปิดใช้งาน'
      ) {
        return;
      }

      const oldVehicle = String(row[4]).trim();
      const oldDriver = String(row[5]).trim();

      const oldStart = savedTimeToMinutes(row[6]);
      const oldEnd = savedTimeToMinutes(row[7]);

      if (oldStart === null || oldEnd === null) {
        throw new Error('พบข้อมูลเวลาเดิมไม่ถูกต้อง กรุณาให้ผู้ดูแลตรวจสอบ');
      }

      const overlap =
        startMinutes < oldEnd &&
        oldStart < endMinutes;

      if (!overlap) return;

      if (oldVehicle === vehicleId) {
        throw new Error('รถคันนี้มีรอบเดินรถในช่วงเวลาดังกล่าวแล้ว');
      }

      if (oldDriver === session.driverName) {
        throw new Error('คุณมีรอบเดินรถอื่นในช่วงเวลานี้แล้ว');
      }
    });

    // อัปเดตข้อมูลเดิม โดยคงรหัสรายการไว้
    assignmentSheet.getRange(index + 2, 1, 1, 10).setValues([[
      assignmentId,
      selectedDate,
      tripId,
      trip.name,
      vehicleId,
      session.driverName,
      departure,
      arrival,
      'เปิดใช้งาน',
      note
    ]]);

    return {
      success: true,
      message: 'แก้ไขการมอบหมายรถสำเร็จ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

function cancelDriverAssignment(token, assignmentId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const session = checkDriverSession(token);

    if (!session.success) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับก่อน');
    }

    assignmentId = String(assignmentId || '').trim();

    if (!assignmentId) {
      throw new Error('ไม่พบรหัสรายการมอบหมาย');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('มอบหมายรถ');

    if (!sheet) {
      throw new Error('ไม่พบชีตมอบหมายรถ');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบรายการมอบหมายรถ');
    }

    const rows = sheet.getRange(
      2, 1, lastRow - 1, 10
    ).getValues();

    const index = rows.findIndex(row =>
      String(row[0]).trim() === assignmentId
    );

    if (index === -1) {
      throw new Error('ไม่พบรายการมอบหมายรถนี้');
    }

    const row = rows[index];

    // ตรวจสอบว่าเป็นรายการของคนขับที่เข้าสู่ระบบ
    if (String(row[5]).trim() !== session.driverName) {
      throw new Error('คุณไม่มีสิทธิ์ยกเลิกรายการของคนขับคนอื่น');
    }

    if (String(row[8]).trim() !== 'เปิดใช้งาน') {
      throw new Error('รายการนี้ไม่ได้อยู่ในสถานะเปิดใช้งาน');
    }

    
    // อนุญาตให้คนขับยกเลิกรอบได้ แม้เลยเวลาออกเดินทางแล้ว
    // ยังคงตรวจสอบสิทธิ์คนขับและสถานะรอบก่อนยกเลิก


    // เปลี่ยนสถานะเป็นยกเลิก โดยไม่ลบข้อมูล
    sheet.getRange(index + 2, 9).setValue('ยกเลิก');

    return {
      success: true,
      message: 'ยกเลิกการมอบหมายรถสำเร็จ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ==========================================
// เปลี่ยนสถานะรอบที่เดินทางเสร็จสิ้นอัตโนมัติ
// ==========================================


function updateCompletedDriverAssignments_() {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const regularSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');

    if (!bookingSheet || !assignmentSheet ||
        !regularSheet || !specialSheet) {
      throw new Error('ไม่พบชีตที่จำเป็นสำหรับตรวจสอบสถานะ');
    }

    const now = new Date();

    function getDateText(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return Utilities.formatDate(value, timezone, 'yyyy-MM-dd');
      }

      const text = String(value || '').trim();
      return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text : '';
    }

    function getTimeText(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return Utilities.formatDate(value, timezone, 'HH:mm');
      }

      const text = String(value || '').trim();
      const match = text.match(/^([01]\d|2[0-3]):([0-5]\d)/);

      return match ? match[1] + ':' + match[2] : '';
    }

    function makeArrivalDateTime(dateValue, timeValue) {
      const dateText = getDateText(dateValue);
      const timeText = getTimeText(timeValue);

      if (!dateText || !timeText) return null;

      const result = new Date(
        dateText + 'T' + timeText + ':00+07:00'
      );

      return isNaN(result.getTime()) ? null : result;
    }

    // 1. อ่านข้อมูลรอบรถและการมอบหมายรถ
    const assignments = assignmentSheet.getLastRow() >= 2
      ? assignmentSheet.getRange(
          2, 1, assignmentSheet.getLastRow() - 1, 10
        ).getValues()
      : [];

    const regularTrips = regularSheet.getLastRow() >= 2
      ? regularSheet.getRange(
          2, 1, regularSheet.getLastRow() - 1, 13
        ).getValues()
      : [];

    const specialTrips = specialSheet.getLastRow() >= 2
      ? specialSheet.getRange(
          2, 1, specialSheet.getLastRow() - 1, 12
        ).getValues()
      : [];

    // 2. เปลี่ยนสถานะมอบหมายรถเมื่อถึงเวลาปลายทาง
    assignments.forEach((row, index) => {
      const status = String(row[8] || '').trim();

      if (status !== 'เปิดใช้งาน') return;

      const arrival = makeArrivalDateTime(row[1], row[7]);

      if (arrival && now.getTime() >= arrival.getTime()) {
        assignmentSheet.getRange(index + 2, 9)
          .setValue('เสร็จสิ้น');
      }
    });

    // 3. อ่านรายการจอง 14 คอลัมน์
    const bookings = bookingSheet.getLastRow() >= 2
    ? bookingSheet.getRange(
      2, 1, bookingSheet.getLastRow() - 1, 14
    ).getValues()
    : [];

    // 4. ตรวจสอบสถานะการจองแต่ละรายการ
    bookings.forEach((row, index) => {
      const bookingStatus = String(row[11] || '').trim();

      // เปลี่ยนเฉพาะรายการที่จองสำเร็จ
      if (bookingStatus !== 'จองสำเร็จ') return;

      const travelDate = getDateText(row[5]);
      const tripId = String(row[6] || '').trim();
      const vehicleId = String(row[13] || '').trim();

      if (!travelDate || !tripId) return;

      let arrival = null;

      // ค้นหาเวลาถึงจากรายการมอบหมายรถ
      const assigned = assignments.find(item => {
        const assignedDate = getDateText(item[1]);

        return (
          assignedDate === travelDate &&
          String(item[2] || '').trim() === tripId &&
          String(item[4] || '').trim() === vehicleId &&
          String(item[8] || '').trim() !== 'ยกเลิก'
        );
      });

      if (assigned) {
        arrival = makeArrivalDateTime(
          assigned[1], assigned[7]
        );
      }

      // ถ้าไม่มีข้อมูลมอบหมายรถ ให้ใช้เวลาจากรอบประจำ
      if (!arrival) {
        const regular = regularTrips.find(item =>
          String(item[0] || '').trim() === tripId
        );

        if (regular) {
          arrival = makeArrivalDateTime(
            travelDate, regular[8]
          );
        }
      }

      // ถ้าไม่พบรอบประจำ ให้ค้นหารอบพิเศษ
      if (!arrival) {
        const special = specialTrips.find(item =>
          String(item[0] || '').trim() === tripId &&
          getDateText(item[1]) === travelDate
        );

        if (special) {
          arrival = makeArrivalDateTime(
            travelDate, special[7]
          );
        }
      }

      // เปลี่ยนสถานะเมื่อถึงเวลาปลายทางแล้วเท่านั้น
      if (arrival && now.getTime() >= arrival.getTime()) {
        bookingSheet.getRange(index + 2, 12)
          .setValue('เดินทางเสร็จสิ้น');
      }
    });

      // 5. บันทึกประวัติการเดินทางของรถที่เสร็จสิ้น
      SpreadsheetApp.flush();
      saveCompletedDriverAssignmentHistory_();

      // 6. ลบประวัติการเดินทางที่เกิน 7 วัน
      cleanupTravelHistoryAfter7Days_();

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ==================================
// ค้นหาข้อมูลมอบหมายรถตาม ID
// ==================================

function getDriverAssignmentById(token, assignmentId) {

  const session = checkDriverSession(token);

  if (!session || !session.success) {
    return {
      success: false,
      message: "กรุณาเข้าสู่ระบบคนขับก่อน"
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("มอบหมายรถ");

  if (!sheet) {
    return {
      success: false,
      message: "ไม่พบชีตมอบหมายรถ"
    };
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return {
      success: false,
      message: "ไม่พบข้อมูลการมอบหมายรถ"
    };
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();

  for (let i = 0; i < data.length; i++) {

    const row = data[i];

    if (String(row[0]) === String(assignmentId)) {

      // ตรวจสอบว่าเป็นรายการของคนขับที่เข้าสู่ระบบ
      if (String(row[5]) !== String(session.driverName)) {
        return {
          success: false,
          message: "คุณไม่มีสิทธิ์แก้ไขรายการนี้"
        };
      }

      if (row[8] !== "เปิดใช้งาน") {
        return {
          success: false,
          message: "รายการนี้ไม่ได้เปิดใช้งานแล้ว"
        };
      }

      return {
        success: true,
        assignment: {
          assignmentId: row[0],
          date: Utilities.formatDate(
            new Date(row[1]),
            Session.getScriptTimeZone(),
            "yyyy-MM-dd"
          ),
          tripId: row[2],
          tripName: row[3],
          vehicleId: row[4],
          driverName: row[5],
          departure: row[6],
          arrival: row[7],
          status: row[8],
          note: row[9]
        }
      };
    }
  }

  return {
    success: false,
    message: "ไม่พบรายการมอบหมายรถที่ต้องการ"
  };
}


// เพิ่มคอลัมน์รหัสรถที่เลือกในข้อมูลการจอง
function prepareBookingVehicleColumn() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('ข้อมูลการจอง');

  if (!sheet) {
    throw new Error('ไม่พบชีตข้อมูลการจอง');
  }

  const column = 14;
  const currentHeader = String(
    sheet.getRange(1, column).getValue() || ''
  ).trim();

  if (currentHeader === 'รหัสรถที่เลือก') {
    return 'มีคอลัมน์รหัสรถที่เลือกอยู่แล้ว';
  }

  if (currentHeader !== '') {
    throw new Error(
      'คอลัมน์ N มีหัวตารางอยู่แล้ว กรุณาตรวจสอบก่อน'
    );
  }

  sheet.getRange(1, column).setValue('รหัสรถที่เลือก');
  sheet.getRange(1, column)
    .setFontWeight('bold')
    .setBackground('#D9EAD3')
    .setWrap(true);

  sheet.setFrozenRows(1);

  return 'เพิ่มคอลัมน์รหัสรถที่เลือกสำเร็จ';
}


function testUpdateCompletedDriverAssignments() {
  updateCompletedDriverAssignments_();
}



function saveCompletedDriverAssignmentHistory_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const timezone = 'Asia/Vientiane';

  const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
  const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
  const regularSheet = ss.getSheetByName('รอบเดินรถ');
  const specialSheet = ss.getSheetByName('รอบพิเศษ');
  const historySheet = ss.getSheetByName('ประวัติการเดินทาง');

  if (
    !assignmentSheet ||
    !bookingSheet ||
    !regularSheet ||
    !specialSheet ||
    !historySheet
  ) {
    throw new Error('ไม่พบชีตที่จำเป็นสำหรับจัดการประวัติการเดินทาง');
  }

  const today = Utilities.formatDate(
    new Date(), timezone, 'yyyy-MM-dd'
  );

  function dateText(value) {
    if (value instanceof Date && !isNaN(value.getTime())) {
      return Utilities.formatDate(value, timezone, 'yyyy-MM-dd');
    }

    const valueText = String(value || '').trim();

    return /^\d{4}-\d{2}-\d{2}$/.test(valueText)
      ? valueText
      : '';
  }

  function timeText(value) {
    if (value instanceof Date && !isNaN(value.getTime())) {
      return Utilities.formatDate(value, timezone, 'HH:mm');
    }

    return String(value || '').trim();
  }

  function makeSpecialKey(date, tripId) {
    return date + '|' + tripId;
  }

  const assignmentRows = assignmentSheet.getLastRow() >= 2
    ? assignmentSheet.getRange(
        2, 1, assignmentSheet.getLastRow() - 1, 10
      ).getValues()
    : [];

  const bookingRows = bookingSheet.getLastRow() >= 2
    ? bookingSheet.getRange(
        2, 1, bookingSheet.getLastRow() - 1, 14
      ).getValues()
    : [];

  const regularRows = regularSheet.getLastRow() >= 2
    ? regularSheet.getRange(
        2, 1, regularSheet.getLastRow() - 1, 13
      ).getValues()
    : [];

  const specialRows = specialSheet.getLastRow() >= 2
    ? specialSheet.getRange(
        2, 1, specialSheet.getLastRow() - 1, 12
      ).getValues()
    : [];

  // อ่านรหัสประวัติที่มีอยู่แล้ว ป้องกันการบันทึกซ้ำ
  const existingIds = new Set(
    historySheet.getLastRow() >= 2
      ? historySheet.getRange(
          2, 1, historySheet.getLastRow() - 1, 1
        ).getValues().flat().map(id => String(id).trim())
      : []
  );

  // เก็บรายการที่บันทึกประวัติแล้วและพร้อมลบ
  const assignmentIdsToDelete = [];
  const specialTripsToCheck = new Set();

  let savedCount = 0;
  let deletedAssignmentCount = 0;
  let deletedSpecialCount = 0;

  assignmentRows.forEach(row => {
    const assignmentId = String(row[0] || '').trim();
    const status = String(row[8] || '').trim();

    if (!assignmentId || status !== 'เสร็จสิ้น') return;

    const travelDate = dateText(row[1]);
    const tripId = String(row[2] || '').trim();
    const tripName = String(row[3] || '').trim();
    const vehicleId = String(row[4] || '').trim();
    const driverName = String(row[5] || '').trim();
    const departure = timeText(row[6]);
    const arrival = timeText(row[7]);

    if (!travelDate || !tripId || !vehicleId) {
      throw new Error(
        'ข้อมูลการมอบหมายไม่ครบถ้วน: ' + assignmentId
      );
    }

    // ตรวจสอบประเภทและข้อมูลรอบรถ
    const regularTrip = regularRows.find(item =>
      String(item[0] || '').trim() === tripId
    );

    const specialTrip = specialRows.find(item =>
      String(item[0] || '').trim() === tripId &&
      dateText(item[1]) === travelDate
    );

    let tripType = '';
    let direction = '';

    if (regularTrip) {
      tripType = 'รอบประจำ';
      direction = String(regularTrip[4] || '').trim();
    } else if (specialTrip) {
      tripType = 'รอบพิเศษ';
      direction = String(specialTrip[3] || '').trim();
    } else {
      throw new Error(
        'ไม่พบข้อมูลรอบรถของรายการมอบหมาย: ' + assignmentId
      );
    }

    // ถ้ายังไม่มีประวัติ ให้สร้างประวัติก่อน
    if (!existingIds.has(assignmentId)) {
      const passengers = bookingRows.filter(booking =>
        dateText(booking[5]) === travelDate &&
        String(booking[6] || '').trim() === tripId &&
        String(booking[13] || '').trim() === vehicleId &&
        String(booking[11] || '').trim() !== 'ยกเลิก'
      );

      let passengerCount = 0;

      const passengerNames = passengers.map(booking => {
        const name = String(booking[3] || '').trim();
        const count = Number(booking[10]) || 0;

        passengerCount += count;

        return name
          ? (count > 1 ? name + ' (' + count + ' คน)' : name)
          : '';
      }).filter(name => name !== '');

      const historyRow = [
        assignmentId,
        travelDate,
        tripType,
        tripId,
        tripName,
        driverName,
        direction,
        passengerCount,
        passengerNames.join('\n'),
        departure,
        arrival,
        new Date()
      ];

      historySheet.appendRow(historyRow);
      SpreadsheetApp.flush();

      // ตรวจสอบว่าข้อมูลถูกบันทึกจริง
      const lastRow = historySheet.getLastRow();
      const savedId = String(
        historySheet.getRange(lastRow, 1).getValue() || ''
      ).trim();

      if (savedId !== assignmentId) {
        throw new Error(
          'ตรวจสอบการบันทึกประวัติไม่สำเร็จ: ' + assignmentId
        );
      }

      existingIds.add(assignmentId);
      savedCount++;
    }

    // ตรวจสอบอีกครั้งว่ามีประวัติของรายการนี้จริง
    if (!existingIds.has(assignmentId)) {
      throw new Error(
        'ไม่พบประวัติที่ยืนยันแล้ว จึงไม่ลบรายการ: ' + assignmentId
      );
    }

    if (tripType === 'รอบประจำ') {
      // รอบประจำ: ลบเฉพาะรายการมอบหมายรถเมื่อเดินทางเสร็จ
      assignmentIdsToDelete.push(assignmentId);

    } else {
      // รอบพิเศษ: รอจนถึงวันถัดไปจึงลบ
      if (today > travelDate) {
        assignmentIdsToDelete.push(assignmentId);

        specialTripsToCheck.add(
          makeSpecialKey(travelDate, tripId)
        );
      }
    }
  });

  // ลบรายการมอบหมายรถ หลังยืนยันว่ามีประวัติแล้วเท่านั้น
  assignmentIdsToDelete.forEach(id => {
    const lastRow = assignmentSheet.getLastRow();

    if (lastRow < 2) return;

    const currentRows = assignmentSheet.getRange(
      2, 1, lastRow - 1, 10
    ).getValues();

    const matches = [];

    currentRows.forEach((row, index) => {
      if (String(row[0] || '').trim() === id) {
        matches.push(index + 2);
      }
    });

    if (matches.length > 1) {
      throw new Error(
        'พบรหัสรายการมอบหมายซ้ำ ไม่สามารถลบได้: ' + id
      );
    }

    if (matches.length === 1) {
      assignmentSheet.deleteRow(matches[0]);
      deletedAssignmentCount++;
    }
  });

  SpreadsheetApp.flush();

  // ลบรอบพิเศษเฉพาะเมื่อไม่มีรายการมอบหมายที่ยังค้างอยู่
  specialTripsToCheck.forEach(key => {
    const parts = key.split('|');
    const travelDate = parts[0];
    const tripId = parts[1];

    const remainingRows = assignmentSheet.getLastRow() >= 2
      ? assignmentSheet.getRange(
          2, 1, assignmentSheet.getLastRow() - 1, 10
        ).getValues()
      : [];

    const hasRemainingAssignment = remainingRows.some(row =>
      dateText(row[1]) === travelDate &&
      String(row[2] || '').trim() === tripId &&
      ['เปิดใช้งาน', 'เสร็จสิ้น'].includes(
        String(row[8] || '').trim()
      )
    );

    if (hasRemainingAssignment) return;

    const currentSpecialRows = specialSheet.getLastRow() >= 2
      ? specialSheet.getRange(
          2, 1, specialSheet.getLastRow() - 1, 12
        ).getValues()
      : [];

    const matches = [];

    currentSpecialRows.forEach((row, index) => {
      if (
        String(row[0] || '').trim() === tripId &&
        dateText(row[1]) === travelDate
      ) {
        matches.push(index + 2);
      }
    });

    if (matches.length > 1) {
      throw new Error(
        'พบรอบพิเศษซ้ำ ไม่สามารถลบได้: ' + tripId
      );
    }

    if (matches.length === 1) {
      specialSheet.deleteRow(matches[0]);
      deletedSpecialCount++;
    }
  });

  SpreadsheetApp.flush();

  return {
    success: true,
    savedCount: savedCount,
    deletedAssignmentCount: deletedAssignmentCount,
    deletedSpecialCount: deletedSpecialCount
  };
}

/**
 * ลบประวัติการเดินทางที่เก่ากว่า 7 วัน
 * ใช้วันที่เดินทางในคอลัมน์ B เป็นเกณฑ์
 */
function cleanupTravelHistoryAfter7Days_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('ประวัติการเดินทาง');

  if (!sheet) {
    throw new Error('ไม่พบชีตประวัติการเดินทาง');
  }

  const timezone = 'Asia/Vientiane';

  // วันที่ปัจจุบันตามเขตเวลา
  const todayText = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd'
  );

  // คำนวณวันที่ย้อนหลัง 7 วัน
  const todayParts = todayText.split('-').map(Number);

  const todayUtc = Date.UTC(
    todayParts[0],
    todayParts[1] - 1,
    todayParts[2]
  );

  const cutoffUtc = todayUtc - (7 * 24 * 60 * 60 * 1000);

  const cutoffDate = Utilities.formatDate(
    new Date(cutoffUtc),
    'UTC',
    'yyyy-MM-dd'
  );

  const lastRow = sheet.getLastRow();

  // ไม่มีข้อมูลให้ลบ
  if (lastRow < 2) {
    return {
      success: true,
      deletedCount: 0
    };
  }

  // อ่านวันที่เดินทางจากคอลัมน์ B
  const dates = sheet.getRange(
    2, 2, lastRow - 1, 1
  ).getValues();

  const rowsToDelete = [];

  dates.forEach((row, index) => {
    const value = row[0];

    let travelDate = '';

    if (value instanceof Date && !isNaN(value.getTime())) {
      travelDate = Utilities.formatDate(
        value,
        timezone,
        'yyyy-MM-dd'
      );
    } else {
      const textValue = String(value || '').trim();

      if (/^\d{4}-\d{2}-\d{2}$/.test(textValue)) {
        travelDate = textValue;
      }
    }

    // ลบเฉพาะรายการที่เก่ากว่าวันย้อนหลัง 7 วัน
    if (travelDate && travelDate < cutoffDate) {
      rowsToDelete.push(index + 2);
    }
  });

  // ลบจากแถวล่างขึ้นบน ป้องกันเลขแถวเลื่อน
  rowsToDelete.reverse().forEach(rowNumber => {
    sheet.deleteRow(rowNumber);
  });

  SpreadsheetApp.flush();

  return {
    success: true,
    deletedCount: rowsToDelete.length
  };
}





function installBookingStatusTrigger_() {
  const handlers = [
    'updateCompletedDriverAssignments_',
    'runBookingStatusUpdate'
  ];

  // ลบ Trigger เก่าของทั้งสองชื่อ
  // ป้องกันการทำงานซ้ำจากระบบเดิม
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {
    if (handlers.includes(trigger.getHandlerFunction())) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // สร้าง Trigger หลักเพียงตัวเดียว
  ScriptApp.newTrigger('updateCompletedDriverAssignments_')
    .timeBased()
    .everyMinutes(15)
    .create();

  return 'ตั้งเวลาตรวจสอบสถานะการเดินทางสำเร็จ';
}


function runBookingStatusUpdate() {
  updateCompletedDriverAssignments_();
}

function installBookingStatusTrigger() {
  return installBookingStatusTrigger_();
}


function writeBookingCleanupLog_(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = 'ประวัติการล้างข้อมูล';

  let sheet = ss.getSheetByName(sheetName);

  // สร้างชีตใหม่หากยังไม่มี
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  // สร้างหัวตารางหากยังไม่มี
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 8).setValues([[
      'วันเวลาที่ตรวจสอบ',
      'วันที่ตัดข้อมูล',
      'จำนวนรายการที่เข้าเงื่อนไข',
      'จำนวนรายการสำรองใหม่',
      'จำนวนรายการที่ตรวจสอบสำเร็จ',
      'จำนวนรายการที่ลบ',
      'ผลการทำงาน',
      'รายละเอียด'
    ]]);

    sheet.setFrozenRows(1);
  }

  const timezone = 'Asia/Vientiane';

  const timestamp = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd HH:mm:ss'
  );

  sheet.appendRow([
    timestamp,
    data.cutoffDate || '',
    Number(data.eligible || 0),
    Number(data.backedUp || 0),
    Number(data.verified || 0),
    Number(data.deleted || 0),
    data.result || '',
    data.details || ''
  ]);

  SpreadsheetApp.flush();
}

// ==========================================
// เตรียมคอลัมน์รหัสรถในประวัติการจอง
// ==========================================
function prepareBookingArchiveVehicleColumn() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
  const archiveSheet = ss.getSheetByName('ประวัติการจอง');

  if (!bookingSheet || !archiveSheet) {
    throw new Error('ไม่พบชีตข้อมูลการจองหรือประวัติการจอง');
  }

  const expectedHeader = 'รหัสรถที่เลือก';

  // ตรวจสอบหัวตารางข้อมูลการจอง
  const bookingHeader = String(
    bookingSheet.getRange(1, 14).getValue() || ''
  ).trim();

  if (bookingHeader !== expectedHeader) {
    throw new Error(
      'คอลัมน์ N ของข้อมูลการจองไม่ใช่ รหัสรถที่เลือก กรุณาตรวจสอบก่อน'
    );
  }

  // ตรวจสอบหัวตารางประวัติการจอง
  const archiveHeader = String(
    archiveSheet.getRange(1, 14).getValue() || ''
  ).trim();

  if (archiveHeader !== '' && archiveHeader !== expectedHeader) {
    throw new Error(
      'คอลัมน์ N ของประวัติการจองมีหัวตารางอื่นอยู่ กรุณาตรวจสอบก่อน'
    );
  }

  // เพิ่มหัวตารางเฉพาะเมื่อยังว่าง
  if (archiveHeader === '') {
    archiveSheet.getRange(1, 14).setValue(expectedHeader);

    archiveSheet.getRange(1, 14)
      .setFontWeight('bold')
      .setBackground('#D9EAD3')
      .setWrap(true);
  }

  archiveSheet.setFrozenRows(1);

  SpreadsheetApp.flush();

  return 'เตรียมคอลัมน์ประวัติการจองเรียบร้อยแล้ว';
}


// ==========================================
// ระบบจัดการรอบเดินรถ
// รองรับรอบประจำและรอบพิเศษ
// ==========================================


/**
 * ตรวจสอบว่าคนขับเป็นเจ้าของรอบหรือไม่
 * รองรับทั้งข้อมูลใหม่ที่มี username และข้อมูลเก่าที่มีชื่อคนขับ
 */
function isDriverTripOwner_(row, type, driver) {
  if (!row || !driver || !driver.username) {
    return false;
  }

  const ownerColumnIndex = type === 'regular' ? 13 : 12;
  const driverNameColumnIndex = type === 'regular' ? 10 : 9;

  const ownerUsername = String(
    row[ownerColumnIndex] || ''
  ).trim().toLowerCase();

  const currentUsername = String(
    driver.username || ''
  ).trim().toLowerCase();

  // ข้อมูลใหม่: ตรวจสอบด้วยชื่อผู้ใช้ก่อน
  if (ownerUsername) {
    return ownerUsername === currentUsername;
  }

  // ข้อมูลเก่า: อนุญาตเฉพาะเมื่อชื่อคนขับตรงกับบัญชีที่เข้าสู่ระบบ
  const savedDriverName = String(
    row[driverNameColumnIndex] || ''
  ).trim().toLowerCase();

  const currentDriverName = String(
    driver.driverName || ''
  ).trim().toLowerCase();

  return !!(
    savedDriverName &&
    currentDriverName &&
    savedDriverName === currentDriverName
  );
}


function saveTripSchedule(token, data) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ==========================================
    // 1. ตรวจสอบสิทธิ์ Super Admin / Sub Admin / คนขับ
    // ==========================================
    const adminIdentity = checkAdminIdentity_(token);
    const isAdmin = !!(adminIdentity && adminIdentity.success);

    const driver = isAdmin
      ? null
      : checkDriverSession(token);

    const isDriver = !!(driver && driver.success);

    if (isAdmin) {
      requireAdminPermission_(
        token,
        'trip.manage'
      );
    } else if (!isDriver) {
      throw new Error('กรุณาเข้าสู่ระบบก่อนจัดการรอบรถ');
    }

    // ==========================================
    // 2. รับข้อมูลจากแบบฟอร์ม
    // ==========================================
    const type = String(data.type || '').trim();
    const tripId = String(data.tripId || '').trim();
    const name = String(data.name || '').trim();
    const direction = String(data.direction || '').trim();
    const start = String(data.start || '').trim();
    const destination = String(data.destination || '').trim();
    const departure = String(data.departure || '').trim();
    const arrival = String(data.arrival || '').trim();
    const status = String(data.status || 'เปิดใช้งาน').trim();
    const note = String(data.note || '').trim();

    if (!['regular', 'special'].includes(type)) {
      throw new Error('ประเภทของรอบรถไม่ถูกต้อง');
    }

    if (
      !name || !direction || !start || !destination ||
      !departure || !arrival
    ) {
      throw new Error('กรุณากรอกข้อมูลรอบรถให้ครบ');
    }

    if (!['ขาไป', 'ขากลับ'].includes(direction)) {
      throw new Error('ทิศทางการเดินทางไม่ถูกต้อง');
    }

    if (
      !/^([01]\d|2[0-3]):[0-5]\d$/.test(departure) ||
      !/^([01]\d|2[0-3]):[0-5]\d$/.test(arrival)
    ) {
      throw new Error('รูปแบบเวลาไม่ถูกต้อง');
    }

    if (!['เปิดใช้งาน', 'ปิดใช้งาน'].includes(status)) {
      throw new Error('สถานะรอบรถไม่ถูกต้อง');
    }

    if (name.length > 100 || note.length > 500) {
      throw new Error('ชื่อรอบหรือหมายเหตุยาวเกินกำหนด');
    }

    if (start === destination) {
      throw new Error('จุดเริ่มต้นและจุดหมายต้องไม่เหมือนกัน');
    }

    // ==========================================
    // 3. เลือกชีตตามประเภทรอบ
    // ==========================================
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheetName = type === 'regular'
      ? 'รอบเดินรถ'
      : 'รอบพิเศษ';

    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      throw new Error('ไม่พบชีต ' + sheetName);
    }

    // ==========================================
    // 4. ตรวจสอบรอบเดิม กรณีแก้ไข
    // ==========================================
    const rows = sheet.getDataRange().getValues();

    let targetRow = 0;
    let finalTripId = tripId;
    let creatorUsername = '';

    if (tripId) {
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === tripId) {
          targetRow = i + 1;
          break;
        }
      }

      if (!targetRow) {
        throw new Error('ไม่พบรอบรถที่ต้องการแก้ไข');
      }

      
      // ตรวจสอบเจ้าของรอบ รองรับข้อมูลเก่าที่ไม่มี username
      const oldRow = rows[targetRow - 1];

      if (isDriver) {
        if (!isDriverTripOwner_(oldRow, type, driver)) {
          throw new Error(
            'คุณไม่มีสิทธิ์แก้ไขรอบนี้ เนื่องจากไม่พบข้อมูลยืนยันว่าเป็นรอบของคุณ'
          );
        }

        // บันทึก username ให้รอบเก่าที่ผ่านการตรวจสอบแล้ว
        creatorUsername = String(driver.username || '').trim();

      } else {
        // แอดมินแก้ไขได้ แต่ต้องรักษาชื่อผู้สร้างเดิมไว้
        const ownerColumnIndex = type === 'regular' ? 13 : 12;

        creatorUsername = String(
          oldRow[ownerColumnIndex] || ''
        ).trim();
      }


    } else {
      // บันทึก username ของคนขับที่สร้างรอบใหม่
      if (isDriver) {
        creatorUsername = String(driver.username || '').trim();
      }
      // สร้างรหัสรอบใหม่ที่ไม่ซ้ำกับทั้งสองชีต
      const regularSheet = ss.getSheetByName('รอบเดินรถ');
      const specialSheet = ss.getSheetByName('รอบพิเศษ');

      const allIds = [];

      [regularSheet, specialSheet].forEach(s => {
        if (s && s.getLastRow() >= 2) {
          s.getRange(2, 1, s.getLastRow() - 1, 1)
            .getValues()
            .flat()
            .forEach(id => allIds.push(String(id).trim()));
        }
      });

      do {
        finalTripId = (type === 'regular' ? 'R-' : 'S-') +
          Utilities.getUuid().replace(/-/g, '').substring(0, 10);
      } while (allIds.includes(finalTripId));
    }

    // ==========================================
    // 5. จัดการข้อมูลรถและคนขับ
    // ==========================================
    let vehicleId = '';
    let driverName = '';

    if (isAdmin) {
      // แอดมินสามารถกำหนดรถและคนขับประจำรอบได้
      vehicleId = String(data.vehicleId || '').trim();
      driverName = String(data.driverName || '').trim();

      

    } else if (isDriver) {
      // คนขับไม่สามารถเปลี่ยนรถหรือคนขับประจำรอบผ่านฟอร์มนี้ได้
      if (targetRow) {
        const oldRow = rows[targetRow - 1];

        if (type === 'regular') {
          vehicleId = String(oldRow[9] || '').trim();
          driverName = String(oldRow[10] || '').trim();
        } else {
          vehicleId = String(oldRow[8] || '').trim();
          driverName = String(oldRow[9] || '').trim();
        }
      }

      // หากคนขับเพิ่มรอบใหม่ จะยังไม่กำหนดรถ
      // ให้ใช้ระบบมอบหมายรถรายวันเดิม
    }

        // ตรวจสอบรถที่เลือกว่ามีอยู่และเปิดใช้งาน
    if (vehicleId) {

      const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

      if (!vehicleSheet) {
        throw new Error('ไม่พบชีตข้อมูลรถ');
      }

      const vehicles = vehicleSheet.getDataRange().getValues();

      const vehicle = vehicles.slice(1).find(row =>
        String(row[0]).trim() === vehicleId &&
        String(row[4]).trim() === 'เปิดใช้งาน'
      );

      if (!vehicle) {
        throw new Error('ไม่พบรถที่เปิดใช้งานตามรหัสที่เลือก');
      }

    }

    // ==========================================
    // 6. เตรียมข้อมูลสำหรับบันทึก
    // ==========================================
    let rowData;

    if (type === 'regular') {
      const weekday = Number(data.weekday);

      if (!Number.isInteger(weekday) || weekday < 0 || weekday > 6) {
        throw new Error('กรุณาเลือกวันประจำสัปดาห์ให้ถูกต้อง');
      }

      const weekdayNames = [
        'วันอาทิตย์',
        'วันจันทร์',
        'วันอังคาร',
        'วันพุธ',
        'วันพฤหัสบดี',
        'วันศุกร์',
        'วันเสาร์'
      ];

      rowData = [
        finalTripId,
        weekday,
        weekdayNames[weekday],
        name,
        direction,
        start,
        destination,
        departure,
        arrival,
        vehicleId,
        driverName,
        status,
        note,
        creatorUsername
      ];

    } else {
      const travelDate = String(data.travelDate || '').trim();

      if (!/^\d{4}-\d{2}-\d{2}$/.test(travelDate)) {
        throw new Error('กรุณาเลือกวันที่เดินทางให้ถูกต้อง');
      }

      const dateParts = travelDate.split('-').map(Number);

      const dateCheck = new Date(
        dateParts[0],
        dateParts[1] - 1,
        dateParts[2]
      );

      if (
        dateCheck.getFullYear() !== dateParts[0] ||
        dateCheck.getMonth() !== dateParts[1] - 1 ||
        dateCheck.getDate() !== dateParts[2]
      ) {
        throw new Error('วันที่เดินทางไม่ถูกต้อง');
      }

      rowData = [
        finalTripId,
        travelDate,
        name,
        direction,
        start,
        destination,
        departure,
        arrival,
        vehicleId,
        driverName,
        status,
        note,
        creatorUsername
      ];
    }


    // ==========================================
    // 6.5 ป้องกันการแก้ข้อมูลสำคัญของรอบที่มีประวัติแล้ว
    // ==========================================
    if (targetRow) {
      const oldRow = rows[targetRow - 1];
      const changedFields = [];

      function normalizeScheduleDate(value) {
        if (value instanceof Date) {
          return Utilities.formatDate(
            value,
            'Asia/Vientiane',
            'yyyy-MM-dd'
          );
        }
        return String(value || '').trim();
      }

      function normalizeScheduleTime(value) {
        if (value instanceof Date) {
          return Utilities.formatDate(
            value,
            'Asia/Vientiane',
            'HH:mm'
          );
        }
        return String(value || '').trim();
      }

      if (type === 'regular') {
        if (Number(oldRow[1]) !== Number(rowData[1])) {
          changedFields.push('วันประจำสัปดาห์');
        }

        if (String(oldRow[3] || '').trim() !== String(rowData[3] || '').trim()) {
          changedFields.push('ชื่อรอบรถ');
        }

        if (String(oldRow[4] || '').trim() !== String(rowData[4] || '').trim()) {
          changedFields.push('ทิศทาง');
        }

        if (String(oldRow[5] || '').trim() !== String(rowData[5] || '').trim()) {
          changedFields.push('จุดเริ่มต้น');
        }

        if (String(oldRow[6] || '').trim() !== String(rowData[6] || '').trim()) {
          changedFields.push('จุดหมาย');
        }

        if (normalizeScheduleTime(oldRow[7]) !== normalizeScheduleTime(rowData[7])) {
          changedFields.push('เวลาออกเดินทาง');
        }

        if (normalizeScheduleTime(oldRow[8]) !== normalizeScheduleTime(rowData[8])) {
          changedFields.push('เวลาถึงปลายทาง');
        }

      } else {
        if (
          normalizeScheduleDate(oldRow[1]) !==
          normalizeScheduleDate(rowData[1])
        ) {
          changedFields.push('วันที่เดินทาง');
        }

        if (String(oldRow[2] || '').trim() !== String(rowData[2] || '').trim()) {
          changedFields.push('ชื่อรอบรถ');
        }

        if (String(oldRow[3] || '').trim() !== String(rowData[3] || '').trim()) {
          changedFields.push('ทิศทาง');
        }

        if (String(oldRow[4] || '').trim() !== String(rowData[4] || '').trim()) {
          changedFields.push('จุดเริ่มต้น');
        }

        if (String(oldRow[5] || '').trim() !== String(rowData[5] || '').trim()) {
          changedFields.push('จุดหมาย');
        }

        if (normalizeScheduleTime(oldRow[6]) !== normalizeScheduleTime(rowData[6])) {
          changedFields.push('เวลาออกเดินทาง');
        }

        if (normalizeScheduleTime(oldRow[7]) !== normalizeScheduleTime(rowData[7])) {
          changedFields.push('เวลาถึงปลายทาง');
        }
      }

      if (changedFields.length > 0) {
        const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
        const archiveSheet = ss.getSheetByName('ประวัติการจอง');
        const assignmentSheet = ss.getSheetByName('มอบหมายรถ');

        if (!bookingSheet || !archiveSheet || !assignmentSheet) {
          throw new Error(
            'ไม่พบชีตข้อมูลการจอง ประวัติการจอง หรือมอบหมายรถ ' +
            'จึงไม่สามารถยืนยันความปลอดภัยก่อนแก้ไขรอบได้'
          );
        }

        function hasTripReference(referenceSheet, columnNumber) {
          const lastRow = referenceSheet.getLastRow();

          if (lastRow < 2) return false;

          return referenceSheet
            .getRange(2, columnNumber, lastRow - 1, 1)
            .getValues()
            .some(row => String(row[0] || '').trim() === finalTripId);
        }

        // คอลัมน์ G = รหัสรอบ ในข้อมูลการจองและประวัติการจอง
        const hasBooking =
          hasTripReference(bookingSheet, 7) ||
          hasTripReference(archiveSheet, 7);

        // คอลัมน์ C = รหัสรอบ ในชีตมอบหมายรถ
        const hasAssignment =
          hasTripReference(assignmentSheet, 3);

        if (hasBooking || hasAssignment) {
          throw new Error(
            'ไม่สามารถแก้ไขข้อมูลสำคัญของรอบนี้ได้ (' +
            changedFields.join(', ') +
            ') เนื่องจากมีประวัติการจองหรือการมอบหมายรถอยู่แล้ว ' +
            'กรุณาสร้างรอบใหม่แทน หากต้องการเปลี่ยนเส้นทางหรือเวลา'
          );
        }
      }
    }


    // ==========================================
    // 7. บันทึกหรือแก้ไขข้อมูล
    // ==========================================
    if (targetRow) {
      sheet.getRange(
        targetRow,
        1,
        1,
        rowData.length
      ).setValues([rowData]);

    } else {
      sheet.appendRow(rowData);
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      tripId: finalTripId,
      type: type,
      message: targetRow
        ? 'แก้ไขรอบรถเรียบร้อยแล้ว'
        : 'เพิ่มรอบรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



// ==========================================
// โหลดรายการรอบรถสำหรับแอดมินและคนขับ
// ==========================================

function getTripScheduleManagementData(token) {
  try {
    // ตรวจสอบสิทธิ์ Super Admin / Sub Admin
    const adminIdentity = checkAdminIdentity_(token);

    const hasTripPermission = adminIdentity.success && (
      checkAdminPermission_(token, 'trip.view').success ||
      checkAdminPermission_(token, 'booking.view').success
    );

    // หากไม่ใช่บัญชีแอดมิน ให้ตรวจสอบว่าเป็นคนขับรถหรือไม่
    const driver = adminIdentity.success
      ? null
      : checkDriverSession(token);

          const currentDriverUsername =
      driver && driver.success
        ? String(driver.username || '').trim().toLowerCase()
        : '';

    if (!hasTripPermission && !(driver && driver.success)) {
      throw new Error('ไม่มีสิทธิ์ดูข้อมูลรอบรถ');
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const regularSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');

    if (!regularSheet || !specialSheet) {
      throw new Error('ไม่พบชีตรอบเดินรถหรือรอบพิเศษ');
    }

    const regularRows = regularSheet.getDataRange().getValues();
    const specialRows = specialSheet.getDataRange().getValues();

    function formatDate(value) {
      if (!value) return '';

      if (value instanceof Date) {
        return Utilities.formatDate(
          value,
          timezone,
          'yyyy-MM-dd'
        );
      }

      return String(value).trim();
    }

    function formatTime(value) {
      if (value === '' || value === null || value === undefined) {
        return '';
      }

      if (value instanceof Date) {
        return Utilities.formatDate(
          value,
          timezone,
          'HH:mm'
        );
      }

      if (typeof value === 'number') {
        const minutes = Math.round(value * 1440) % 1440;

        return String(Math.floor(minutes / 60)).padStart(2, '0') +
          ':' +
          String(minutes % 60).padStart(2, '0');
      }

      return String(value).trim();
    }

    const weekdayNames = [
      'วันอาทิตย์',
      'วันจันทร์',
      'วันอังคาร',
      'วันพุธ',
      'วันพฤหัสบดี',
      'วันศุกร์',
      'วันเสาร์'
    ];

    const trips = [];

    // โหลดรอบประจำ
    regularRows.slice(1).forEach(row => {
      const tripId = String(row[0] || '').trim();

      if (!tripId) return;

      const weekday = Number(row[1]);

      trips.push({
        tripId: tripId,
        type: 'regular',
        typeName: 'รอบประจำ',
        weekday: weekday,
        weekdayName: weekdayNames[weekday] || '',
        travelDate: '',
        name: String(row[3] || ''),
        direction: String(row[4] || ''),
        start: String(row[5] || ''),
        destination: String(row[6] || ''),
        departure: formatTime(row[7]),
        arrival: formatTime(row[8]),
        vehicleId: String(row[9] || ''),
        driverName: String(row[10] || ''),
        status: String(row[11] || ''),
        note: String(row[12] || ''),
        ownerUsername: String(row[13] || '').trim(),
        isOwner:
          !!currentDriverUsername &&
          String(row[13] || '').trim().toLowerCase() ===
            currentDriverUsername,
        creatorUsername: String(row[13] || '')
      });
    });

    // โหลดรอบพิเศษ
    specialRows.slice(1).forEach(row => {
      const tripId = String(row[0] || '').trim();

      if (!tripId) return;

      trips.push({
        tripId: tripId,
        type: 'special',
        typeName: 'รอบพิเศษ',
        weekday: null,
        weekdayName: '',
        travelDate: formatDate(row[1]),
        name: String(row[2] || ''),
        direction: String(row[3] || ''),
        start: String(row[4] || ''),
        destination: String(row[5] || ''),
        departure: formatTime(row[6]),
        arrival: formatTime(row[7]),
        vehicleId: String(row[8] || ''),
        driverName: String(row[9] || ''),
        status: String(row[10] || ''),
        note: String(row[11] || ''),
        ownerUsername: String(row[12] || '').trim(),
        isOwner:
          !!currentDriverUsername &&
          String(row[12] || '').trim().toLowerCase() ===
            currentDriverUsername,
        creatorUsername: String(row[12] || ''),
        isOwner: !!(driver && driver.success &&
        isDriverTripOwner_(row, 'special', driver))
      });
    });

    // เรียงตามประเภทและวันเดินทาง
    trips.sort((a, b) => {
      if (a.type !== b.type) {
        return a.type.localeCompare(b.type);
      }

      if (a.type === 'regular') {
        return a.weekday - b.weekday;
      }

      return a.travelDate.localeCompare(b.travelDate);
    });

    return {
      success: true,
      trips: trips,
      total: trips.length,
      message: 'โหลดข้อมูลรอบรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ==========================================
// ADMIN : ดึงข้อมูลการจองทั้งหมด
// ==========================================

function getAdminBookingManagementData(token, filters) {
  try {
    // ตรวจสอบสิทธิ์ดูข้อมูลการจอง
    const admin = requireAdminPermission_(
      token,
      'booking.view'
    );
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ข้อมูลการจอง');

    if (!sheet) {
      throw new Error('ไม่พบชีตข้อมูลการจอง');
    }

    filters = filters || {};

    const keyword = String(filters.keyword || '')
      .trim()
      .toLowerCase();

    const travelDate = String(filters.travelDate || '').trim();
    const tripId = String(filters.tripId || '').trim();
    const status = String(filters.status || '').trim();


  // บังคับเลือกวันที่ก่อนค้นหารายการจอง
  if (!travelDate) {
    return {
      success: true,
      bookings: [],
      total: 0,
      tripOptions: [],
      message: 'กรุณาเลือกวันที่เดินทางเพื่อค้นหารายการจอง'
    };
  }

  // ดึงรอบรถทั้งหมด แล้วเลือกเฉพาะรอบที่ตรงกับวันที่ค้นหา
    const scheduleResult = getTripScheduleManagementData(token);

    const selectedDate = new Date(travelDate + 'T00:00:00Z');
    const selectedWeekday = selectedDate.getUTCDay();

  let tripOptions = [];

  if (scheduleResult && scheduleResult.success) {
  tripOptions = scheduleResult.trips
    .filter(function(trip) {
      if (trip.type === 'regular') {
        return Number(trip.weekday) === selectedWeekday;
      }

      if (trip.type === 'special') {
        return trip.travelDate === travelDate;
      }

      return false;
    })
    .map(function(trip) {
      return {
        tripId: trip.tripId,
        tripName: trip.name
      };
    });
  }


    // บังคับเลือกวันที่ก่อนแสดงรายการจอง
      if (!travelDate) {
      return {
        success: true,
        bookings: [],
        total: 0,
        message: 'กรุณาเลือกวันที่เดินทางเพื่อค้นหารายการจอง'
    };
  }

    const timezone = 'Asia/Vientiane';
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
      success: true,
      bookings: [],
      total: 0,
      tripOptions: tripOptions,
      message: 'ยังไม่มีข้อมูลการจอง'
    };
  }

    // อ่านข้อมูลทั้ง 15 คอลัมน์ รวมถึงชื่อทีม
    const values = sheet.getRange(
      2, 1, lastRow - 1, 15
    ).getValues();

    function formatDate(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      return String(value || '').trim();
    }

    function formatDateTime(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return Utilities.formatDate(
          value, timezone, 'dd/MM/yyyy HH:mm:ss'
        );
      }

      return String(value || '').trim();
    }

    const bookings = [];

    values.forEach((row, index) => {
      const booking = {
        sheetRow: index + 2,
        bookingTime: formatDateTime(row[0]),
        bookingId: String(row[1] || ''),
        bookingType: String(row[2] || ''),
        fullName: String(row[3] || ''),
        phone: String(row[4] || ''),
        travelDate: formatDate(row[5]),
        tripId: String(row[6] || ''),
        tripName: String(row[7] || ''),
        pickup: String(row[8] || ''),
        dropoff: String(row[9] || ''),
        passengerCount: Number(row[10]) || 0,
        status: String(row[11] || ''),
        note: String(row[12] || ''),
        vehicleId: String(row[13] || ''),
        team: String(row[14] || '')
      };

      // ค้นหาจากชื่อ เบอร์โทรศัพท์ หรือรหัสการจอง
      if (keyword) {
        const searchableText = [
          booking.fullName,
          booking.phone,
          booking.bookingId
        ].join(' ').toLowerCase();

        if (!searchableText.includes(keyword)) {
          return;
        }
      }

      // กรองวันที่เดินทาง
      if (
        travelDate &&
        booking.travelDate !== travelDate
      ) {
        return;
      }

      // กรองรอบรถ
      if (
        tripId &&
        booking.tripId !== tripId
      ) {
        return;
      }

      // กรองสถานะ
      // ค่า ALL หรือค่าว่าง หมายถึงทุกสถานะ
      if (
        status &&
        status !== 'ALL' &&
        booking.status !== status
      ) {
        return;
      }

      bookings.push(booking);
    });

    // เรียงรายการใหม่ไว้ด้านบน
    bookings.reverse();

    return {
      success: true,
      bookings: bookings,
      total: bookings.length,
      tripOptions: tripOptions,
      message: 'โหลดข้อมูลการจองเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      bookings: [],
      total: 0,
      message: error.message
    };
  }
}


function deleteAdminBooking(token, bookingId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // 1. ตรวจสอบสิทธิ์การลบข้อมูลการจอง
    const admin = requireAdminPermission_(
      token,
      'booking.delete'
    );

    const id = String(bookingId || '').trim();

    if (!id) {
      throw new Error('ไม่พบรหัสการจอง');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const archiveSheet = ss.getSheetByName('ประวัติการจอง');

    if (!bookingSheet || !archiveSheet) {
      throw new Error('ไม่พบชีตข้อมูลการจองหรือประวัติการจอง');
    }

    if (bookingSheet.getLastRow() < 2) {
      throw new Error('ไม่พบรายการจอง');
    }

    // 2. ค้นหารายการจากรหัสการจอง
    const lastRow = bookingSheet.getLastRow();

    const rows = bookingSheet.getRange(
  2, 1, lastRow - 1, 15
).getValues();

   
    let targetRow = 0;
    let targetData = null;
    const matchingBookings = [];

    rows.forEach(function(row, index) {
      if (String(row[1] || '').trim() === id) {
        matchingBookings.push({
          rowNumber: index + 2,
          data: row
        });
      }
    });

    if (matchingBookings.length === 0) {
      throw new Error('ไม่พบรายการจองรหัส ' + id);
    }

    // ป้องกันการลบผิดรายการเมื่อพบรหัสซ้ำในต้นฉบับ
    if (matchingBookings.length > 1) {
      throw new Error(
        'พบรหัสการจองซ้ำในชีตข้อมูลการจอง: ' +
        id +
        ' กรุณาตรวจสอบข้อมูลก่อนลบ'
      );
    }

    targetRow = matchingBookings[0].rowNumber;
    targetData = matchingBookings[0].data;

    // 3. สำรองข้อมูลและตรวจสอบความถูกต้อง
    const archiveResult = archiveBookingRows_([targetData]);

    if (
      !archiveResult ||
      archiveResult.verified !== 1
    ) {
      throw new Error('ไม่สามารถยืนยันข้อมูลสำรองได้ จึงยกเลิกการลบ');
    }

    // 4. บันทึกวันที่และเวลาที่สำรอง
    // คอลัมน์ O = วันที่สำรอง
    archiveSheet.getRange(1, 15).setValue('วันที่สำรอง');

    const archiveLastRow = archiveSheet.getLastRow();

    if (archiveLastRow < 2) {
      throw new Error('ไม่พบข้อมูลที่สำรองไว้');
    }

    
    const archiveRows = archiveSheet.getRange(
  2, 1, archiveLastRow - 1, 16
).getValues();

    // เปรียบเทียบข้อมูลให้ครบทั้ง 14 คอลัมน์
    function normalizeArchiveValue(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return 'DATE:' + Utilities.formatDate(
          value,
          'Asia/Vientiane',
          "yyyy-MM-dd'T'HH:mm:ss.SSS"
        );
      }

      if (value === null || value === '') {
        return '';
      }

      return typeof value + ':' + String(value);
    }

    let archiveRow = 0;

    for (let i = 0; i < archiveRows.length; i++) {
      const archivedData = archiveRows[i];

      if (String(archivedData[1] || '').trim() !== id) {
        continue;
      }

      let isMatching = true;

      // ตรวจสอบข้อมูลเดิม A:N
for (let col = 0; col < 14; col++) {
  if (
    normalizeArchiveValue(archivedData[col]) !==
    normalizeArchiveValue(targetData[col])
  ) {
    isMatching = false;
    break;
  }
}

// ตรวจสอบชื่อทีมจากคอลัมน์ P ของประวัติ
if (isMatching) {
  const originalTeam = targetData.length >= 15
    ? targetData[14]
    : '';

  const archivedTeam = archivedData[15];

  if (
    normalizeArchiveValue(originalTeam) !==
    normalizeArchiveValue(archivedTeam)
  ) {
    isMatching = false;
  }
}

      if (isMatching) {
        archiveRow = i + 2;
        break;
      }
    }


    if (!archiveRow) {
      throw new Error('ไม่พบรายการในชีตประวัติการจอง');
    }

    const archivedAt = archiveSheet
      .getRange(archiveRow, 15)
      .getValue();

    if (!archivedAt) {
      archiveSheet.getRange(archiveRow, 15)
        .setValue(new Date());
    }

    SpreadsheetApp.flush();

    // 5. ลบต้นฉบับหลังจากสำรองสำเร็จเท่านั้น
    bookingSheet.deleteRow(targetRow);

    SpreadsheetApp.flush();

    return {
      success: true,
      bookingId: id,
      message: 'สำรองข้อมูลและลบรายการจองเรียบร้อยแล้ว'
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };

  } finally {

    if (lock.hasLock()) {
      lock.releaseLock();
    }

  }
}


/**
 * ลบประวัติการจองที่สำรองไว้ครบ 15 วัน
 * ใช้วันที่สำรองจากคอลัมน์ O
 */
function cleanupBookingArchiveAfter15Days() {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประวัติการจอง');

    if (!sheet) {
      throw new Error('ไม่พบชีตประวัติการจอง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return 'ไม่มีประวัติการจองให้ตรวจสอบ';
    }

    // อ่านวันที่สำรองจากคอลัมน์ O
    const archivedDates = sheet.getRange(
      2, 15, lastRow - 1, 1
    ).getValues();

    const now = new Date();
    const retentionMs = 15 * 24 * 60 * 60 * 1000;

    const rowsToDelete = [];

    archivedDates.forEach(function(row, index) {
      const archivedAt = row[0];

      // ไม่ลบรายการที่ไม่มีวันที่สำรอง
      if (
        !(archivedAt instanceof Date) ||
        isNaN(archivedAt.getTime())
      ) {
        return;
      }

      // ลบเมื่อครบ 15 วันจริง
      if (now.getTime() - archivedAt.getTime() >= retentionMs) {
        rowsToDelete.push(index + 2);
      }
    });

    // ลบจากล่างขึ้นบน
    rowsToDelete.reverse().forEach(function(rowNumber) {
      sheet.deleteRow(rowNumber);
    });

    SpreadsheetApp.flush();

    return 'ลบประวัติการจองที่ครบ 15 วันแล้ว จำนวน ' +
      rowsToDelete.length + ' รายการ';

  } catch (error) {

    throw new Error(
      'ลบประวัติการจองไม่สำเร็จ: ' + error.message
    );

  } finally {

    if (lock.hasLock()) {
      lock.releaseLock();
    }

  }
}


/**
 * ติดตั้ง Trigger ลบประวัติการจองอัตโนมัติ
 * ทำงานวันละครั้ง เวลาประมาณ 02:00 น.
 */
function installBookingArchiveCleanupTrigger() {

  const triggers = ScriptApp.getProjectTriggers();

  // ป้องกันการสร้าง Trigger ซ้ำ
  triggers.forEach(function(trigger) {
    if (
      trigger.getHandlerFunction() ===
      'cleanupBookingArchiveAfter15Days'
    ) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('cleanupBookingArchiveAfter15Days')
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();

  return 'ติดตั้งระบบลบประวัติการจองอัตโนมัติเรียบร้อยแล้ว';
}


// ==========================================
// ลบรอบเดินรถโดยแอดมินและคนขับ
// แอดมิน: ลบรอบประจำและรอบพิเศษ
// คนขับ: ลบได้เฉพาะรอบพิเศษ
// ป้องกันการลบที่กระทบประวัติการจองและมอบหมายรถ
// ==========================================

// ==========================================
// EMERGENCY TRIP CANCELLATION
// ยกเลิกรอบฉุกเฉินเฉพาะวันที่
// ==========================================

// สร้างหรือเรียกใช้ชีตประวัติการยกเลิกรอบฉุกเฉิน
function getEmergencyTripCancellationSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = 'ประวัติการยกเลิกรอบฉุกเฉิน';

  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 12).setValues([[
      'วันที่บันทึก',
      'วันที่เดินทาง',
      'ประเภทรอบ',
      'รหัสรอบ',
      'ชื่อรอบ',
      'ผู้สร้างรอบ',
      'ประเภทผู้ยกเลิก',
      'บัญชีผู้ยกเลิก',
      'เหตุผล',
      'จำนวนการจองที่ยกเลิก',
      'จำนวนรายการมอบหมายที่ยกเลิก',
      'สถานะ'
    ]]);

    sheet.setFrozenRows(1);

    sheet.getRange(1, 1, 1, 12)
      .setFontWeight('bold')
      .setBackground('#FCE4D6')
      .setWrap(true);
  }

  return sheet;
}


// แปลงวันที่ให้เป็น yyyy-MM-dd
function formatEmergencyTripDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      'Asia/Vientiane',
      'yyyy-MM-dd'
    );
  }

  return String(value || '').trim();
}


// ตรวจสอบว่ารอบถูกยกเลิกฉุกเฉินในวันที่ระบุหรือไม่

function isEmergencyTripCancelled_(type, tripId, travelDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sheet = ss.getSheetByName(
    'ประวัติการยกเลิกรอบฉุกเฉิน'
  );

  if (!sheet || sheet.getLastRow() < 2) {
    return false;
  }

  const rows = sheet.getRange(
    2,
    1,
    sheet.getLastRow() - 1,
    12
  ).getValues();

  return rows.some(function(row) {
    // รองรับประวัติเดิม 10 คอลัมน์
    const legacyStatus = String(
      row[9] || ''
    ).trim();

    // รองรับประวัติใหม่ 12 คอลัมน์
    const currentStatus = String(
      row[11] || ''
    ).trim();

    return (
      formatEmergencyTripDate_(row[1]) === travelDate &&
      String(row[2] || '').trim() === type &&
      String(row[3] || '').trim() === tripId &&
      (
        legacyStatus === 'ยกเลิกแล้ว' ||
        currentStatus === 'ยกเลิกแล้ว'
      )
    );
  });
}



// ปิดการลบถาวรแบบเดิม เพื่อป้องกันการลบข้อมูลย้อนหลัง

// ==========================================
// EMERGENCY TRIP CANCELLATION
// ยกเลิกรอบรถเฉพาะวันที่ โดยเก็บข้อมูลเดิมไว้
// ==========================================


// ==========================================
// EMERGENCY TRIP CANCELLATION
// ยกเลิกรอบรถเฉพาะวันที่ โดยเก็บข้อมูลเดิมไว้
// ไม่ต้องกรอกเหตุผล
// ==========================================

function emergencyCancelTrip(token, type, tripId, travelDate) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // 1. ตรวจสอบผู้ใช้งานและสิทธิ์
    const adminIdentity = checkAdminIdentity_(token);
    const isAdmin = !!(
      adminIdentity &&
      adminIdentity.success
    );

    const driver = isAdmin
      ? null
      : checkDriverSession(token);

    const isDriver = !!(
      driver &&
      driver.success
    );

    if (isAdmin) {
      requireAdminPermission_(token, 'trip.delete');
    } else if (!isDriver) {
      throw new Error('กรุณาเข้าสู่ระบบก่อนยกเลิกรอบรถ');
    }

    // 2. ตรวจสอบข้อมูลที่ได้รับ
    type = String(type || '').trim();
    tripId = String(tripId || '').trim();
    travelDate = String(travelDate || '').trim();

    if (!['regular', 'special'].includes(type)) {
      throw new Error('ประเภทของรอบรถไม่ถูกต้อง');
    }

    if (!tripId) {
      throw new Error('ไม่พบรหัสรอบรถ');
    }

    const dateMatch = travelDate.match(
      /^(\d{4})-(\d{2})-(\d{2})$/
    );

    if (!dateMatch) {
      throw new Error('กรุณาระบุวันที่เดินทางให้ถูกต้อง');
    }

    const year = Number(dateMatch[1]);
    const month = Number(dateMatch[2]);
    const day = Number(dateMatch[3]);

    const travelDateObject = new Date(
      year,
      month - 1,
      day
    );

    if (
      travelDateObject.getFullYear() !== year ||
      travelDateObject.getMonth() !== month - 1 ||
      travelDateObject.getDate() !== day
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }

    const today = Utilities.formatDate(
      new Date(),
      'Asia/Vientiane',
      'yyyy-MM-dd'
    );

    if (travelDate < today) {
      throw new Error(
        'ไม่สามารถยกเลิกรอบของวันที่ผ่านมาแล้วได้'
      );
    }

    // 3. เปิดชีตที่เกี่ยวข้อง
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const tripSheet = ss.getSheetByName(
      type === 'regular' ? 'รอบเดินรถ' : 'รอบพิเศษ'
    );

    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const alertSheet = ss.getSheetByName('การแจ้งเตือน');

    if (
      !tripSheet ||
      !bookingSheet ||
      !assignmentSheet ||
      !alertSheet
    ) {
      throw new Error(
        'ไม่พบชีตข้อมูลที่จำเป็นสำหรับยกเลิกรอบฉุกเฉิน'
      );
    }

    // 4. ค้นหารอบรถ
    const tripRows = tripSheet.getDataRange().getValues();

    let tripRow = null;

    for (let i = 1; i < tripRows.length; i++) {
      if (
        String(tripRows[i][0] || '').trim() !== tripId
      ) {
        continue;
      }

      if (type === 'special') {
        const savedDate = formatEmergencyTripDate_(
          tripRows[i][1]
        );

        if (savedDate !== travelDate) {
          continue;
        }
      }

      tripRow = tripRows[i];
      break;
    }

    if (!tripRow) {
      throw new Error(
        'ไม่พบรอบรถที่ตรงกับรหัสและวันที่เลือก'
      );
    }

    // 5. ตรวจสอบวันที่ของรอบประจำ
    if (type === 'regular') {
      if (Number(tripRow[1]) !== travelDateObject.getDay()) {
        throw new Error(
          'วันที่เลือกไม่ตรงกับวันประจำของรอบนี้'
        );
      }
    }

    // 6. ตรวจสอบเจ้าของรอบสำหรับคนขับ
    if (isDriver) {
      if (!isDriverTripOwner_(tripRow, type, driver)) {
        throw new Error(
          'คุณไม่มีสิทธิ์ยกเลิกรอบนี้ เนื่องจากไม่ได้เป็นผู้สร้างรอบ'
        );
      }
    }

    // 7. ป้องกันการยกเลิกรอบเดิมซ้ำ
    if (
      isEmergencyTripCancelled_(
        type,
        tripId,
        travelDate
      )
    ) {
      throw new Error(
        'รอบรถนี้ถูกยกเลิกในวันที่เลือกไปแล้ว'
      );
    }

    const tripName = String(
      type === 'regular'
        ? tripRow[3]
        : tripRow[2]
    ).trim();

    const ownerColumnIndex =
      type === 'regular' ? 13 : 12;

    const ownerUsername = String(
      tripRow[ownerColumnIndex] || ''
    ).trim();

    // 8. ยกเลิกเฉพาะรายการจองของรอบและวันที่เลือก
    // เก็บข้อมูลการจองเดิมไว้ ไม่ลบแถว
    const bookingLastRow = bookingSheet.getLastRow();

    let cancelledBookingCount = 0;

    if (bookingLastRow >= 2) {
      const bookingRows = bookingSheet.getRange(
        2, 1, bookingLastRow - 1, 14
      ).getValues();

      bookingRows.forEach(function(row, index) {
        const savedDate = formatEmergencyTripDate_(
          row[5]
        );

        const savedTripId = String(
          row[6] || ''
        ).trim();

        const savedStatus = String(
          row[11] || ''
        ).trim();

        if (
          savedDate === travelDate &&
          savedTripId === tripId &&
          savedStatus !== 'ยกเลิก'
        ) {
          bookingSheet.getRange(
            index + 2, 12
          ).setValue('ยกเลิก');

          cancelledBookingCount++;
        }
      });
    }

    // 9. ยกเลิกการมอบหมายรถเฉพาะวันนั้น
    // เก็บข้อมูลเดิมไว้ ไม่ลบแถว
    const assignmentLastRow =
      assignmentSheet.getLastRow();

    let cancelledAssignmentCount = 0;

    if (assignmentLastRow >= 2) {
      const assignmentRows = assignmentSheet.getRange(
        2, 1, assignmentLastRow - 1, 10
      ).getValues();

      assignmentRows.forEach(function(row, index) {
        const savedDate = formatEmergencyTripDate_(
          row[1]
        );

        const savedTripId = String(
          row[2] || ''
        ).trim();

        const savedStatus = String(
          row[8] || ''
        ).trim();

        if (
          savedDate === travelDate &&
          savedTripId === tripId &&
          savedStatus !== 'ยกเลิก' &&
          savedStatus !== 'ยกเลิกฉุกเฉิน'
        ) {
          assignmentSheet.getRange(
            index + 2, 9
          ).setValue('ยกเลิกฉุกเฉิน');

          cancelledAssignmentCount++;
        }
      });
    }

    // 10. บันทึกประวัติ 12 คอลัมน์
    const historySheet =
      getEmergencyTripCancellationSheet_();

    const actorType = isAdmin
      ? 'แอดมิน'
      : 'คนขับ';

    const actorUsername = isAdmin
      ? String(
          adminIdentity.username ||
          (adminIdentity.user && adminIdentity.user.username) ||
          'ADMIN'
        ).trim()
      : String(driver.username || '').trim();

    historySheet.appendRow([
      new Date(),
      travelDate,
      type,
      tripId,
      tripName,
      ownerUsername || 'ไม่พบข้อมูลผู้สร้าง',
      actorType,
      actorUsername,
      '',
      cancelledBookingCount,
      cancelledAssignmentCount,
      'ยกเลิกแล้ว'
    ]);

    // 11. แจ้งเตือนผู้ดูแลให้ติดต่อลูกค้าที่ได้รับผลกระทบ
    const alertId =
      'EC-' +
      Utilities.getUuid()
        .replace(/-/g, '')
        .substring(0, 12)
        .toUpperCase();

    alertSheet.appendRow([
      alertId,
      travelDate,
      tripId,
      tripName,
      'ยกเลิกรอบฉุกเฉิน',
      'ผู้ยกเลิก: ' + actorUsername +
        ' | กรุณาติดต่อผู้โดยสารที่ได้รับผลกระทบ',
      cancelledBookingCount,
      '',
      'รอดำเนินการ'
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      tripId: tripId,
      travelDate: travelDate,
      cancelledBookingCount: cancelledBookingCount,
      cancelledAssignmentCount: cancelledAssignmentCount,
      message:
        'ยกเลิกรอบรถเรียบร้อยแล้ว' +
        ' ยกเลิกการจอง ' + cancelledBookingCount +
        ' รายการ และยกเลิกการมอบหมายรถ ' +
        cancelledAssignmentCount + ' รายการ'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



// ป้องกันการใช้คำสั่งลบรอบแบบเดิม
// ระบบใหม่ต้องใช้ emergencyCancelTrip เท่านั้น

// ==========================================
// ลบรอบรถออกจากระบบจริง
// ลบเฉพาะข้อมูลต้นทางของรอบ
// ไม่ลบข้อมูลการจองและประวัติย้อนหลัง
// ==========================================
function deleteTripSchedule(token, type, tripId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // 1. ตรวจสอบสิทธิ์แอดมิน
    requireAdminPermission_(token, 'trip.delete');

    // 2. ตรวจสอบข้อมูลที่ส่งมา
    type = String(type || '').trim();
    tripId = String(tripId || '').trim();

    if (!['regular', 'special'].includes(type)) {
      throw new Error('ประเภทของรอบรถไม่ถูกต้อง');
    }

    if (!tripId) {
      throw new Error('ไม่พบรหัสรอบรถที่ต้องการลบ');
    }

    // 3. เลือกชีตตามประเภทรอบ
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheetName = type === 'regular'
      ? 'รอบเดินรถ'
      : 'รอบพิเศษ';

    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      throw new Error('ไม่พบชีต ' + sheetName);
    }

    // 4. ค้นหารหัสรอบในชีต
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบข้อมูลรอบรถที่ต้องการลบ');
    }

    const tripIds = sheet
      .getRange(2, 1, lastRow - 1, 1)
      .getDisplayValues()
      .flat()
      .map(id => String(id || '').trim());

    const matchedRows = [];

    tripIds.forEach((id, index) => {
      if (id === tripId) {
        matchedRows.push(index + 2);
      }
    });

    if (matchedRows.length === 0) {
      throw new Error('ไม่พบรอบรถรหัส ' + tripId);
    }

    if (matchedRows.length > 1) {
      throw new Error(
        'พบรหัสรอบซ้ำในชีต กรุณาตรวจสอบข้อมูลก่อนลบ'
      );
    }

    // 5. ลบแถวรอบรถออกจากชีตจริง
    sheet.deleteRow(matchedRows[0]);

    SpreadsheetApp.flush();

    return {
      success: true,
      tripId: tripId,
      type: type,
      message: 'ลบรอบรถ ' + tripId + ' ออกจากระบบเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



// ==========================================
// ADMIN : จัดการรายการมอบหมายรถ
// ==========================================

// ดึงข้อมูลทั้งหมดสำหรับหน้าแอดมิน
function getAdminAssignmentManagementData(token) {
  try {
    // ตรวจสอบสิทธิ์ดูข้อมูลการมอบหมายรถ
    const admin = requireAdminPermission_(
      token,
      'assignment.view'
    );
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');
    const driverSheet = ss.getSheetByName('บัญชีคนขับ');

    if (!assignmentSheet || !vehicleSheet || !driverSheet) {
      throw new Error('ไม่พบชีตข้อมูลมอบหมายรถ รถ หรือบัญชีคนขับ');
    }

    function formatDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(value, timezone, 'yyyy-MM-dd');
      }
      return String(value || '').trim();
    }

    function formatTime(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(value, timezone, 'HH:mm');
      }

      if (typeof value === 'number') {
        const minutes = Math.round(value * 1440) % 1440;
        return String(Math.floor(minutes / 60)).padStart(2, '0') +
          ':' + String(minutes % 60).padStart(2, '0');
      }

      return String(value || '').trim();
    }

    const vehicles = vehicleSheet.getDataRange().getValues()
      .slice(1)
      .filter(row => row[0])
      .map(row => ({
        vehicleId: String(row[0]).trim(),
        plate: String(row[1] || '').trim(),
        status: String(row[4] || '').trim()
      }));

    const drivers = driverSheet.getDataRange().getValues()
      .slice(1)
      .filter(row =>
        row[0] &&
        String(row[5]).trim() === 'เปิดใช้งาน'
      )
      .map(row => ({
        username: String(row[0]).trim(),
        driverName: String(row[3] || '').trim(),
        vehicleId: String(row[4] || '').trim()
      }));

    const assignments = assignmentSheet.getDataRange().getValues()
      .slice(1)
      .filter(row => row[0])
      .map(row => ({
        assignmentId: String(row[0]).trim(),
        date: formatDate(row[1]),
        tripId: String(row[2] || '').trim(),
        tripName: String(row[3] || '').trim(),
        vehicleId: String(row[4] || '').trim(),
        driverName: String(row[5] || '').trim(),
        departure: formatTime(row[6]),
        arrival: formatTime(row[7]),
        status: String(row[8] || '').trim(),
        note: String(row[9] || '').trim()
      }))
      .reverse();

    return {
      success: true,
      assignments: assignments,
      vehicles: vehicles,
      drivers: drivers,
      message: 'โหลดข้อมูลการมอบหมายรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ==========================================
// ADMIN : ประวัติการเดินทาง
// ==========================================

function getAdminTravelHistory(token) {
  try {
    // ตรวจสอบสิทธิ์ดูประวัติการเดินทาง
    const admin = requireAdminPermission_(
      token,
      'history.view'
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประวัติการเดินทาง');
    const timezone = 'Asia/Vientiane';

    if (!sheet) {
      throw new Error('ไม่พบชีตประวัติการเดินทาง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
        success: true,
        history: [],
        total: 0,
        message: 'ยังไม่มีประวัติการเดินทาง'
      };
    }

    // อ่านข้อมูลประวัติทั้ง 12 คอลัมน์
    const rows = sheet.getRange(
      2, 1, lastRow - 1, 12
    ).getValues();

    function formatDate(value) {
      if (value instanceof Date && !isNaN(value.getTime())) {
        return Utilities.formatDate(
          value,
          timezone,
          'yyyy-MM-dd'
        );
      }

      return String(value || '').trim();
    }

    const history = rows
      .map((row, index) => ({
        rowNumber: index + 2,
        assignmentId: String(row[0] || '').trim(),
        travelDate: formatDate(row[1]),
        tripType: String(row[2] || '').trim(),
        tripId: String(row[3] || '').trim(),
        tripName: String(row[4] || '').trim(),
        driverName: String(row[5] || '').trim(),
        direction: String(row[6] || '').trim(),
        passengerCount: Number(row[7]) || 0,
        passengerNames: String(row[8] || '').trim()
      }))
      .filter(item =>
        item.assignmentId && item.travelDate
      )
      .sort((a, b) => {
        if (a.travelDate !== b.travelDate) {
          return b.travelDate.localeCompare(a.travelDate);
        }

        return b.rowNumber - a.rowNumber;
      })
      .map(item => ({
        assignmentId: item.assignmentId,
        travelDate: item.travelDate,
        tripType: item.tripType,
        tripName: item.tripName,
        driverName: item.driverName,
        direction: item.direction,
        passengerCount: item.passengerCount,
        passengerNames: item.passengerNames
      }));

    return {
      success: true,
      history: history,
      total: history.length,
      message: 'โหลดประวัติการเดินทางเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      history: [],
      total: 0,
      message: error.message
    };
  }
}


// บันทึกการมอบหมายรถโดยแอดมิน
function saveAdminAssignment(token, data) {
  return saveOrUpdateAdminAssignment_(token, data, false);
}


// แก้ไขการมอบหมายรถโดยแอดมิน
function updateAdminAssignment(token, data) {
  return saveOrUpdateAdminAssignment_(token, data, true);
}


// ฟังก์ชันกลางสำหรับเพิ่มและแก้ไขรายการมอบหมายรถ
function saveOrUpdateAdminAssignment_(token, data, isUpdate) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // ตรวจสอบสิทธิ์เพิ่มและแก้ไขการมอบหมายรถ
    const admin = requireAdminPermission_(
      token,
      'assignment.manage'
    );

    if (!data) {
      throw new Error('ไม่พบข้อมูลการมอบหมายรถ');
    }

    const assignmentId = String(data.assignmentId || '').trim();
    const date = String(data.date || '').trim();
    const tripId = String(data.tripId || '').trim();
    const vehicleId = String(data.vehicleId || '').trim();
    const driverName = String(data.driverName || '').trim();
    const departure = String(data.departure || '').trim();
    const arrival = String(data.arrival || '').trim();
    const note = String(data.note || '').trim();

    if (isUpdate && !assignmentId) {
      throw new Error('ไม่พบรหัสรายการมอบหมายรถ');
    }

    if (!date || !tripId || !vehicleId || !driverName ||
        !departure || !arrival) {
      throw new Error('กรุณากรอกข้อมูลให้ครบทุกช่อง');
    }

    if (note.length > 500) {
      throw new Error('หมายเหตุยาวเกิน 500 ตัวอักษร');
    }

    const dateMatch = date.match(/^(\d{4})-(\d{2})-(\d{2})$/);

    if (!dateMatch) {
      throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
    }

    const year = Number(dateMatch[1]);
    const month = Number(dateMatch[2]);
    const day = Number(dateMatch[3]);

    const selectedDate = new Date(year, month - 1, day);

    if (
      selectedDate.getFullYear() !== year ||
      selectedDate.getMonth() !== month - 1 ||
      selectedDate.getDate() !== day
    ) {
      throw new Error('วันที่เดินทางไม่ถูกต้อง');
    }

    function timeToMinutes(value) {
      const match = String(value).match(/^([01]\d|2[0-3]):([0-5]\d)$/);

      if (!match) return null;

      return Number(match[1]) * 60 + Number(match[2]);
    }

    const startMinutes = timeToMinutes(departure);
    const endMinutes = timeToMinutes(arrival);

    if (startMinutes === null || endMinutes === null) {
      throw new Error('รูปแบบเวลาไม่ถูกต้อง กรุณาใช้ HH:mm');
    }

    if (endMinutes <= startMinutes) {
      throw new Error('เวลาถึงต้องอยู่หลังเวลาออกเดินทาง');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');
    const driverSheet = ss.getSheetByName('บัญชีคนขับ');
    const regularSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');

    if (!assignmentSheet || !vehicleSheet || !driverSheet ||
        !regularSheet || !specialSheet) {
      throw new Error('ไม่พบชีตข้อมูลที่จำเป็น');
    }

    // ตรวจสอบรอบประจำหรือรอบพิเศษ
    const weekday = selectedDate.getDay();
    let tripName = '';

    const regularRows = regularSheet.getDataRange().getValues();

    const regularTrip = regularRows.find((row, index) =>
      index > 0 &&
      String(row[0]).trim() === tripId &&
      Number(row[1]) === weekday &&
      String(row[11]).trim() === 'เปิดใช้งาน'
    );

    if (regularTrip) {
      tripName = String(regularTrip[3]).trim();

    } else {
      const specialRows = specialSheet.getDataRange().getValues();

      const specialTrip = specialRows.find((row, index) => {
        if (index === 0) return false;

        const savedDate = row[1] instanceof Date
          ? Utilities.formatDate(row[1], 'Asia/Vientiane', 'yyyy-MM-dd')
          : String(row[1] || '').trim();

        return (
          String(row[0]).trim() === tripId &&
          savedDate === date &&
          String(row[10]).trim() === 'เปิดใช้งาน'
        );
      });

      if (!specialTrip) {
        throw new Error('ไม่พบรอบรถที่เลือก หรือรอบนี้ไม่ได้เปิดใช้งาน');
      }

      tripName = String(specialTrip[2]).trim();
    }

    // ตรวจสอบรถ
    const vehicleRows = vehicleSheet.getDataRange().getValues();

    const vehicle = vehicleRows.slice(1).find(row =>
      String(row[0]).trim() === vehicleId &&
      String(row[4]).trim() === 'เปิดใช้งาน'
    );

    if (!vehicle) {
      throw new Error('รถคันนี้ไม่มีอยู่หรือไม่ได้เปิดใช้งาน');
    }

    // ตรวจสอบคนขับ
    const driverRows = driverSheet.getDataRange().getValues();

    const driver = driverRows.slice(1).find(row =>
      String(row[3]).trim() === driverName &&
      String(row[5]).trim() === 'เปิดใช้งาน'
    );

    if (!driver) {
      throw new Error('ไม่พบคนขับหรือบัญชีคนขับไม่ได้เปิดใช้งาน');
    }

    // อ่านรายการมอบหมายเดิม
    const lastRow = assignmentSheet.getLastRow();

    const rows = lastRow >= 2
      ? assignmentSheet.getRange(2, 1, lastRow - 1, 10).getValues()
      : [];

    function formatSavedDate(value) {
      if (value instanceof Date) {
        return Utilities.formatDate(value, 'Asia/Vientiane', 'yyyy-MM-dd');
      }
      return String(value || '').trim();
    }

    function savedTimeToMinutes(value) {
      if (value instanceof Date) {
        return Number(Utilities.formatDate(value, 'Asia/Vientiane', 'H')) * 60 +
          Number(Utilities.formatDate(value, 'Asia/Vientiane', 'm'));
      }

      return timeToMinutes(String(value || '').trim());
    }

    // ตรวจสอบว่ารายการที่กำลังแก้ไขมีอยู่จริง
    let targetRow = 0;

    if (isUpdate) {
      const index = rows.findIndex(row =>
        String(row[0]).trim() === assignmentId
      );

      if (index === -1) {
        throw new Error('ไม่พบรายการมอบหมายรถที่ต้องการแก้ไข');
      }

      targetRow = index + 2;
    }

    // ตรวจสอบรายการซ้ำและเวลาทับซ้อน
    rows.forEach((row, index) => {
      if (isUpdate && index + 2 === targetRow) return;

      if (
        formatSavedDate(row[1]) !== date ||
        String(row[8]).trim() !== 'เปิดใช้งาน'
      ) {
        return;
      }

      const oldStart = savedTimeToMinutes(row[6]);
      const oldEnd = savedTimeToMinutes(row[7]);

      if (oldStart === null || oldEnd === null) {
        throw new Error('พบข้อมูลเวลาเดิมไม่ถูกต้องในชีตมอบหมายรถ');
      }

      const overlap = startMinutes < oldEnd && oldStart < endMinutes;

      if (!overlap) return;

      if (String(row[4]).trim() === vehicleId) {
        throw new Error('รถคันนี้มีรอบเดินรถในช่วงเวลาดังกล่าวแล้ว');
      }

      if (String(row[5]).trim() === driverName) {
        throw new Error('คนขับคนนี้มีรอบเดินรถอื่นในช่วงเวลาดังกล่าวแล้ว');
      }
    });

    const values = [
      isUpdate
        ? assignmentId
        : 'AS-' + Utilities.getUuid().replace(/-/g, '').substring(0, 12).toUpperCase(),
      selectedDate,
      tripId,
      tripName,
      vehicleId,
      driverName,
      departure,
      arrival,
      'เปิดใช้งาน',
      note
    ];

    if (isUpdate) {
      assignmentSheet.getRange(targetRow, 1, 1, 10).setValues([values]);
    } else {
      assignmentSheet.appendRow(values);
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      assignmentId: values[0],
      message: isUpdate
        ? 'แก้ไขการมอบหมายรถเรียบร้อยแล้ว'
        : 'บันทึกการมอบหมายรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ลบรายการมอบหมายรถโดยแอดมิน
function deleteAdminAssignment(token, assignmentId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    // ตรวจสอบสิทธิ์ลบรายการมอบหมายรถ
    const admin = requireAdminPermission_(
      token,
      'assignment.delete'
    );

    const id = String(assignmentId || '').trim();

    if (!id) {
      throw new Error('ไม่พบรหัสรายการมอบหมายรถ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('มอบหมายรถ');

    if (!sheet) {
      throw new Error('ไม่พบชีตมอบหมายรถ');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่มีรายการมอบหมายรถ');
    }

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    const matches = [];

    ids.forEach((row, index) => {
      if (String(row[0]).trim() === id) {
        matches.push(index + 2);
      }
    });

    if (matches.length === 0) {
      throw new Error('ไม่พบรายการมอบหมายรถที่ต้องการลบ');
    }

    if (matches.length > 1) {
      throw new Error('พบรหัสรายการมอบหมายซ้ำ กรุณาตรวจสอบข้อมูลก่อนลบ');
    }

    // ลบเฉพาะแถวในชีตมอบหมายรถ
    // ไม่ลบข้อมูลการจอง ประวัติการเดินทาง หรือข้อมูลรถ
    sheet.deleteRow(matches[0]);

    SpreadsheetApp.flush();

    return {
      success: true,
      assignmentId: id,
      message: 'ลบรายการมอบหมายรถเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// ระบบประกาศข่าวสาร
// ==========================================

// โหลดประกาศล่าสุดสำหรับแสดงในหน้าจอง

function getCurrentAnnouncement(token) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประกาศข่าวสาร');

    if (!sheet) {
      throw new Error('ไม่พบชีตประกาศข่าวสาร');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
        success: true,
        announcements: [],
        announcement: null
      };
    }

    const rows = sheet.getRange(
      2, 1, lastRow - 1, 7
    ).getValues();

    const announcements = [];

    for (let i = rows.length - 1; i >= 0; i--) {
      const row = rows[i];

      if (String(row[5]).trim() === 'แสดงอยู่') {
        announcements.push({
          id: String(row[0]),
          message: String(row[1]),
          author: String(row[2]),
          authorType: String(row[3]),
          date: row[4] instanceof Date
            ? Utilities.formatDate(
                row[4],
                'Asia/Vientiane',
                'dd/MM/yyyy HH:mm'
              )
            : String(row[4]),
          ownerId: String(row[6] || '')
        });
      }
    }

    return {
      success: true,
      announcements: announcements,
      // เก็บค่าเดิมไว้ชั่วคราว เพื่อไม่ให้หน้าเว็บเดิมเสียทันที
      announcement: announcements.length > 0
        ? announcements[0]
        : null
    };

  } catch (error) {
    return {
      success: false,
      message: error.message,
      announcements: [],
      announcement: null
    };
  }
}



// บันทึกประกาศโดยแอดมินหรือคนขับ

function saveAnnouncement(token, message) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    message = String(message || '').trim();

    if (!message) {
      throw new Error('กรุณากรอกข้อความประกาศ');
    }

    if (message.length > 1000) {
      throw new Error('ข้อความประกาศต้องไม่เกิน 1,000 ตัวอักษร');
    }

    let author = '';
    let authorType = '';
    let ownerId = '';

    // ตรวจสอบว่าเป็น Super Admin หรือ Sub Admin
    const adminIdentity = checkAdminIdentity_(token);

    if (adminIdentity && adminIdentity.success) {

      // ตรวจสอบสิทธิ์เพิ่มและแก้ไขประกาศ
      const admin = requireAdminPermission_(
        token,
        'announcement.manage'
      );

      author = admin.adminName;
      authorType = 'แอดมิน';
      ownerId = 'ADMIN';

   } else {
      // ตรวจสอบว่าเป็นคนขับหรือไม่
      const driver = checkDriverSession(token);

      if (!driver || !driver.success) {
        throw new Error('กรุณาเข้าสู่ระบบก่อนประกาศข่าวสาร');
      }

      if (!driver.username) {
        throw new Error('ไม่พบรหัสบัญชีคนขับ กรุณาออกจากระบบแล้วเข้าสู่ระบบใหม่');
      }

      author = driver.driverName;
      authorType = 'คนขับ';
      ownerId = 'DRIVER:' + driver.username;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประกาศข่าวสาร');

    if (!sheet) {
      throw new Error('ไม่พบชีตประกาศข่าวสาร');
    }

    // ลบประกาศเก่าของเจ้าของคนนี้เท่านั้น
    const lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      const rows = sheet.getRange(
        2, 1, lastRow - 1, 7
      ).getValues();

      const rowsToDelete = [];

      rows.forEach((row, index) => {
        if (String(row[6]).trim() === ownerId) {
          rowsToDelete.push(index + 2);
        }
      });

      // ลบจากล่างขึ้นบน ป้องกันเลขแถวเลื่อน
      rowsToDelete.reverse().forEach(rowNumber => {
        sheet.deleteRow(rowNumber);
      });
    }

    const announcementId =
      'ANN-' + Utilities.getUuid().replace(/-/g, '').substring(0, 12);

    sheet.appendRow([
      announcementId,
      message,
      author,
      authorType,
      new Date(),
      'แสดงอยู่',
      ownerId
    ]);

    return {
      success: true,
      message: 'ประกาศข่าวสารเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}



// ล้างประกาศที่กำลังแสดงอยู่

function clearAnnouncement(token) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์ Super Admin / Sub Admin
    const adminIdentity = checkAdminIdentity_(token);

    let isAdmin = false;

    if (adminIdentity && adminIdentity.success) {
      requireAdminPermission_(
        token,
        'announcement.delete'
      );

      isAdmin = true;
    }

    let ownerId = '';

    if (!isAdmin) {
      const driver = checkDriverSession(token);

      if (!driver || !driver.success || !driver.username) {
        throw new Error('กรุณาเข้าสู่ระบบก่อนล้างประกาศ');
      }

      ownerId = 'DRIVER:' + driver.username;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประกาศข่าวสาร');

    if (!sheet) {
      throw new Error('ไม่พบชีตประกาศข่าวสาร');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
        success: true,
        message: 'ไม่มีประกาศที่ต้องล้าง'
      };
    }

    const rows = sheet.getRange(
      2, 1, lastRow - 1, 7
    ).getValues();

    const rowsToDelete = [];

    rows.forEach(function(row, index) {
      const isShowing =
        String(row[5]).trim() === 'แสดงอยู่';

      const isOwner =
        String(row[6]).trim() === ownerId;

      if (isShowing && (isAdmin || isOwner)) {
        rowsToDelete.push(index + 2);
      }
    });

    // ลบจากล่างขึ้นบน
    rowsToDelete.reverse().forEach(function(rowNumber) {
      sheet.deleteRow(rowNumber);
    });

    return {
      success: true,
      message: rowsToDelete.length > 0
        ? 'ลบประกาศเรียบร้อยแล้ว'
        : 'ไม่มีประกาศที่กำลังแสดงอยู่'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function deleteAnnouncement(token, announcementId) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    announcementId = String(announcementId || '').trim();

    if (!announcementId) {
      throw new Error('ไม่พบรหัสประกาศที่ต้องการลบ');
    }

    // ตรวจสอบสิทธิ์ Super Admin / Sub Admin
    const adminIdentity = checkAdminIdentity_(token);
    let isAdmin = false;
    let ownerId = '';

    if (adminIdentity && adminIdentity.success) {
      requireAdminPermission_(
        token,
        'announcement.delete'
      );

      isAdmin = true;
    }

    if (!isAdmin) {
      const driver = checkDriverSession(token);

      if (!driver || !driver.success) {
        throw new Error('กรุณาเข้าสู่ระบบก่อนลบประกาศ');
      }

      if (!driver.username) {
        throw new Error('ไม่พบรหัสบัญชีคนขับ กรุณาเข้าสู่ระบบใหม่');
      }

      ownerId = 'DRIVER:' + driver.username;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ประกาศข่าวสาร');

    if (!sheet) {
      throw new Error('ไม่พบชีตประกาศข่าวสาร');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบประกาศที่ต้องการลบ');
    }

    const rows = sheet.getRange(
      2, 1, lastRow - 1, 7
    ).getValues();

    for (let i = rows.length - 1; i >= 0; i--) {
      const row = rows[i];

      if (String(row[0]).trim() === announcementId) {

        // คนขับลบได้เฉพาะประกาศของตัวเอง
        if (!isAdmin && String(row[6]).trim() !== ownerId) {
          throw new Error('คุณไม่มีสิทธิ์ลบประกาศของบัญชีอื่น');
        }

        sheet.deleteRow(i + 2);

        return {
          success: true,
          message: 'ลบประกาศเรียบร้อยแล้ว'
        };
      }
    }

    throw new Error('ไม่พบประกาศนี้ หรือประกาศถูกลบไปแล้ว');

  } catch (error) {
    return {
      success: false,
      message: error.message
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function getMyAnnouncement(token) {
  try {
    // ตรวจสอบ Token ของคนขับ
    const driver = checkDriverSession(token);

    if (!driver || !driver.success || !driver.username) {
      throw new Error('กรุณาเข้าสู่ระบบคนขับใหม่');
    }

    // ดึงประกาศทั้งหมด
    const result = getCurrentAnnouncement();

    if (!result || !result.success) {
      throw new Error(
        result ? result.message : 'ไม่สามารถโหลดประกาศได้'
      );
    }

    // กรองให้เหลือเฉพาะประกาศของบัญชีนี้
    const ownerId = 'DRIVER:' + driver.username;

    const myAnnouncements = (result.announcements || [])
      .filter(item => item.ownerId === ownerId);

    return {
      success: true,
      announcements: myAnnouncements
    };

  } catch (error) {
    return {
      success: false,
      message: error.message,
      announcements: []
    };
  }
}


// ==========================================
// WEEKLY TRIP CALENDAR : ปฏิทินรอบรถรายสัปดาห์
// ==========================================

function getWeeklyTripCalendar(weekOffset) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    const regularSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');
    const assignmentSheet = ss.getSheetByName('มอบหมายรถ');
    const vehicleSheet = ss.getSheetByName('ข้อมูลรถ');

    if (!regularSheet || !specialSheet ||
        !assignmentSheet || !vehicleSheet) {
      throw new Error('ไม่พบชีตข้อมูลที่จำเป็นสำหรับปฏิทิน');
    }

    const regularData = regularSheet.getDataRange().getValues();
    const specialData = specialSheet.getDataRange().getValues();
    const assignmentData = assignmentSheet.getDataRange().getValues();
    const vehicleData = vehicleSheet.getDataRange().getValues();

    // รถที่เปิดใช้งานเท่านั้น
    const activeVehicles = new Set();

    for (let i = 1; i < vehicleData.length; i++) {
      const vehicleId = String(vehicleData[i][0] || '').trim();

      if (
        vehicleId &&
        String(vehicleData[i][4]).trim() === 'เปิดใช้งาน'
      ) {
        activeVehicles.add(vehicleId);
      }
    }

    // แปลงวันที่ให้เป็น yyyy-MM-dd
    function formatCalendarDate(value) {
      if (!value) return '';

      if (value instanceof Date) {
        return Utilities.formatDate(
          value, timezone, 'yyyy-MM-dd'
        );
      }

      const text = String(value).trim();
      const match = text.match(/^(\d{4}-\d{2}-\d{2})/);

      return match ? match[1] : text;
    }

    // สร้างวันที่ 7 วัน เริ่มจากวันอาทิตย์ของสัปดาห์ปัจจุบัน
    const todayText = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    const todayParts = todayText.split('-').map(Number);

    const todayUTC = new Date(Date.UTC(
      todayParts[0],
      todayParts[1] - 1,
      todayParts[2]
    ));

    const sundayUTC = new Date(todayUTC);
    sundayUTC.setUTCDate(
      sundayUTC.getUTCDate() - sundayUTC.getUTCDay()
    );

    const offset = Number(weekOffset) || 0;
    sundayUTC.setUTCDate(sundayUTC.getUTCDate() + (offset * 7));

    const days = [];

    for (let i = 0; i < 7; i++) {
      const date = new Date(sundayUTC);
      date.setUTCDate(date.getUTCDate() + i);

      const dateText = [
        date.getUTCFullYear(),
        String(date.getUTCMonth() + 1).padStart(2, '0'),
        String(date.getUTCDate()).padStart(2, '0')
      ].join('-');

      days.push({
        date: dateText,
        weekday: i,
        regular: {
          total: 0,
          outbound: 0,
          inbound: 0,
          unknown: 0,
          color: 'none'
        },
        special: {
          total: 0,
          outbound: 0,
          inbound: 0,
          unknown: 0,
          color: 'none'
        }
      });
    }

    // นับรถแบบไม่ซ้ำคัน แยกตามวันและประเภทรอบ
    const vehicleSets = {};

    days.forEach(day => {
      vehicleSets[day.date] = {
        regular: {
          all: new Set(),
          outbound: new Set(),
          inbound: new Set(),
          unknown: new Set()
        },
        special: {
          all: new Set(),
          outbound: new Set(),
          inbound: new Set(),
          unknown: new Set()
        }
      };
    });

    // ตรวจรถที่ใช้จริงในวันนั้น
    function collectTripVehicles(
      dateText,
      type,
      tripId,
      defaultVehicleId,
      direction
    ) {
      const assignments = assignmentData.filter(
        (row, index) =>
          index > 0 &&
          formatCalendarDate(row[1]) === dateText &&
          String(row[2]).trim() === tripId &&
          String(row[8]).trim() === 'เปิดใช้งาน'
      );

      let vehicleIds = [];

      if (assignments.length > 0) {
        // ถ้ามีการมอบหมายรถ ให้ยึดรถที่มอบหมาย
        vehicleIds = assignments.map(row =>
          String(row[4] || '').trim()
        );
      } else {
        // ถ้าไม่มีการมอบหมาย ใช้รถตั้งต้นของรอบ
        vehicleIds = [
          String(defaultVehicleId || '').trim()
        ];
      }

      const sets = vehicleSets[dateText][type];

      vehicleIds.forEach(vehicleId => {
        if (!vehicleId || !activeVehicles.has(vehicleId)) {
          return;
        }

        sets.all.add(vehicleId);

        if (direction === 'ขาไป') {
          sets.outbound.add(vehicleId);
        } else if (direction === 'ขากลับ') {
          sets.inbound.add(vehicleId);
        } else {
          sets.unknown.add(vehicleId);
        }
      });
    }

    // ประมวลผลรอบประจำ
    days.forEach(day => {
      for (let i = 1; i < regularData.length; i++) {
        const row = regularData[i];

        if (
          Number(row[1]) !== day.weekday ||
          String(row[11]).trim() !== 'เปิดใช้งาน'
        ) {
          continue;
        }

          const tripId = String(row[0] || '').trim();

        if (
          isEmergencyTripCancelled_(
            'regular',
            tripId,
            day.date
          )
        ) {
          continue;
        }

        collectTripVehicles(
          day.date,
          'regular',
          String(row[0] || '').trim(),
          row[9],
          String(row[4] || '').trim()
        );
      }
    });

    // ประมวลผลรอบพิเศษ
    days.forEach(day => {
      for (let i = 1; i < specialData.length; i++) {
        const row = specialData[i];

        if (
          formatCalendarDate(row[1]) !== day.date ||
          String(row[10]).trim() !== 'เปิดใช้งาน'
        ) {
          continue;
        }

          const tripId = String(row[0] || '').trim();

        if (
          isEmergencyTripCancelled_(
            'special',
            tripId,
            day.date
          )
        ) {
          continue;
        }

        collectTripVehicles(
          day.date,
          'special',
          String(row[0] || '').trim(),
          row[8],
          String(row[3] || '').trim()
        );
      }
    });

    // สรุปจำนวนรถและกำหนดสี
    days.forEach(day => {
      ['regular', 'special'].forEach(type => {
        const sets = vehicleSets[day.date][type];
        const result = day[type];

        result.total = sets.all.size;
        result.outbound = sets.outbound.size;
        result.inbound = sets.inbound.size;
        result.unknown = sets.unknown.size;

        if (result.outbound > 0 && result.inbound > 0) {
          result.color = 'both';
        } else if (result.outbound > 0) {
          result.color = 'outbound';
        } else if (result.inbound > 0) {
          result.color = 'inbound';
        } else {
          result.color = 'none';
        }
      });
    });

    return {
      success: true,
      days: days
    };

  } catch (error) {
    return {
      success: false,
      message: error.message,
      days: []
    };
  }
}


function testWeeklyTripCalendar() {
  const result = getWeeklyTripCalendar();

  Logger.log(JSON.stringify(result, null, 2));
}

    // ==========================================
// EMPLOYEE SHUTTLE - BANNER MANAGEMENT
// ==========================================

function saveBookingBanner(token, base64Data, mimeType, fileName) {

  // ตรวจสอบสิทธิ์เพิ่มและแก้ไข Banner
    let admin;

    try {
      admin = requireAdminPermission_(
        token,
        'banner.manage'
      );
    } catch (error) {
      return {
        success: false,
        message: error.message
      };
    }
  try {

    const allowedTypes = [
      'image/jpeg',
      'image/png',
      'image/webp'
    ];

    if (!allowedTypes.includes(mimeType)) {
      throw new Error('รองรับเฉพาะ JPG, PNG และ WebP');
    }

    const encoded = String(base64Data || '')
      .replace(/^data:image\/[a-zA-Z0-9.+-]+;base64,/, '');

    if (!encoded) {
      throw new Error('ไม่พบข้อมูลรูปภาพ');
    }

    const bytes = Utilities.base64Decode(encoded);

    if (bytes.length > 4 * 1024 * 1024) {
      throw new Error('รูปภาพต้องมีขนาดไม่เกิน 4 MB');
    }

    if (bytes.length === 0) {
      throw new Error('ไฟล์รูปภาพว่างเปล่า');
    }

    const properties = PropertiesService.getScriptProperties();

    let folderId = properties.getProperty('BANNER_FOLDER_ID');
    let folder;

    if (folderId) {
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (error) {
        folder = null;
      }
    }

    if (!folder) {
      folder = DriveApp.createFolder('Employee Shuttle Banner');
      properties.setProperty('BANNER_FOLDER_ID', folder.getId());
    }

    const safeName = String(fileName || 'banner')
      .replace(/[\\/:*?"<>|]/g, '_')
      .substring(0, 100);

    const blob = Utilities.newBlob(
      bytes,
      mimeType,
      safeName
    );

    const newFile = folder.createFile(blob);

    newFile.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

    const oldFileId = properties.getProperty('ACTIVE_BANNER_ID');

    properties.setProperty(
      'ACTIVE_BANNER_ID',
      newFile.getId()
    );

    if (oldFileId && oldFileId !== newFile.getId()) {
      try {
        DriveApp.getFileById(oldFileId).setTrashed(true);
      } catch (error) {
        // ไม่ให้การลบภาพเก่าทำให้การบันทึกภาพใหม่ล้มเหลว
      }
    }

    return {
      success: true,
      message: 'บันทึก Banner เรียบร้อยแล้ว',
      imageUrl: 'https://drive.google.com/thumbnail?id=' + newFile.getId() + '&sz=w1600'
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };

  }

}


// อ่าน Banner ที่กำลังแสดง
function getBookingBanner() {

  try {

    const properties = PropertiesService.getScriptProperties();
    const fileId = properties.getProperty('ACTIVE_BANNER_ID');

    if (!fileId) {
      return {
        success: true,
        banner: null
      };
    }

    const file = DriveApp.getFileById(fileId);

    return {
      success: true,
      banner: {
       imageUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1600',
        fileName: file.getName()
      }
    };

  } catch (error) {

    return {
      success: false,
      banner: null,
      message: error.message
    };

  }

}


function testGetBookingBanner() {
  const result = getBookingBanner();
  Logger.log(JSON.stringify(result, null, 2));
}


// ลบ Banner ที่กำลังแสดง
function deleteBookingBanner(token) {

  // ตรวจสอบสิทธิ์ลบ Banner
    try {
      requireAdminPermission_(
        token,
        'banner.delete'
      );
    } catch (error) {
      return {
        success: false,
        message: error.message
      };
    }

  try {

    const properties = PropertiesService.getScriptProperties();
    const fileId = properties.getProperty('ACTIVE_BANNER_ID');

    if (fileId) {
      try {
        DriveApp.getFileById(fileId).setTrashed(true);
      } catch (error) {
        // ดำเนินการล้างค่าระบบต่อ
      }
    }

    properties.deleteProperty('ACTIVE_BANNER_ID');

    return {
      success: true,
      message: 'ลบ Banner เรียบร้อยแล้ว'
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };
  }
}


function testBannerDrivePermission() {
  const folderName = DriveApp.getRootFolder().getName();
  Logger.log('Drive permission OK: ' + folderName);
}


// ==========================================
// PICKUP / DROPOFF POINT MANAGEMENT
// จัดการจุดขึ้น-ลงโดยแอดมิน
// ==========================================

// โหลดรายการจุดขึ้น-ลงทั้งหมดสำหรับแอดมิน
function getAdminPickupPoints(token) {
  try {
    // ตรวจสอบสิทธิ์ดูข้อมูลจุดขึ้น-ลง
    const admin = requireAdminPermission_(
      token,
      'pickup.view'
    );

    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('จุดขึ้น-ลง');

    if (!sheet) {
      throw new Error('ไม่พบชีตจุดขึ้น-ลง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { success: true, points: [] };
    }

    const values = sheet.getRange(
      2, 1, lastRow - 1, 6
    ).getDisplayValues();

    const points = values.map(function(row) {
      return {
        id: String(row[0] || '').trim(),
        name: String(row[1] || '').trim(),
        area: String(row[2] || '').trim(),
        detail: String(row[3] || '').trim(),
        status: String(row[4] || '').trim(),
        direction: String(row[5] || '').trim()
      };
    });

    return {
      success: true,
      points: points
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// โหลดจุดขึ้น-ลงที่เปิดใช้งานสำหรับหน้าจอง
// ผู้จองทั่วไปสามารถเรียกใช้ได้
function getBookingPickupPoints() {
  try {
    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('จุดขึ้น-ลง');

    if (!sheet) {
      throw new Error('ไม่พบชีตจุดขึ้น-ลง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return {
        success: true,
        points: []
      };
    }

    const values = sheet.getRange(
      2, 1, lastRow - 1, 6
    ).getDisplayValues();

    const points = values
      .filter(function(row) {
        return (
          String(row[4] || '').trim() === 'เปิดใช้งาน' &&
          String(row[1] || '').trim() !== '' &&
          String(row[2] || '').trim() !== ''
        );
      })
      .map(function(row) {
        return {
          id: String(row[0] || '').trim(),
          name: String(row[1] || '').trim(),
          area: String(row[2] || '').trim(),
          detail: String(row[3] || '').trim(),
          direction: String(row[5] || '').trim()
        };
      });

    return {
      success: true,
      points: points
    };

  } catch (error) {
    return {
      success: false,
      message: error.message,
      points: []
    };
  }
}


// เพิ่มหรือแก้ไขจุดขึ้น-ลง
// ใช้พื้นที่เป็นตัวกำหนดลำดับเส้นทาง
// ไม่ต้องกำหนดทิศทางในหน้าจัดการอีกต่อไป
function saveAdminPickupPoint(token, data) {
  try {
    // ตรวจสอบสิทธิ์เพิ่มและแก้ไขจุดขึ้น-ลง
    const admin = requireAdminPermission_(
      token,
      'pickup.manage'
    );

    data = data || {};

    const name = String(data.name || '').trim();
    const area = String(data.area || '').trim();
    const detail = String(data.detail || '').trim();
    const status = String(data.status || 'เปิดใช้งาน').trim();
    const id = String(data.id || '').trim();

    if (!name) {
      throw new Error('กรุณากรอกชื่อจุดขึ้น-ลง');
    }

    if (!area) {
      throw new Error('กรุณากรอกจังหวัดหรือพื้นที่');
    }

    if (!['เปิดใช้งาน', 'ปิดใช้งาน'].includes(status)) {
      throw new Error('สถานะไม่ถูกต้อง');
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('จุดขึ้น-ลง');

    if (!sheet) {
      throw new Error('ไม่พบชีตจุดขึ้น-ลง');
    }

    if (sheet.getLastColumn() < 6) {
      throw new Error(
        'โครงสร้างชีตจุดขึ้น-ลงไม่ครบ กรุณาตรวจสอบฐานข้อมูล'
      );
    }

    const lastRow = sheet.getLastRow();

    const rows = lastRow >= 2
      ? sheet.getRange(2, 1, lastRow - 1, 6).getValues()
      : [];

    // ป้องกันชื่อจุดซ้ำภายในพื้นที่เดียวกัน
    const duplicate = rows.some(function(row) {

      const sameName =
        String(row[1] || '').trim().toLowerCase() ===
        name.toLowerCase();

      const sameArea =
        String(row[2] || '').trim().toLowerCase() ===
        area.toLowerCase();

      const sameId =
        String(row[0] || '').trim() === id;

      const isEnabled =
        String(row[4] || '').trim() === 'เปิดใช้งาน';

      return sameName && sameArea && !sameId && isEnabled;
    });

    if (duplicate) {
      throw new Error(
        'มีชื่อจุดนี้อยู่แล้วในพื้นที่ดังกล่าว'
      );
    }

    let targetRow = 0;

    if (id) {

      const index = rows.findIndex(function(row) {
        return String(row[0] || '').trim() === id;
      });

      if (index === -1) {
        throw new Error('ไม่พบจุดขึ้น-ลงที่ต้องการแก้ไข');
      }

      targetRow = index + 2;

    } else {

      const newId = 'P' + Utilities.getUuid()
        .replace(/-/g, '')
        .substring(0, 12)
        .toUpperCase();

      sheet.appendRow([
        newId,
        name,
        area,
        detail,
        status,
        'ทั้งสองทิศทาง'
      ]);

      return {
        success: true,
        message: 'เพิ่มจุดขึ้น-ลงเรียบร้อยแล้ว'
      };
    }

    // อัปเดตข้อมูลเดิม โดยคงคอลัมน์ทิศทางเก่าไว้
    sheet.getRange(targetRow, 1, 1, 6).setValues([[
      id,
      name,
      area,
      detail,
      status,
      'ทั้งสองทิศทาง'
    ]]);

    return {
      success: true,
      message: 'แก้ไขจุดขึ้น-ลงเรียบร้อยแล้ว'
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };

  }
}


// ลบจุดขึ้น-ลงด้วยการปิดใช้งาน
// ไม่ลบแถวจริง เพื่อรักษาข้อมูลการจองย้อนหลัง
function deleteAdminPickupPoint(token, pointId) {
  try {
    // ตรวจสอบสิทธิ์ลบจุดขึ้น-ลง
    const admin = requireAdminPermission_(
      token,
      'pickup.delete'
    );

    pointId = String(pointId || '').trim();

    if (!pointId) {
      throw new Error('ไม่พบรหัสจุดขึ้น-ลง');
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('จุดขึ้น-ลง');

    if (!sheet) {
      throw new Error('ไม่พบชีตจุดขึ้น-ลง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบข้อมูลจุดขึ้น-ลง');
    }

    const ids = sheet.getRange(
      2, 1, lastRow - 1, 1
    ).getDisplayValues();

    const index = ids.findIndex(function(row) {
      return String(row[0] || '').trim() === pointId;
    });

    if (index === -1) {
      throw new Error('ไม่พบจุดขึ้น-ลงที่ต้องการลบ');
    }

    const targetRow = index + 2;

    sheet.getRange(targetRow, 5).setValue('ปิดใช้งาน');

    return {
      success: true,
      message: 'ปิดใช้งานจุดขึ้น-ลงเรียบร้อยแล้ว'
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


// ==========================================
// ลบจุดขึ้น-ลงถาวร (เฉพาะผู้ดูแลระบบ)
// ==========================================
function deleteAdminPickupPointPermanent(token, pointId) {

  const lock = LockService.getScriptLock();

  try {

    lock.waitLock(10000);

    // ตรวจสอบสิทธิ์ลบจุดขึ้น-ลง
    const admin = requireAdminPermission_(
      token,
      'pickup.delete'
    );

    pointId = String(pointId || '').trim();

    if (!pointId) {
      throw new Error('ไม่พบรหัสจุดที่ต้องการลบ');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('จุดขึ้น-ลง');

    if (!sheet) {
      throw new Error('ไม่พบชีตจุดขึ้น-ลง');
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error('ไม่พบรายการจุดขึ้น-ลง');
    }

    // ค้นหารหัสจุดจากคอลัมน์ A
    const ids = sheet.getRange(
      2, 1, lastRow - 1, 1
    ).getDisplayValues();

    const index = ids.findIndex(function(row) {
      return String(row[0] || '').trim() === pointId;
    });

    if (index === -1) {
      throw new Error('ไม่พบจุดขึ้น-ลงที่ต้องการลบ');
    }

    // ลบเฉพาะแถวในชีตจุดขึ้น-ลง
    const targetRow = index + 2;
    sheet.deleteRow(targetRow);

    return {
      success: true,
      message: 'ลบจุดขึ้น-ลงถาวรเรียบร้อยแล้ว'
    };

  } catch (error) {

    return {
      success: false,
      message: error.message
    };

  } finally {

    if (lock.hasLock()) {
      lock.releaseLock();
    }

  }
}


// ==========================================
// ADMIN DASHBOARD SUMMARY
// สรุปข้อมูลสำหรับการ์ดหน้า Admin 4 ใบ
// ==========================================
function getAdminDashboardSummary(token) {
  try {
    // ตรวจสอบสิทธิ์ดูแดชบอร์ด
    const admin = requireAdminPermission_(
      token,
      'dashboard.view'
    );

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timezone = 'Asia/Vientiane';

    // วันที่ปัจจุบันตามเขตเวลาเวียงจันทน์
    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const todayWeekday = new Date(today + 'T00:00:00').getDay();

    // ------------------------------------------
    // 1. นับการจองและผู้โดยสารของวันนี้
    // ------------------------------------------
    const bookingSheet = ss.getSheetByName('ข้อมูลการจอง');

    if (!bookingSheet) {
      throw new Error('ไม่พบชีตข้อมูลการจอง');
    }

    let bookings = 0;
    let passengers = 0;

    const bookingLastRow = bookingSheet.getLastRow();

    if (bookingLastRow >= 2) {
      const bookingRows = bookingSheet.getRange(
        2, 1, bookingLastRow - 1, 14
      ).getValues();

      bookingRows.forEach(function(row) {
        let travelDate = '';

        if (row[5] instanceof Date) {
          travelDate = Utilities.formatDate(
            row[5],
            timezone,
            'yyyy-MM-dd'
          );
        } else {
          travelDate = String(row[5] || '').trim();
        }

        const status = String(row[11] || '').trim();

        if (
          travelDate === today &&
          status !== 'ยกเลิก'
        ) {
          bookings++;
          passengers += Number(row[10]) || 0;
        }
      });
    }

    // ------------------------------------------
    // 2. นับรอบรถที่เปิดใช้งานในวันนี้
    // ------------------------------------------
    const regularSheet = ss.getSheetByName('รอบเดินรถ');
    const specialSheet = ss.getSheetByName('รอบพิเศษ');

    if (!regularSheet || !specialSheet) {
      throw new Error('ไม่พบชีตรอบเดินรถหรือรอบพิเศษ');
    }

    let trips = 0;

    const regularLastRow = regularSheet.getLastRow();

    if (regularLastRow >= 2) {
      const regularRows = regularSheet.getRange(
        2, 1, regularLastRow - 1, 13
      ).getValues();

      regularRows.forEach(function(row) {
        if (
          Number(row[1]) === todayWeekday &&
          String(row[11] || '').trim() === 'เปิดใช้งาน' &&
          String(row[0] || '').trim() !== ''
        ) {
          trips++;
        }
      });
    }

    const specialLastRow = specialSheet.getLastRow();

    if (specialLastRow >= 2) {
      const specialRows = specialSheet.getRange(
        2, 1, specialLastRow - 1, 12
      ).getValues();

      specialRows.forEach(function(row) {
        let travelDate = '';

        if (row[1] instanceof Date) {
          travelDate = Utilities.formatDate(
            row[1],
            timezone,
            'yyyy-MM-dd'
          );
        } else {
          travelDate = String(row[1] || '').trim();
        }

        if (
          travelDate === today &&
          String(row[10] || '').trim() === 'เปิดใช้งาน' &&
          String(row[0] || '').trim() !== ''
        ) {
          trips++;
        }
      });
    }

    // ------------------------------------------
    // 3. นับรอบที่ต้องตรวจสอบภายใน 30 วัน
    // ------------------------------------------
    const warningResult = getUnassignedTripWarnings(token);

    if (!warningResult || !warningResult.success) {
      throw new Error(
        warningResult
          ? warningResult.message
          : 'ไม่สามารถโหลดข้อมูลรอบที่ต้องตรวจสอบได้'
      );
    }

    return {
      success: true,
      date: today,
      bookings: bookings,
      passengers: passengers,
      trips: trips,
      warnings: Number(warningResult.count) || 0
    };

  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}


/**
 * เตรียมฐานข้อมูลระบบ Super Admin / Sub Admin
 * ปลอดภัยต่อข้อมูลบัญชีเดิม: ไม่ลบ ไม่เขียนทับรหัสผ่าน
 */
function setupAdminSecurityDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. เพิ่มคอลัมน์เสริมในชีตบัญชีผู้ดูแล
  const adminSheet = ss.getSheetByName('บัญชีผู้ดูแล');

  if (!adminSheet) {
    throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
  }

  const extraHeaders = [
    'รหัสประจำบัญชี',
    'รหัสไฟล์รูปโปรไฟล์'
  ];

  extraHeaders.forEach((header, index) => {
    const col = 9 + index;
    const currentHeader = String(
      adminSheet.getRange(1, col).getValue() || ''
    ).trim();

    if (!currentHeader) {
      adminSheet.getRange(1, col).setValue(header);
    } else if (currentHeader !== header) {
      throw new Error(
        'คอลัมน์ ' + col + ' มีหัวตารางอื่นอยู่แล้ว: ' +
        currentHeader
      );
    }
  });

  // 2. กำหนดรหัสประจำบัญชีให้บัญชีเดิมที่ยังไม่มี
  const lastRow = adminSheet.getLastRow();

  if (lastRow >= 2) {
    const accountIds = adminSheet
      .getRange(2, 9, lastRow - 1, 1)
      .getValues();

    let changed = false;

    accountIds.forEach(row => {
      if (!String(row[0] || '').trim()) {
        row[0] = 'ADM-' +
          Utilities.getUuid()
            .replace(/-/g, '')
            .substring(0, 12)
            .toUpperCase();

        changed = true;
      }
    });

    if (changed) {
      adminSheet
        .getRange(2, 9, accountIds.length, 1)
        .setValues(accountIds);
    }
  }

  // 3. สร้างชีตเก็บสิทธิ์
  const permissionHeaders = [
    'รหัสประจำบัญชี',
    'รหัสสิทธิ์',
    'อนุญาต',
    'ผู้แก้ไขล่าสุด',
    'วันที่แก้ไขล่าสุด'
  ];

  let permissionSheet = ss.getSheetByName('สิทธิ์ผู้ดูแล');

  if (!permissionSheet) {
    permissionSheet = ss.insertSheet('สิทธิ์ผู้ดูแล');
    permissionSheet
      .getRange(1, 1, 1, permissionHeaders.length)
      .setValues([permissionHeaders]);
  }

  // 4. สร้างชีตประวัติความปลอดภัย
  const auditHeaders = [
    'วันเวลาที่ทำรายการ',
    'รหัสผู้ดำเนินการ',
    'ชื่อผู้ใช้ผู้ดำเนินการ',
    'ประเภทการดำเนินการ',
    'รหัสบัญชีเป้าหมาย',
    'ชื่อผู้ใช้เป้าหมาย',
    'รายละเอียด'
  ];

  let auditSheet = ss.getSheetByName('ประวัติความปลอดภัย');

  if (!auditSheet) {
    auditSheet = ss.insertSheet('ประวัติความปลอดภัย');
    auditSheet
      .getRange(1, 1, 1, auditHeaders.length)
      .setValues([auditHeaders]);
  }

  SpreadsheetApp.flush();

  return {
    success: true,
    message: 'เตรียมฐานข้อมูล Super Admin / Sub Admin เรียบร้อยแล้ว'
  };
}


function testAdminSecurityDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const results = [];

  // ตรวจสอบชีตบัญชีผู้ดูแล
  const adminSheet = ss.getSheetByName('บัญชีผู้ดูแล');

  if (!adminSheet) {
    throw new Error('ไม่พบชีตบัญชีผู้ดูแล');
  }

  const adminHeaders = adminSheet
    .getRange(1, 1, 1, 10)
    .getDisplayValues()[0];

  const requiredAdminHeaders = [
    'ชื่อผู้ใช้',
    'ชื่อผู้ดูแล',
    'Salt',
    'Password Hash',
    'สิทธิ์',
    'สถานะ',
    'วันที่สร้าง',
    'เข้าสู่ระบบล่าสุด',
    'รหัสประจำบัญชี',
    'รหัสไฟล์รูปโปรไฟล์'
  ];

  requiredAdminHeaders.forEach((header, index) => {
    if (String(adminHeaders[index]).trim() !== header) {
      throw new Error(
        'หัวตารางบัญชีผู้ดูแลคอลัมน์ ' +
        (index + 1) + ' ไม่ถูกต้อง'
      );
    }
  });

  results.push('ชีตบัญชีผู้ดูแล: ผ่าน');

  // ตรวจสอบรหัสประจำบัญชี
  const lastRow = adminSheet.getLastRow();
  let accountCount = 0;
  let missingIdCount = 0;
  let superAdminCount = 0;

  if (lastRow >= 2) {
    const accounts = adminSheet
      .getRange(2, 1, lastRow - 1, 10)
      .getValues();

    accounts.forEach(row => {
      if (String(row[0] || '').trim()) {
        accountCount++;

        if (!String(row[8] || '').trim()) {
          missingIdCount++;
        }

        if (
          String(row[4]).trim() === 'SUPER_ADMIN' &&
          String(row[5]).trim() === 'เปิดใช้งาน'
        ) {
          superAdminCount++;
        }
      }
    });
  }

  if (missingIdCount > 0) {
    throw new Error(
      'มีบัญชีที่ยังไม่มีรหัสประจำบัญชี ' +
      missingIdCount + ' บัญชี'
    );
  }

  if (superAdminCount < 1) {
    throw new Error('ไม่พบบัญชี Super Admin ที่เปิดใช้งาน');
  }

  results.push('รหัสประจำบัญชี: ผ่าน');
  results.push('บัญชี Super Admin: ' + superAdminCount + ' บัญชี');

  // ตรวจสอบชีตสิทธิ์
  const permissionSheet = ss.getSheetByName('สิทธิ์ผู้ดูแล');

  if (!permissionSheet) {
    throw new Error('ไม่พบชีตสิทธิ์ผู้ดูแล');
  }

  const permissionHeaders = permissionSheet
    .getRange(1, 1, 1, 5)
    .getDisplayValues()[0];

  const expectedPermissionHeaders = [
    'รหัสประจำบัญชี',
    'รหัสสิทธิ์',
    'อนุญาต',
    'ผู้แก้ไขล่าสุด',
    'วันที่แก้ไขล่าสุด'
  ];

  expectedPermissionHeaders.forEach((header, index) => {
    if (
      String(permissionHeaders[index]).trim() !== header
    ) {
      throw new Error('หัวตารางชีตสิทธิ์ผู้ดูแลไม่ถูกต้อง');
    }
  });

  results.push('ชีตสิทธิ์ผู้ดูแล: ผ่าน');

  // ตรวจสอบชีตประวัติ
  const auditSheet = ss.getSheetByName('ประวัติความปลอดภัย');

  if (!auditSheet) {
    throw new Error('ไม่พบชีตประวัติความปลอดภัย');
  }

  const auditHeaders = auditSheet
    .getRange(1, 1, 1, 7)
    .getDisplayValues()[0];

  const expectedAuditHeaders = [
    'วันเวลาที่ทำรายการ',
    'รหัสผู้ดำเนินการ',
    'ชื่อผู้ใช้ผู้ดำเนินการ',
    'ประเภทการดำเนินการ',
    'รหัสบัญชีเป้าหมาย',
    'ชื่อผู้ใช้เป้าหมาย',
    'รายละเอียด'
  ];

  expectedAuditHeaders.forEach((header, index) => {
    if (String(auditHeaders[index]).trim() !== header) {
      throw new Error('หัวตารางประวัติความปลอดภัยไม่ถูกต้อง');
    }
  });

  results.push('ชีตประวัติความปลอดภัย: ผ่าน');

    const report = {
    success: true,
    accountCount: accountCount,
    superAdminCount: superAdminCount,
    results: results,
    message: 'ตรวจสอบฐานข้อมูลเรียบร้อย'
  };

  console.log(JSON.stringify(report, null, 2));

  return report;
}
