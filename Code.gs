
// ==========================================
// ADMIN BOOKING TEAM MANAGEMENT - NEW UI
// ==========================================

let adminBookingTeamsCache = [];


// โหลดรายการทีมทั้งหมด
function loadAdminBookingTeams() {

  const list = document.getElementById('adminBookingTeamsList');
  const message = document.getElementById('adminBookingTeamsMessage');
  const summary = document.getElementById('adminBookingTeamsSummary');

  if (!list) return;

  if (!hasAdminPermission('booking.manage')) {
    list.textContent = 'คุณไม่มีสิทธิ์จัดการทีม';
    return;
  }

  list.textContent = 'กำลังโหลดรายการทีม...';

  if (message) message.textContent = '';
  if (summary) summary.textContent = 'กำลังโหลดข้อมูล...';

  google.script.run

    .withSuccessHandler(function(result) {

      if (!result || !result.success) {
        list.textContent = result
          ? result.message
          : 'ไม่สามารถโหลดรายการทีมได้';

        if (summary) summary.textContent = 'โหลดข้อมูลไม่สำเร็จ';
        return;
      }

      adminBookingTeamsCache = result.teams || [];

      renderAdminBookingTeams();

      const activeCount = adminBookingTeamsCache.filter(
        team => team.status === 'เปิดใช้งาน'
      ).length;

      const inactiveCount =
        adminBookingTeamsCache.length - activeCount;

      if (summary) {
        summary.textContent =
          'ทั้งหมด ' + adminBookingTeamsCache.length + ' ทีม' +
          '  •  เปิดใช้งาน ' + activeCount + ' ทีม' +
          '  •  ปิดใช้งาน ' + inactiveCount + ' ทีม';
      }

    })

    .withFailureHandler(function(error) {

      list.textContent =
        'เกิดข้อผิดพลาด: ' + error.message;

      if (summary) summary.textContent = 'โหลดข้อมูลไม่สำเร็จ';

    })

    .getAdminBookingTeams(token);
}


// สร้างปุ่มสำหรับการ์ดทีม
function createAdminTeamButton(text, background, color, onClick) {

  const button = document.createElement('button');

  button.type = 'button';
  button.textContent = text;

  button.style.cssText = `
    flex:1;
    min-width:85px;
    padding:10px 8px;
    border:1px solid transparent;
    border-radius:9px;
    background:${background};
    color:${color};
    font-size:13px;
    font-weight:700;
    cursor:pointer;
  `;

  button.addEventListener('click', onClick);

  return button;
}


// แสดงรายการทีม
function renderAdminBookingTeams() {

  const list = document.getElementById('adminBookingTeamsList');

  if (!list) return;

  list.innerHTML = '';

  if (adminBookingTeamsCache.length === 0) {

    const empty = document.createElement('div');

    empty.textContent = 'ยังไม่มีรายการทีม กรุณาเพิ่มทีมใหม่';
    empty.style.cssText = `
      grid-column:1/-1;
      padding:30px 15px;
      text-align:center;
      color:#718096;
      background:#F8FAFC;
      border:1px dashed #CBD5E1;
      border-radius:14px;
    `;

    list.appendChild(empty);
    return;
  }

  adminBookingTeamsCache.forEach(function(team) {

    const active = team.status === 'เปิดใช้งาน';

    // การ์ดทีม
    const card = document.createElement('div');

    card.style.cssText = `
      padding:17px;
      border:1px solid ${active ? '#DCE8F2' : '#E5E7EB'};
      border-radius:15px;
      background:${active ? '#FFFFFF' : '#F8FAFC'};
      box-shadow:0 3px 12px rgba(20,43,74,.045);
    `;

    // ส่วนหัวการ์ด
    const header = document.createElement('div');

    header.style.cssText = `
      display:flex;
      justify-content:space-between;
      align-items:flex-start;
      gap:8px;
      margin-bottom:14px;
    `;

    const nameArea = document.createElement('div');
    nameArea.style.cssText = 'min-width:0;';

    const name = document.createElement('div');

    name.textContent = team.teamName;
    name.style.cssText = `
      color:#142B4A;
      font-size:16px;
      font-weight:800;
      overflow-wrap:anywhere;
    `;

    const teamId = document.createElement('div');

    teamId.textContent = team.teamId;
    teamId.style.cssText = `
      margin-top:5px;
      color:#94A3B8;
      font-size:11px;
    `;

    nameArea.append(name, teamId);

    // ป้ายสถานะ
    const status = document.createElement('span');

    status.textContent = active ? 'เปิดใช้งาน' : 'ปิดใช้งาน';

    status.style.cssText = `
      flex-shrink:0;
      padding:5px 9px;
      border-radius:20px;
      background:${active ? '#E8F7EF' : '#F1F3F5'};
      color:${active ? '#168A55' : '#7B8490'};
      font-size:11px;
      font-weight:800;
    `;

    header.append(nameArea, status);

    // พื้นที่แก้ไขชื่อทีม
    const editArea = document.createElement('div');

    editArea.style.cssText = `
      display:none;
      margin-bottom:12px;
      padding:12px;
      background:#F3F7FB;
      border-radius:10px;
    `;

    const editInput = document.createElement('input');

    editInput.type = 'text';
    editInput.value = team.teamName;
    editInput.maxLength = 80;

    editInput.style.cssText = `
      width:100%;
      box-sizing:border-box;
      padding:11px;
      border:1px solid #C9D8E7;
      border-radius:8px;
      background:#FFFFFF;
      font-size:14px;
    `;

    const editActions = document.createElement('div');

    editActions.style.cssText = `
      display:flex;
      gap:8px;
      margin-top:9px;
    `;

    const saveEditButton = createAdminTeamButton(
      'บันทึกชื่อ',
      '#245D91',
      '#FFFFFF',
      function() {

        const newName = editInput.value.trim();

        if (!newName) {
          alert('กรุณากรอกชื่อทีม');
          editInput.focus();
          return;
        }

        if (newName.length > 80) {
          alert('ชื่อทีมต้องไม่เกิน 80 ตัวอักษร');
          return;
        }

        if (newName === team.teamName) {
          editArea.style.display = 'none';
          return;
        }

        saveAdminBookingTeam({
          action: 'edit',
          teamId: team.teamId,
          teamName: newName
        });
      }
    );

    const cancelEditButton = createAdminTeamButton(
      'ยกเลิก',
      '#E8EDF3',
      '#526579',
      function() {
        editInput.value = team.teamName;
        editArea.style.display = 'none';
      }
    );

    editActions.append(saveEditButton, cancelEditButton);
    editArea.append(editInput, editActions);

    // ปุ่มจัดการ
    const actions = document.createElement('div');

    actions.style.cssText = `
      display:flex;
      gap:7px;
      flex-wrap:wrap;
    `;

    // ปุ่มแก้ไขชื่อ
    const editButton = createAdminTeamButton(
      '✏️ แก้ไขชื่อ',
      '#EAF2FA',
      '#245D91',
      function() {

        editArea.style.display =
          editArea.style.display === 'none'
            ? 'block'
            : 'none';

        if (editArea.style.display === 'block') {
          editInput.value = team.teamName;
          editInput.focus();
        }
      }
    );

    // ปุ่มเปิด / ปิดใช้งาน
    const statusButton = createAdminTeamButton(
      active ? 'ปิดใช้งาน' : 'เปิดใช้งาน',
      active ? '#FFF4E5' : '#E8F7EF',
      active ? '#A56A13' : '#168A55',
      function() {

        const nextStatus = active
          ? 'ปิดใช้งาน'
          : 'เปิดใช้งาน';

        if (!confirm(
          'ต้องการ' + nextStatus + 'ทีม "' +
          team.teamName + '" ใช่หรือไม่?'
        )) return;

        saveAdminBookingTeam({
          action: 'status',
          teamId: team.teamId,
          status: nextStatus
        });
      }
    );

    // ปุ่มลบทีม
    const deleteButton = createAdminTeamButton(
      '🗑 ลบทีม',
      '#FDECEC',
      '#C33D3D',
      function() {

        const confirmed = confirm(
          'ยืนยันการลบทีม "' + team.teamName + '" ใช่หรือไม่?\n\n' +
          'ทีมนี้จะถูกนำออกจากรายการจัดการทีมถาวร\n\n' +
          'ข้อมูลการจองย้อนหลังที่ใช้ทีมนี้จะยังคงอยู่'
        );

        if (!confirmed) return;

        saveAdminBookingTeam({
          action: 'delete',
          teamId: team.teamId
        });
      }
    );

    // ตรวจสอบสิทธิ์
    const canManage = hasAdminPermission('booking.manage');

    editButton.hidden = !canManage;
    statusButton.hidden = !canManage;
    deleteButton.hidden = !canManage;

    actions.append(
      editButton,
      statusButton,
      deleteButton
    );

    card.append(
      header,
      editArea,
      actions
    );

    list.appendChild(card);

  });
}


// เพิ่มทีมใหม่
function addAdminBookingTeam() {

  if (!hasAdminPermission('booking.manage')) {
    alert('บัญชีของคุณไม่มีสิทธิ์จัดการทีม');
    return;
  }

  const input = document.getElementById('newBookingTeamName');
  const button = document.getElementById('addBookingTeamButton');

  const teamName = input.value.trim();

  if (!teamName) {
    alert('กรุณากรอกชื่อทีม');
    input.focus();
    return;
  }

  if (teamName.length > 80) {
    alert('ชื่อทีมต้องไม่เกิน 80 ตัวอักษร');
    return;
  }

  button.disabled = true;
  button.textContent = 'กำลังเพิ่มทีม...';

  saveAdminBookingTeam({
    action: 'add',
    teamName: teamName
  }, function() {

    button.disabled = false;
    button.textContent = '＋ เพิ่มทีม';

  });
}


// บันทึกเพิ่ม / แก้ไข / เปลี่ยนสถานะ / ลบทีม
function saveAdminBookingTeam(data, afterSave) {

  const message = document.getElementById('adminBookingTeamsMessage');

  if (!hasAdminPermission('booking.manage')) {
    alert('บัญชีของคุณไม่มีสิทธิ์จัดการทีม');
    if (afterSave) afterSave();
    return;
  }

  if (message) {
    message.textContent = 'กำลังบันทึกข้อมูล...';
    message.style.color = '#526579';
  }

  google.script.run

    .withSuccessHandler(function(result) {

      if (!result || !result.success) {

        const errorMessage = result
          ? result.message
          : 'บันทึกข้อมูลไม่สำเร็จ';

        if (message) {
          message.textContent = errorMessage;
          message.style.color = '#C33D3D';
        }

        alert(errorMessage);

        if (afterSave) afterSave();
        return;
      }

      if (message) {
        message.textContent = result.message;
        message.style.color = '#168A55';
      }

      const input = document.getElementById('newBookingTeamName');

      if (input && data.action === 'add') {
        input.value = '';
      }

      if (afterSave) afterSave();

      loadAdminBookingTeams();

    })

    .withFailureHandler(function(error) {

      const errorMessage =
        'เกิดข้อผิดพลาด: ' + error.message;

      if (message) {
        message.textContent = errorMessage;
        message.style.color = '#C33D3D';
      }

      alert(errorMessage);

      if (afterSave) afterSave();

    })

    .saveBookingTeam(token, data);
}
