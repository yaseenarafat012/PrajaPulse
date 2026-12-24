/**
 * PrajaPulse Enterprise SaaS v3.0 — Multi-Tenant Backend
 * Features: Server-Side Auth, 3-Level Roles, 3-Stage Expiry/Grace Lock,
 *           Strict Tenant Isolation, MaxStaff Quota, Auto-Migration
 */

// ── SUPER ADMIN MASTER CREDENTIALS (Apne hisaab se PIN badal sakte hain) ──
const SUPER_ADMIN = {
  email: 'superadmin@prajapulse.in',
  phone: '9999999999',
  pin: '9999',
  name: 'Md Yaseen Arafat'
};

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = {
    'Tenants': ['TenantID','CompanyName','OwnerName','Email','Phone','PIN','Plan','ExpiryDate','GraceDays','Status','MaxStaff','DefaultState','CreatedAt'],
    'Surveys': [
      'TenantID','ID','Date','ElectionType','Associate','Respondent','Phone',
      'State','LokSabha','Assembly','District','Block','Panchayat','Ward','Booth','Religion',
      'Q1_LocalDev','Q2_BiggestIssue','Q3_RepSatisfaction','Q4_RepAccessibility','Q5_GovtSchemes',
      'Q6_MostActiveParty','Q7_OppositionActive','Q8_WorkersAccessible','Q9_NewPartyNeeded','Q10_OverallSatisfaction',
      'O1_Problem','O2_Expectation','O3_Weakness','O4_ImmediateService','O5_NewPartyFocus','O6_Suggestion','O7_Feedback',
      'Status','UpdatedAt'
    ],
    'Attendance': ['TenantID','Date','EmployeeID','EmployeeName','Role','Zone','AssignedWard','Status','MarkedBy','TimeIST','Lat','Lng','MapURL','Remarks'],
    'Employees': ['TenantID','ID','Name','Email','Phone','PIN','Role','Zone','AssignedWard','Status'],
    'Places': ['TenantID','ID','State','LokSabha','Assembly','District','Block','Panchayat','Ward','Booth']
  };

  let migratedLegacy = false;
  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(defs[name]);
    } else if (name !== 'Tenants') {
      // Auto-migrate v2.0 sheets by inserting TenantID as Column A
      const firstCell = String(sh.getRange(1, 1).getValue() || '').trim();
      if (firstCell !== 'TenantID') {
        sh.insertColumnBefore(1);
        sh.getRange(1, 1).setValue('TenantID');
        const lastRow = sh.getLastRow();
        if (lastRow > 1) {
          const fill = Array(lastRow - 1).fill(['TNT-LEGACY']);
          sh.getRange(2, 1, lastRow - 1, 1).setValues(fill);
          migratedLegacy = true;
        }
      }
    }
  });

  // Ensure Legacy Tenant exists if old data was migrated
  if (migratedLegacy) {
    const tSh = ss.getSheetByName('Tenants');
    const tVals = tSh.getDataRange().getValues();
    const hasLegacy = tVals.some((r, idx) => idx > 0 && String(r[0]) === 'TNT-LEGACY');
    if (!hasLegacy) {
      tSh.appendRow(['TNT-LEGACY','PrajaPulse Main','Admin','admin@prajapulse.in','9861000001','1234','Enterprise','2027-12-31',15,'Active',50,'Odisha', todayIST()]);
    }
  }
  return ss;
}

function todayIST() {
  return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
}

function diffDays(dateStrA, dateStrB) {
  const a = new Date(String(dateStrA).slice(0,10) + 'T00:00:00Z');
  const b = new Date(String(dateStrB).slice(0,10) + 'T00:00:00Z');
  return Math.round((b - a) / 86400000);
}

function evaluateTenantAccess(tenant) {
  if (!tenant) return { mode: 'SUSPENDED', daysLeft: 0, graceLeft: 0, message: 'Workspace not found.' };
  if (String(tenant.Status) === 'Suspended') {
    return { mode: 'SUSPENDED', daysLeft: 0, graceLeft: 0, message: 'Workspace suspended by Super Admin.' };
  }
  const today = todayIST();
  const exp = String(tenant.ExpiryDate || '').slice(0, 10);
  const graceDays = Number(tenant.GraceDays || 15);
  const daysLeft = diffDays(today, exp);

  if (daysLeft >= 0) {
    return { mode: 'ACTIVE', daysLeft: daysLeft, graceLeft: graceDays, message: 'Subscription Active' };
  }
  const expiredBy = Math.abs(daysLeft);
  if (expiredBy <= graceDays) {
    return {
      mode: 'GRACE_EXPORT_ONLY',
      daysLeft: 0,
      graceLeft: graceDays - expiredBy,
      message: 'Subscription Expired — Export-Only Grace Mode (' + (graceDays - expiredBy) + ' days left to download data)'
    };
  }
  return { mode: 'EXPIRED_LOCKED', daysLeft: 0, graceLeft: 0, message: 'Subscription & Grace Period Expired. Contact Admin to renew.' };
}

function getTenantPayload(ss, tid) {
  const f = (arr) => arr.filter(r => String(r.TenantID) === String(tid));
  return {
    surveys: f(sheetToObjs(ss.getSheetByName('Surveys'))),
    attendance: f(sheetToObjs(ss.getSheetByName('Attendance'))),
    employees: f(sheetToObjs(ss.getSheetByName('Employees'))),
    places: f(sheetToObjs(ss.getSheetByName('Places')))
  };
}

function getSuperAdminPayload(ss) {
  const tenants = sheetToObjs(ss.getSheetByName('Tenants'));
  const surveys = sheetToObjs(ss.getSheetByName('Surveys'));
  const employees = sheetToObjs(ss.getSheetByName('Employees'));
  const enriched = tenants.map(t => {
    const acc = evaluateTenantAccess(t);
    const tid = String(t.TenantID);
    return {
      ...t,
      ExpiryDate: String(t.ExpiryDate || '').slice(0, 10),
      computedMode: acc.mode,
      daysLeft: acc.daysLeft,
      graceLeft: acc.graceLeft,
      staffCount: employees.filter(e => String(e.TenantID) === tid && e.Status === 'Active').length,
      surveyCount: surveys.filter(s => String(s.TenantID) === tid).length
    };
  });
  return {
    tenants: enriched,
    platformStats: {
      totalTenants: enriched.length,
      activeTenants: enriched.filter(t => t.computedMode === 'ACTIVE').length,
      graceTenants: enriched.filter(t => t.computedMode === 'GRACE_EXPORT_ONLY').length,
      lockedTenants: enriched.filter(t => t.computedMode === 'SUSPENDED' || t.computedMode === 'EXPIRED_LOCKED').length,
      totalSurveys: surveys.length,
      totalActiveStaff: employees.filter(e => e.Status === 'Active').length
    }
  };
}

// Secure GET: Never leaks raw sheets publicly
function doGet() {
  return jsonRes({ status: 'ok', service: 'PrajaPulse Enterprise SaaS API v3.0', timeIST: todayIST() });
}

function doPost(e) {
  try {
    const ss = setupSheets();
    const p = JSON.parse(e.postData.contents || '{}');
    const action = p.action || '';

    // ── 1. SERVER-SIDE LOGIN ──
    if (action === 'login') {
      const id = String(p.identifier || '').trim().toLowerCase();
      const pin = String(p.pin || '').trim();

      // Check Super Admin
      if ((id === SUPER_ADMIN.email.toLowerCase() || id === SUPER_ADMIN.phone) && pin === SUPER_ADMIN.pin) {
        return jsonRes({
          status: 'ok',
          role: 'SuperAdmin',
          user: { id: 'SUPER-1', name: SUPER_ADMIN.name, email: SUPER_ADMIN.email, role: 'SuperAdmin' },
          ...getSuperAdminPayload(ss)
        });
      }

      // Check Client Admin / Field Associate
      const emps = sheetToObjs(ss.getSheetByName('Employees'));
      const emp = emps.find(u =>
        (String(u.Email || '').trim().toLowerCase() === id || String(u.Phone || '').trim() === id) &&
        String(u.PIN || '').trim() === pin
      );
      if (!emp) return jsonRes({ status: 'error', message: 'Invalid Email/Mobile or PIN.' });
      if (String(emp.Status) === 'Blocked') return jsonRes({ status: 'error', message: 'Your account is blocked by Admin.' });

      const tenants = sheetToObjs(ss.getSheetByName('Tenants'));
      const tenant = tenants.find(t => String(t.TenantID) === String(emp.TenantID));
      const access = evaluateTenantAccess(tenant);

      if (access.mode === 'SUSPENDED' || access.mode === 'EXPIRED_LOCKED') {
        return jsonRes({ status: 'error', message: access.message });
      }
      const isClientAdmin = (emp.Role === 'Admin' || emp.Role === 'Team Lead');
      if (access.mode === 'GRACE_EXPORT_ONLY' && !isClientAdmin) {
        return jsonRes({ status: 'error', message: 'Subscription expired. Field staff login is paused until renewal.' });
      }

      return jsonRes({
        status: 'ok',
        role: emp.Role,
        user: {
          id: String(emp.ID), tenantId: String(emp.TenantID), name: emp.Name,
          email: String(emp.Email || ''), phone: String(emp.Phone || ''),
          role: emp.Role, zone: emp.Zone, ward: emp.AssignedWard, status: emp.Status
        },
        tenant: { ...tenant, ExpiryDate: String(tenant.ExpiryDate || '').slice(0, 10) },
        access: access,
        ...getTenantPayload(ss, emp.TenantID)
      });
    }

    // ── 2. SUPER ADMIN PROTECTED ACTIONS ──
    if (action.startsWith('super_')) {
      if (String(p.superPin || '') !== SUPER_ADMIN.pin) {
        return jsonRes({ status: 'error', message: 'Unauthorized Super Admin request.' });
      }
      if (action === 'super_sync') {
        return jsonRes({ status: 'ok', ...getSuperAdminPayload(ss) });
      }
      if (action === 'super_addTenant') {
        const newTid = 'TNT-' + Date.now().toString().slice(-5);
        ss.getSheetByName('Tenants').appendRow([
          newTid, p.companyName, p.ownerName, p.email, p.phone, p.pin || '1234',
          p.plan || 'Pro', p.expiryDate, Number(p.graceDays || 15), 'Active',
          Number(p.maxStaff || 15), p.defaultState || 'Odisha', todayIST()
        ]);
        // Auto-create Client Admin account in Employees
        ss.getSheetByName('Employees').appendRow([
          newTid, 'EMP-' + Date.now().toString().slice(-4), p.ownerName, p.email, p.phone, p.pin || '1234',
          'Admin', 'Head Office', 'All Wards', 'Active'
        ]);
        return jsonRes({ status: 'ok', tenantId: newTid, ...getSuperAdminPayload(ss) });
      }
      if (action === 'super_updateTenant') {
        const sh = ss.getSheetByName('Tenants');
        const vals = sh.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) {
          if (String(vals[i][0]) === String(p.tenantId)) {
            if (p.plan !== undefined) sh.getRange(i + 1, 7).setValue(p.plan);
            if (p.expiryDate !== undefined) sh.getRange(i + 1, 8).setValue(p.expiryDate);
            if (p.graceDays !== undefined) sh.getRange(i + 1, 9).setValue(Number(p.graceDays));
            if (p.status !== undefined) sh.getRange(i + 1, 10).setValue(p.status);
            if (p.maxStaff !== undefined) sh.getRange(i + 1, 11).setValue(Number(p.maxStaff));
            break;
          }
        }
        return jsonRes({ status: 'ok', ...getSuperAdminPayload(ss) });
      }
    }

    // ── 3. TENANT-SCOPED SYNC & WRITE ACTIONS ──
    const tid = String(p.tenantId || '').trim();
    if (!tid) return jsonRes({ status: 'error', message: 'Missing TenantID.' });

    const tenants = sheetToObjs(ss.getSheetByName('Tenants'));
    const tenant = tenants.find(t => String(t.TenantID) === tid);
    const access = evaluateTenantAccess(tenant);

    if (action === 'syncTenant') {
      if (access.mode === 'SUSPENDED' || access.mode === 'EXPIRED_LOCKED') {
        return jsonRes({ status: 'error', message: access.message });
      }
      return jsonRes({
        status: 'ok',
        tenant: { ...tenant, ExpiryDate: String(tenant.ExpiryDate || '').slice(0, 10) },
        access: access,
        ...getTenantPayload(ss, tid)
      });
    }

    // Enforce ACTIVE status for all write actions
    if (access.mode !== 'ACTIVE') {
      return jsonRes({ status: 'error', message: 'Action locked: ' + access.message });
    }

    if (action === 'addSurvey') {
      ss.getSheetByName('Surveys').appendRow([
        tid, p.id || ('SP-' + Date.now()), p.date, p.electionType, p.associate, p.respondent, p.phone,
        p.state, p.lokSabha, p.assembly, p.district, p.block, p.panchayat, p.ward, p.booth, p.religion,
        p.q1_dev, p.q2_issue, p.q3_repSat, p.q4_repAccess, p.q5_schemes,
        p.q6_party, p.q7_opp, p.q8_workers, p.q9_newParty, p.q10_overall,
        p.o1_problem, p.o2_expect, p.o3_weakness, p.o4_service, p.o5_focus, p.o6_suggestion, p.o7_feedback,
        p.status || 'Submitted', new Date().toISOString()
      ]);
    }
    else if (action === 'markSelfAttendance') {
      const sh = ss.getSheetByName('Attendance');
      const vals = sh.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === tid && String(vals[i][1]).slice(0,10) === String(p.date) && String(vals[i][2]) === String(p.empId)) {
          return jsonRes({ status: 'error', message: 'Attendance already marked for today!' });
        }
      }
      sh.appendRow([tid, p.date, p.empId, p.name, p.role, p.zone, p.ward, 'Present', 'Self (GPS)', p.timeIST, p.lat, p.lng, p.mapUrl, p.remarks || 'GPS Verified']);
    }
    else if (action === 'saveAttendance') {
      const sh = ss.getSheetByName('Attendance');
      const vals = sh.getDataRange().getValues();
      (p.records || []).forEach(r => {
        let foundRow = -1;
        for (let i = 1; i < vals.length; i++) {
          if (String(vals[i][0]) === tid && String(vals[i][1]).slice(0,10) === String(r.date) && String(vals[i][2]) === String(r.empId)) {
            foundRow = i + 1;
            break;
          }
        }
        const rowData = [tid, r.date, r.empId, r.name, r.role, r.zone, r.ward, r.status, r.markedBy || 'Admin', r.timeIST, r.lat || '', r.lng || '', r.mapUrl || '', r.remarks || ''];
        if (foundRow > 0) sh.getRange(foundRow, 1, 1, rowData.length).setValues([rowData]);
        else sh.appendRow(rowData);
      });
    }
    else if (action === 'addEmployee') {
      const empSh = ss.getSheetByName('Employees');
      const curEmps = sheetToObjs(empSh).filter(e => String(e.TenantID) === tid && e.Status === 'Active');
      const limit = Number(tenant.MaxStaff || 15);
      if (curEmps.length >= limit) {
        return jsonRes({ status: 'error', message: 'Staff limit reached (' + limit + ' max for ' + tenant.Plan + ' plan). Contact Admin to upgrade.' });
      }
      empSh.appendRow([
        tid, p.id || ('EMP-' + Date.now().toString().slice(-4)), p.name, p.email, p.phone, p.pin || '1234', p.role, p.zone, p.ward, 'Active'
      ]);
    }
    else if (action === 'updateEmployeeStatus') {
      updateRowByTenantAndId(ss.getSheetByName('Employees'), tid, p.id, 9, p.status);
    }
    else if (action === 'removeEmployee') {
      deleteRowByTenantAndId(ss.getSheetByName('Employees'), tid, p.id);
    }
    else if (action === 'addPlace') {
      ss.getSheetByName('Places').appendRow([
        tid, p.id || ('PL-' + Date.now().toString().slice(-4)), p.state, p.lokSabha, p.assembly, p.district, p.block, p.panchayat, p.ward, p.booth
      ]);
    }

    return jsonRes({ status: 'ok', action });
  } catch (err) {
    return jsonRes({ status: 'error', message: err.toString() });
  }
}

function sheetToObjs(sh) {
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const head = vals[0];
  return vals.slice(1).filter(r => r.some(c => c !== '')).map(r => {
    const o = {};
    head.forEach((h, i) => o[h] = r[i]);
    return o;
  });
}

function updateRowByTenantAndId(sh, tid, id, colIdx0, val) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(tid) && String(vals[i][1]) === String(id)) {
      sh.getRange(i + 1, colIdx0 + 1).setValue(val);
      break;
    }
  }
}

function deleteRowByTenantAndId(sh, tid, id) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(tid) && String(vals[i][1]) === String(id)) {
      sh.deleteRow(i + 1);
      break;
    }
  }
}

function jsonRes(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
