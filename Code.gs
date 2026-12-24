/**
 * PrajaPulse Enterprise v2.0 — Complete Backend (Google Apps Script)
 * Features: Role-Based Employees, One-User-One-Attendance with GPS, Multi-Election Surveys
 */

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = {
    'Surveys': [
      'ID','Date','ElectionType','Associate','Respondent','Phone',
      'State','LokSabha','Assembly','District','Block','Panchayat','Ward','Booth','Religion',
      'Q1_LocalDev','Q2_BiggestIssue','Q3_RepSatisfaction','Q4_RepAccessibility','Q5_GovtSchemes',
      'Q6_MostActiveParty','Q7_OppositionActive','Q8_WorkersAccessible','Q9_NewPartyNeeded','Q10_OverallSatisfaction',
      'O1_Problem','O2_Expectation','O3_Weakness','O4_ImmediateService','O5_NewPartyFocus','O6_Suggestion','O7_Feedback',
      'Status','UpdatedAt'
    ],
    'Attendance': ['Date','EmployeeID','EmployeeName','Role','Zone','AssignedWard','Status','MarkedBy','TimeIST','Lat','Lng','MapURL','Remarks'],
    'Employees': ['ID','Name','Email','Phone','PIN','Role','Zone','AssignedWard','Status'],
    'Places': ['ID','State','LokSabha','Assembly','District','Block','Panchayat','Ward','Booth']
  };
  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(defs[name]);
    }
  });
  return ss;
}

function doGet() {
  try {
    const ss = setupSheets();
    return jsonRes({
      status: 'ok',
      sheetUrl: ss.getUrl(),
      surveys: sheetToObjs(ss.getSheetByName('Surveys')),
      attendance: sheetToObjs(ss.getSheetByName('Attendance')),
      employees: sheetToObjs(ss.getSheetByName('Employees')),
      places: sheetToObjs(ss.getSheetByName('Places'))
    });
  } catch (err) {
    return jsonRes({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const ss = setupSheets();
    const p = JSON.parse(e.postData.contents);
    const action = p.action || '';

    if (action === 'addSurvey') {
      ss.getSheetByName('Surveys').appendRow([
        p.id || ('SP-' + Date.now()), p.date, p.electionType, p.associate, p.respondent, p.phone,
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
        if (String(vals[i][0]) === String(p.date) && String(vals[i][1]) === String(p.empId)) {
          return jsonRes({ status: 'error', message: 'Attendance already marked for today!' });
        }
      }
      sh.appendRow([p.date, p.empId, p.name, p.role, p.zone, p.ward, 'Present', 'Self (GPS)', p.timeIST, p.lat, p.lng, p.mapUrl, p.remarks || 'GPS Verified']);
    }
    else if (action === 'saveAttendance') {
      const sh = ss.getSheetByName('Attendance');
      const vals = sh.getDataRange().getValues();
      (p.records || []).forEach(r => {
        let foundRow = -1;
        for (let i = 1; i < vals.length; i++) {
          if (String(vals[i][0]) === String(r.date) && String(vals[i][1]) === String(r.empId)) {
            foundRow = i + 1;
            break;
          }
        }
        const rowData = [r.date, r.empId, r.name, r.role, r.zone, r.ward, r.status, r.markedBy || 'Admin', r.timeIST, r.lat || '', r.lng || '', r.mapUrl || '', r.remarks || ''];
        if (foundRow > 0) sh.getRange(foundRow, 1, 1, rowData.length).setValues([rowData]);
        else sh.appendRow(rowData);
      });
    }
    else if (action === 'addEmployee') {
      ss.getSheetByName('Employees').appendRow([
        p.id || ('EMP-' + Date.now()), p.name, p.email, p.phone, p.pin || '1234', p.role, p.zone, p.ward, 'Active'
      ]);
    }
    else if (action === 'updateEmployeeStatus') {
      updateRowById(ss.getSheetByName('Employees'), p.id, 8, p.status);
    }
    else if (action === 'removeEmployee') {
      deleteRowById(ss.getSheetByName('Employees'), p.id);
    }
    else if (action === 'addPlace') {
      ss.getSheetByName('Places').appendRow([
        p.id || ('PL-' + Date.now()), p.state, p.lokSabha, p.assembly, p.district, p.block, p.panchayat, p.ward, p.booth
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

function updateRowById(sh, id, colIdx0, val) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(id)) { sh.getRange(i + 1, colIdx0 + 1).setValue(val); break; }
  }
}

function deleteRowById(sh, id) {
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(id)) { sh.deleteRow(i + 1); break; }
  }
}

function jsonRes(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
