/**
 * 伊美執照班模擬考報名系統 - Code.js (終極極速 + 結帳分班防呆 + CRM 儀表板 + 長條型批次點名)
 */

// ==========================================
// ⚙️ 系統設定區 (各分校獨立設定)
// ==========================================
var REFUND_FOLDER_ID = "1V1AWD5BnZ6_bzq6GJf7P__QlxuKZsDEM"; 
// ==========================================

function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'front';
  var tpl = (page === 'back') ? 'Admin' : 'Student';
  var title = (page === 'back') ? '模考管理後台' : '伊美執照班模擬考報名系統';
  return HtmlService.createTemplateFromFile(tpl).evaluate()
      .setTitle(title)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function GetOrInitSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  }
  return sheet;
}

function getMockExamSettings() {
  var sheet = GetOrInitSheet("模考設定", ["工作人員", "班別", "梯次", "班級", "場次名稱", "名額上限", "候補名額", "目前報名人數"]);
  var data = sheet.getDataRange().getValues().slice(1);
  var s = { sessions: [], sessionLimits: {}, availability: {}, tiers: [], classGroups: [], sessionMapByClass: {} };

  data.forEach(function(row) {
    var tier = String(row[2]).trim(), classGroup = String(row[3]).trim(), sess = String(row[4]).trim(), limit = parseInt(row[5]) || 0;
    if (tier && !s.tiers.includes(tier)) s.tiers.push(tier);
    if (classGroup && !s.classGroups.includes(classGroup)) s.classGroups.push(classGroup);
    if (sess && !s.sessions.includes(sess)) {
      s.sessions.push(sess);
      if (tier && classGroup) {
        if (!s.sessionMapByClass[classGroup]) s.sessionMapByClass[classGroup] = {};
        if (!s.sessionMapByClass[classGroup][tier]) s.sessionMapByClass[classGroup][tier] = [];
        s.sessionMapByClass[classGroup][tier].push(sess);
      }
      s.sessionLimits[sess] = limit;
      s.availability[sess] = { count: 0, limit: limit, isFull: false };
    }
  });

  var regSheet = GetOrInitSheet("模考登記表", ["梯次", "班級", "學號", "姓名", "報名場次", "總費用", "押金", "結帳狀態", "經手人", "備註/出缺席", "收款日期", "退費日期", "退費簽名", "電聯狀態", "電聯追蹤紀錄", "報名時間"]);
  var regData = regSheet.getDataRange().getValues().slice(1);
  regData.forEach(function(row) {
    var status = String(row[7]).trim(), note = String(row[9]); 
    if (status === "已取消") return; // ✅ 排除已取消（已退費的位子仍佔名額）
    var chosen = String(row[4]).split(/[\n,]/).map(function(x){ return x.trim(); }).filter(Boolean); 
    chosen.forEach(function(sess) {
      if (s.availability[sess] && !note.includes("[請假] " + sess) && !note.includes("[候補: " + sess + "]")) {
        s.availability[sess].count++;
      }
    });
  });

  var outCounts = [];
  data.forEach(function(row) {
    var sess = String(row[4]).trim();
    if (sess && s.availability[sess]) {
      var a = s.availability[sess];
      if (a.limit > 0 && a.count >= a.limit) a.isFull = true;
      outCounts.push([a.count]);
    } else outCounts.push([""]);
  });
  if (outCounts.length > 0) sheet.getRange(2, 8, outCounts.length, 1).setValues(outCounts);

  return s;
}

function verifyStudent(req) {
  var data = GetOrInitSheet("模考登記表").getDataRange().getValues().slice(1);
  var qSid = String(req.sid || "").trim().replace(/\s+/g, "");
  var qName = String(req.name || "").trim().replace(/\s+/g, "");
  var matches = []; 
  for (var i = 0; i < data.length; i++) {
    var rSid = String(data[i][2]).trim().replace(/\s+/g, ""); 
    var rName = String(data[i][3]).trim().replace(/\s+/g, ""); 
    var nameMatch = (rName === qName);
    var sidMatch = (!qSid || !rSid || rSid.includes(qSid) || qSid.includes(rSid));
    if (nameMatch && sidMatch) {
      matches.push({ 
        tier: String(data[i][0]).trim(), 
        classGroup: String(data[i][1]).trim(), 
        rowIndex: i + 2,
        registeredSessions: String(data[i][4]).trim(),
        note: String(data[i][9]).trim()
      });
    }
  }
  return matches.length > 0 ? { isMatch: true, matches: matches } : { isMatch: false };
}

function submitMockRegistration(form) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = GetOrInitSheet("模考登記表");
    var avail = getMockExamSettings().availability;
    var waitlistSessions = [];
    form.sessions.forEach(function(sess) { if (avail[sess] && avail[sess].isFull) waitlistSessions.push(sess); });

    var isWaitlist = waitlistSessions.length > 0;
    var waitlistNote = "";
    waitlistSessions.forEach(function(s) { waitlistNote += (waitlistNote ? "\n" : "") + "[候補: " + s + "]"; });
    
    var msg = isWaitlist ? "報名成功，但部分場次已額滿，已為您排入候補！" : "報名成功！";
    var sessStr = form.sessions.join("\n");
    
    // ⭐ 取得當下報名時間
    var ts = Utilities.formatDate(new Date(), "GMT+8", "yyyy/MM/dd HH:mm:ss");

    if (form.rowIndex) {
      var note = String(sheet.getRange(form.rowIndex, 10).getValue() || "").trim();
      if (waitlistNote) note = (note + "\n" + waitlistNote).trim();
      sheet.getRange(form.rowIndex, 1).setValue(form.tier || "未選"); 
      sheet.getRange(form.rowIndex, 2).setValue(form.classGroup || "未選"); 
      sheet.getRange(form.rowIndex, 3).setValue(form.sid || "");            
      sheet.getRange(form.rowIndex, 4).setValue(form.name);                  
      sheet.getRange(form.rowIndex, 5).setValue(sessStr);                    
      sheet.getRange(form.rowIndex, 6).setValue(1100);                       
      sheet.getRange(form.rowIndex, 7).setValue(1000);                       
      sheet.getRange(form.rowIndex, 8).setValue("待核對");                   
      sheet.getRange(form.rowIndex, 10).setValue(note);
      sheet.getRange(form.rowIndex, 14).setValue("已報名");
      sheet.getRange(form.rowIndex, 16).setValue(ts); // ⭐ 舊生更新時，寫入 P 欄
    } else {
      var newNote = "[新增生]" + (waitlistNote ? "\n" + waitlistNote : "");
      // ⭐ 新生寫入時，將 ts 放在陣列最後面
      sheet.appendRow([form.tier || "未選", form.classGroup || "未選", form.sid || "", form.name, sessStr, 1100, 1000, "待核對", "", newNote.trim(), "", "", "", "已報名", "", ts]);
    }
    return { status: "success", message: msg, isWaitlist: isWaitlist, waitlistSessions: waitlistSessions };
  } catch(e) { return { status: "error", message: e.message }; } 
  finally { lock.releaseLock(); }
}

function getDashboardData() {
  var setSheet = GetOrInitSheet("模考設定", ["工作人員", "班別", "梯次", "班級", "場次名稱", "名額上限", "候補名額", "目前報名人數"]);
  var setData = setSheet.getDataRange().getValues().slice(1);
  var staff = [], shifts = [];
  var s = { sessions: [], sessionLimits: {}, availability: {}, tiers: [], classGroups: [], sessionMapByClass: {} };

  setData.forEach(function(row) {
    if (row[0] && !staff.includes(String(row[0]).trim())) staff.push(String(row[0]).trim());
    if (row[1] && !shifts.includes(String(row[1]).trim())) shifts.push(String(row[1]).trim());
    var tier = String(row[2]).trim(), classGroup = String(row[3]).trim(), sess = String(row[4]).trim(), limit = parseInt(row[5]) || 0;
    if (tier && !s.tiers.includes(tier)) s.tiers.push(tier);
    if (classGroup && !s.classGroups.includes(classGroup)) s.classGroups.push(classGroup);
    if (sess && !s.sessions.includes(sess)) {
      s.sessions.push(sess);
      if (tier && classGroup) {
        if (!s.sessionMapByClass[classGroup]) s.sessionMapByClass[classGroup] = {};
        if (!s.sessionMapByClass[classGroup][tier]) s.sessionMapByClass[classGroup][tier] = [];
        s.sessionMapByClass[classGroup][tier].push(sess);
      }
      s.sessionLimits[sess] = limit;
      s.availability[sess] = { count: 0, limit: limit, isFull: false };
    }
  });

  var regSheet = GetOrInitSheet("模考登記表", ["梯次", "班級", "學號", "姓名", "報名場次", "總費用", "押金", "結帳狀態", "經手人", "備註/出缺席", "收款日期", "退費日期", "退費簽名", "電聯狀態", "電聯追蹤紀錄", "報名時間"]);
  var allData = regSheet.getDataRange().getDisplayValues().slice(1);
  var allSeats = [];

  allData.forEach(function(row, index) {
    var status = row[7], note = String(row[9]);
    var sid = String(row[2]), name = String(row[3]);
    var chosen = String(row[4]).split(/[\n,]/).map(function(x){ return x.trim(); }).filter(Boolean);

    // ✅ 只排除「已取消」，已退費的位子仍計入名額
    if (String(status).trim() !== "已取消") {
      chosen.forEach(function(sess) {
        if (s.availability[sess] && !note.includes("[請假] " + sess) && !note.includes("[候補: " + sess + "]")) {
          s.availability[sess].count++;
        }
      });
    }

    if (status === "已收款" || status === "已結帳" || status === "已退費" || status === "已取消") {
      chosen.forEach(function(sess) {
        var absStatus = "";
        if (note.includes("[缺席] " + sess)) absStatus = "缺席";
        else if (note.includes("[請假] " + sess)) absStatus = "請假";
        allSeats.push({
          session: sess, sid: sid, name: name, rowIndex: index + 2, absStatus: absStatus,
          waitlist: note.includes("[候補: " + sess + "]") 
        });
      });
    }
  });

  // ✅ 迴圈結束後，統一更新 isFull 標記（避免逐 row 重算）
  for (var k in s.availability) {
    var a = s.availability[k];
    if (a.limit > 0 && a.count >= a.limit) a.isFull = true;
  }

  s.staff = staff;
  s.shifts = shifts;
  return { settings: s, allData: allData, allSeats: allSeats };
}

function batchCollectPayment(req) {
  var sheet = GetOrInitSheet("模考登記表"), suffix = req.staff + " (" + req.shift + ")", today = new Date(), count = 0;
  (req.rowIndices || []).forEach(function(r) {
    var ri = parseInt(r);
    sheet.getRange(ri, 8).setValue("已收款"); 
    sheet.getRange(ri, 9).setValue(suffix);   
    sheet.getRange(ri, 11).setValue(today);
    sheet.getRange(ri, 14).setValue("已報名");  
    count++;
  });
  return { status: "success", message: "批次收款完成，共 " + count + " 筆" };
}

function getPosData(dateStr) {
  var data = GetOrInitSheet("模考登記表").getDataRange().getValues().slice(1);
  var dT = 0, nT = 0, tT = 0;
  data.forEach(function(row) {
    var pd = row[10] ? Utilities.formatDate(new Date(row[10]), "GMT+8", "yyyy-MM-dd") : "";
    var st = row[7], sh = row[8], amt = parseInt(row[5]) || 0; 
    
    if (pd === dateStr && (st === "已結帳" || st === "已收款" || st === "已退費" || st === "已取消")) {
      tT += amt;
      if (String(sh).includes("早") || String(sh).includes("(D)") || String(sh).includes("(d)")) dT += amt; else nT += amt;
    }
  });
  return { dayTotal: dT, nightTotal: nT, todayTotal: tT };
}

// ⭐ 整批場次出缺席一次性寫入
function batchUpdateSessionAttendance(updates) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = GetOrInitSheet("模考登記表");
    var ts = Utilities.formatDate(new Date(), "GMT+8", "MM/dd HH:mm");

    updates.forEach(function(u) {
      var row = parseInt(u.rowIndex);
      var s = u.session;
      var note = String(sheet.getRange(row, 10).getValue() || "");

      var escapeS = s.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
      var regex = new RegExp("\\[(請假|缺席)\\]\\s+" + escapeS + "(?:\\s+@[0-9]{2}/[0-9]{2}\\s+[0-9]{2}:[0-9]{2})?", "g");
      note = note.replace(regex, ""); 
      var waitlistRegex = new RegExp("\\[候補:\\s*" + escapeS + "\\]", "g");
      note = note.replace(waitlistRegex, "");

      if (u.newStatus === "請假" || u.newStatus === "缺席") {
        note = note.trim() + "\n[" + u.newStatus + "] " + s + " @" + ts;
      } else if (u.newStatus === "候補") {
        note = note.trim() + "\n[候補: " + s + "]";
      }

      note = note.replace(/\n{2,}/g, '\n').trim();
      sheet.getRange(row, 10).setValue(note);
    });

    return { status: "success", message: "出缺席變更已成功批次寫入！" };
  } catch(e) {
    return { status: "error", message: e.message };
  } finally {
    lock.releaseLock();
  }
}

function updateStudentData(req) {
  var sheet = GetOrInitSheet("模考登記表"), row = parseInt(req.rowIndex);

  if (req.action === "updateCRM") {
    sheet.getRange(row, 14).setValue(req.status);
    sheet.getRange(row, 15).setValue(req.crmNote);
    return { status: "success", message: "電聯追蹤紀錄已儲存！" };
  }

  if (req.action === "edit") {
    if (req.data.tier !== undefined) sheet.getRange(row, 1).setValue(req.data.tier);
    if (req.data.classGroup !== undefined) sheet.getRange(row, 2).setValue(req.data.classGroup);
    if (req.data.sid !== undefined) sheet.getRange(row, 3).setValue(req.data.sid);
    if (req.data.name !== undefined) sheet.getRange(row, 4).setValue(req.data.name);
    if (req.data.sessions !== undefined) sheet.getRange(row, 5).setValue(req.data.sessions);
    return { status: "success", message: "資料已修改" };
  }
  
  if (req.action === "updateNote") {
    sheet.getRange(row, 10).setValue(req.note);
    return { status: "success", message: "備註已成功儲存！" };
  }

  if (req.action === "collectPayment") {
    sheet.getRange(row, 8).setValue("已收款"); 
    sheet.getRange(row, 9).setValue(req.staff + " (" + req.shift + ")"); 
    sheet.getRange(row, 11).setValue(new Date()); 
    sheet.getRange(row, 14).setValue("已報名"); 
    return { status: "success", message: "成功收款 ($1,100)" };
  }

  // ⭐⭐ 候補轉正後端嚴格防呆 ⭐⭐
  if (req.action === "updateAttendanceAdvanced") {
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);

      // 重新讀取最新名額（防止時間差超收）
      var freshSettings = getMockExamSettings();

      // 先驗證所有「轉正」操作，只要有一個場次滿就整批拒絕
      var changes = req.changes || [];
      for (var ci = 0; ci < changes.length; ci++) {
        var chg = changes[ci];
        if (chg.newStatus === "正常" && (chg.oldStatus === "候補" || chg.oldStatus === "請假")) {
          var avail = freshSettings.availability ? freshSettings.availability[chg.session] : null;
          if (avail && avail.limit > 0 && avail.count >= avail.limit) {
            return {
              status: "error",
              message: "❌ 後端驗證失敗：「" + chg.session + "」名額已滿（" + avail.count + "/" + avail.limit + " 人）。\n無法轉為正取，請確認有空位後再操作。"
            };
          }
        }
      }

      // 驗證通過，寫入備註
      var ts = Utilities.formatDate(new Date(), "GMT+8", "MM/dd HH:mm");
      var note = String(sheet.getRange(row, 10).getValue() || "");

      changes.forEach(function(chg) {
        var s = chg.session;
        var escapeS = s.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
        var regex = new RegExp("\\[(請假|缺席)\\]\\s+" + escapeS + "(?:\\s+@[0-9]{2}/[0-9]{2}\\s+[0-9]{2}:[0-9]{2})?", "g");
        note = note.replace(regex, ""); 
        var waitlistRegex = new RegExp("\\[候補:\\s*" + escapeS + "\\]", "g");
        note = note.replace(waitlistRegex, "");

        if (chg.newStatus === "請假" || chg.newStatus === "缺席") {
          note = note.trim() + "\n[" + chg.newStatus + "] " + s + " @" + ts;
        } else if (chg.newStatus === "候補") {
          note = note.trim() + "\n[候補: " + s + "]";
        }
        // newStatus === "正常" → 只需移除舊標記即可
      });

      note = note.replace(/\n{2,}/g, '\n').trim();
      sheet.getRange(row, 10).setValue(note);
      return { status: "success", message: "狀態已更新！" };
    } catch(e) {
      return { status: "error", message: "操作失敗: " + e.message };
    } finally {
      lock.releaseLock();
    }
  }

  if (req.action === "processRefund") {
    var st = sheet.getRange(row, 8).getValue();
    if (st !== "已收款" && st !== "已結帳") return { status: "error", message: "尚未收款完成無法結算" };
    sheet.getRange(row, 8).setValue("已退費");
    
    var rnote = String(sheet.getRange(row, 10).getValue() || "");
    var tsDate = Utilities.formatDate(new Date(), "GMT+8", "yyyy/MM/dd");
    var staffStr = req.staff ? " 經手:" + req.staff : "";
    sheet.getRange(row, 10).setValue((rnote + "\n[結業結算 $" + req.refundAmount + " @" + tsDate + staffStr + "]").trim());
    sheet.getRange(row, 12).setValue(new Date()); 

    if (req.signature) {
      try {
        var base64Data = req.signature.split(',')[1];
        var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/png', req.name + '_結業_' + tsDate.replace(/\//g, "") + '.png');
        var folder;
        
        if (REFUND_FOLDER_ID && REFUND_FOLDER_ID !== "請將這裡替換成你的資料夾ID") {
          try { folder = DriveApp.getFolderById(REFUND_FOLDER_ID); } 
          catch(e) {
             var folders = DriveApp.getFoldersByName("結業簽名檔(備用)");
             folder = folders.hasNext() ? folders.next() : DriveApp.createFolder("結業簽名檔(備用)");
          }
        } else {
           var folders = DriveApp.getFoldersByName("結業簽名檔(預設)");
           folder = folders.hasNext() ? folders.next() : DriveApp.createFolder("結業簽名檔(預設)");
        }

        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        
        var imgUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
        var cell = sheet.getRange(row, 13); 
        cell.setFormula('=IMAGE("' + imgUrl + '", 1)');
        sheet.setRowHeight(row, 60); 
      } catch(e) {
        sheet.getRange(row, 13).setValue("圖片儲存失敗：" + e.message);
      }
    }
    return { status: "success", message: "結算簽名已受理存檔！" };
  }
  return { status: "error", message: "未知動作" };
}

function getCheckoutData(dateStr) {
  var data = GetOrInitSheet("模考登記表").getDataRange().getValues().slice(1);
  var total = 0, stats = { morning: { subTotal: 0, records: [] }, evening: { subTotal: 0, records: [] } };
  var pending = { morning: false, evening: false };

  data.forEach(function(row) {
    var rd = row[10] ? Utilities.formatDate(new Date(row[10]), "GMT+8", "yyyy-MM-dd") : "";
    var st = row[7], handlerInfo = String(row[8]), amt = parseInt(row[5]) || 0;
    var sid = String(row[2]) || "無學號", name = String(row[3]);

    if (rd === dateStr && (st === "已收款" || st === "已結帳" || st === "已退費" || st === "已取消")) {
      total += amt;
      var shiftType = (handlerInfo.includes("早") || handlerInfo.includes("(D)") || handlerInfo.includes("(d)")) ? "morning" : "evening";
      var record = { sid: sid, name: name, amount: amt, status: st };
      
      if (shiftType === "morning") {
        stats.morning.subTotal += amt;
        stats.morning.records.push(record);
        if (st === "已收款") pending.morning = true;
      } else {
        stats.evening.subTotal += amt;
        stats.evening.records.push(record);
        if (st === "已收款") pending.evening = true;
      }
    }
  });
  return { total: total, stats: stats, pending: pending };
}

function lockShift(staff, shift, dateStr) {
  var sheet = GetOrInitSheet("模考登記表"), data = sheet.getDataRange().getValues(), suffix = staff + " (" + shift + ")", count = 0;
  var targetShiftType = (shift.includes("早") || shift === "D" || shift === "d" || shift.includes("(D)")) ? "morning" : "evening";

  for (var i = 1; i < data.length; i++) {
    var rd = data[i][10] ? Utilities.formatDate(new Date(data[i][10]), "GMT+8", "yyyy-MM-dd") : ""; 
    var recordShiftType = (String(data[i][8]).includes("早") || String(data[i][8]).includes("(D)") || String(data[i][8]).includes("(d)")) ? "morning" : "evening";

    if (rd === dateStr && data[i][7] === "已收款" && recordShiftType === targetShiftType) {  
      sheet.getRange(i + 1, 8).setValue("已結帳");    
      sheet.getRange(i + 1, 9).setValue(suffix); 
      count++;
    }
  }
  return { status: "success", message: "結帳完成 (" + dateStr + ") 共 " + count + " 筆帳務" };
}

function forceAuth() {
  DriveApp.getFoldersByName("強制授權用");
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("模考登記表").getRange("M1").getValue();
}