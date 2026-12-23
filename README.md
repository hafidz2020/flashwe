ACC
===
/**
 * SIMPLE ACCOUNTING WEB APP API - GOOGLE APPS SCRIPT (Code.gs)
 * Mendukung: Multi-Company, Role Admin & Viewer, CRUD Jurnal, Tutup Buku Bulanan & Akhir Tahun.
 */

const CONFIG = {
  API_TOKEN: "ADMIN_ALTARA",     // Akses penuh (Tambah/Ubah/Hapus Jurnal & Tutup Buku)
  VIEWER_TOKEN: "VIEWER_ALTARA", // Akses baca saja (Lihat & Unduh Laporan)
  SHEETS: {
    COA: "COA",
    SALDO_AWAL: "Saldo_Awal",
    JURNAL: "Jurnal",
    PEMBANTU: "Master_Pembantu",
    TUTUP_BUKU: "Log_Tutup_Buku"
  }
};

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) ? String(e.parameter.token).trim() : "";
    const role = resolveUserRole(token);
    if (!role) {
      return jsonResponse({ status: "error", message: "Unauthorized: Token API tidak valid." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureRequiredSheets(ss);

    const coa = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.COA));
    const saldoAwal = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.SALDO_AWAL));
    const jurnal = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.JURNAL));
    const pembantu = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.PEMBANTU));
    const tutupBuku = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.TUTUP_BUKU));

    return jsonResponse({
      status: "ok",
      role: role, // "admin" atau "viewer"
      data: {
        coa,
        saldoAwal,
        jurnal,
        pembantu,
        tutupBuku
      }
    });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);

  try {
    const body = JSON.parse(e.postData.contents || "{}");
    const token = String(body.token || "").trim();
    const role = resolveUserRole(token);

    if (!role) {
      return jsonResponse({ status: "error", message: "Unauthorized: Token API tidak valid." });
    }
    if (role !== "admin") {
      return jsonResponse({ status: "error", message: "Forbidden: Akun Viewer hanya memiliki akses baca (Read-Only)." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureRequiredSheets(ss);
    const action = String(body.action || "");

    if (action === "addJournal") {
      return handleAddJournal(ss, body);
    } else if (action === "updateJournal") {
      return handleUpdateJournal(ss, body);
    } else if (action === "deleteJournal") {
      return handleDeleteJournal(ss, body);
    } else if (action === "closePeriod") {
      return handleClosePeriod(ss, body);
    } else {
      return jsonResponse({ status: "error", message: "Aksi tidak dikenali: " + action });
    }
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message });
  } finally {
    lock.releaseLock();
  }
}

/* ==================== HANDLERS ==================== */

function handleAddJournal(ss, body) {
  const idJurnal = String(body.idJurnal || "").trim();
  const tanggal = String(body.tanggal || "").trim();
  const noBukti = String(body.noBukti || "").trim();
  const lines = body.lines || [];

  if (!idJurnal || !tanggal || lines.length < 2) {
    throw new Error("Data jurnal tidak lengkap (ID Jurnal, Tanggal, dan minimal 2 baris akun wajib diisi).");
  }

  const periode = tanggal.substring(0, 7);
  if (isPeriodLocked(ss, periode)) {
    throw new Error("Periode " + periode + " sudah ditutup (Closed) dan terkunci.");
  }

  const jSheet = ss.getSheetByName(CONFIG.SHEETS.JURNAL);
  const existingJurnal = readSheetAsObjects(jSheet);
  if (existingJurnal.some(r => String(r.ID_Jurnal).trim() === idJurnal)) {
    throw new Error("ID Jurnal '" + idJurnal + "' sudah digunakan. Gunakan ID lain atau ubah jurnal yang ada.");
  }

  validateBalancedLines(lines);

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  const rowsToAppend = lines.map(l => [
    idJurnal,
    tanggal,
    noBukti,
    String(l.kodeAkun || "").trim(),
    String(l.kodePembantu || "").trim(),
    String(l.keterangan || "").trim(),
    Number(l.debit) || 0,
    Number(l.kredit) || 0,
    String(l.kategoriArusKas || "").trim(),
    nowStr
  ]);

  jSheet.getRange(jSheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
  return jsonResponse({ status: "ok", message: "Jurnal " + idJurnal + " berhasil disimpan." });
}

function handleUpdateJournal(ss, body) {
  const idJurnal = String(body.idJurnal || "").trim();
  const tanggal = String(body.tanggal || "").trim();
  const noBukti = String(body.noBukti || "").trim();
  const lines = body.lines || [];

  if (!idJurnal || !tanggal || lines.length < 2) {
    throw new Error("Data perubahan jurnal tidak lengkap.");
  }

  const newPeriode = tanggal.substring(0, 7);
  if (isPeriodLocked(ss, newPeriode)) {
    throw new Error("Periode tujuan (" + newPeriode + ") sudah ditutup (Closed).");
  }

  validateBalancedLines(lines);

  const jSheet = ss.getSheetByName(CONFIG.SHEETS.JURNAL);
  const data = jSheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error("Sheet Jurnal kosong.");

  const headers = data[0].map(h => String(h).trim());
  const idColIdx = headers.indexOf("ID_Jurnal");
  const tglColIdx = headers.indexOf("Tanggal");

  const rowsToDelete = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idColIdx]).trim() === idJurnal) {
      const oldTgl = formatCellDate(data[i][tglColIdx]);
      const oldPeriode = oldTgl.substring(0, 7);
      if (isPeriodLocked(ss, oldPeriode)) {
        throw new Error("Jurnal asal berada di periode " + oldPeriode + " yang sudah Closed.");
      }
      rowsToDelete.push(i + 1); // 1-based row index
    }
  }

  if (rowsToDelete.length === 0) {
    throw new Error("ID Jurnal '" + idJurnal + "' tidak ditemukan.");
  }

  // Hapus dari baris terbawah agar indeks tidak bergeser
  for (let i = rowsToDelete.length - 1; i >= 0; i--) {
    jSheet.deleteRow(rowsToDelete[i]);
  }

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  const rowsToAppend = lines.map(l => [
    idJurnal,
    tanggal,
    noBukti,
    String(l.kodeAkun || "").trim(),
    String(l.kodePembantu || "").trim(),
    String(l.keterangan || "").trim(),
    Number(l.debit) || 0,
    Number(l.kredit) || 0,
    String(l.kategoriArusKas || "").trim(),
    nowStr
  ]);

  jSheet.getRange(jSheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
  return jsonResponse({ status: "ok", message: "Perubahan jurnal " + idJurnal + " berhasil disimpan." });
}

function handleDeleteJournal(ss, body) {
  const idJurnal = String(body.idJurnal || "").trim();
  if (!idJurnal) throw new Error("ID Jurnal wajib disertakan.");

  const jSheet = ss.getSheetByName(CONFIG.SHEETS.JURNAL);
  const data = jSheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error("Sheet Jurnal kosong.");

  const headers = data[0].map(h => String(h).trim());
  const idColIdx = headers.indexOf("ID_Jurnal");
  const tglColIdx = headers.indexOf("Tanggal");

  const rowsToDelete = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idColIdx]).trim() === idJurnal) {
      const oldTgl = formatCellDate(data[i][tglColIdx]);
      const oldPeriode = oldTgl.substring(0, 7);
      if (isPeriodLocked(ss, oldPeriode)) {
        throw new Error("Jurnal berada di periode " + oldPeriode + " yang sudah Closed.");
      }
      rowsToDelete.push(i + 1);
    }
  }

  if (rowsToDelete.length === 0) {
    throw new Error("ID Jurnal '" + idJurnal + "' tidak ditemukan.");
  }

  for (let i = rowsToDelete.length - 1; i >= 0; i--) {
    jSheet.deleteRow(rowsToDelete[i]);
  }

  return jsonResponse({ status: "ok", message: "Jurnal " + idJurnal + " berhasil dihapus." });
}

function handleClosePeriod(ss, body) {
  const periode = String(body.periode || "").trim(); // Format YYYY-MM
  const retainedEarningsCode = String(body.retainedEarningsCode || "").trim();
  if (!/^\d{4}-\d{2}$/.test(periode)) {
    throw new Error("Format periode tidak valid (harus YYYY-MM).");
  }

  if (isPeriodLocked(ss, periode)) {
    throw new Error("Periode " + periode + " sudah dalam status Closed.");
  }

  const parts = periode.split("-");
  const year = parts[0];
  const month = parts[1];
  const isDecember = (month === "12");
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  let closingJournalId = "-";

  // Jika Desember, buat Jurnal Penutup (CLO-YYYY12) untuk akun Laba Rugi (Pendapatan, HPP, Beban)
  if (isDecember) {
    if (!retainedEarningsCode) {
      throw new Error("Kode akun Laba Ditahan wajib diisi untuk tutup buku akhir tahun.");
    }

    const coa = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.COA));
    const saldoAwal = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.SALDO_AWAL));
    const jurnal = readSheetAsObjects(ss.getSheetByName(CONFIG.SHEETS.JURNAL));

    const isCategories = ["Pendapatan", "HPP", "Beban"];
    const closingLines = [];
    let netProfit = 0;

    coa.forEach(acc => {
      if (isCategories.indexOf(String(acc.Kategori).trim()) === -1) return;
      const code = String(acc.Kode_Akun).trim();
      const normal = String(acc.Saldo_Normal || "D").trim().toUpperCase();

      let totD = 0;
      let totK = 0;

      saldoAwal.forEach(sa => {
        const p = String(sa.Periode || "").trim();
        if (p.startsWith(year) && String(sa.Kode_Akun).trim() === code) {
          totD += Number(sa.Debit) || 0;
          totK += Number(sa.Kredit) || 0;
        }
      });

      jurnal.forEach(j => {
        const tgl = String(j.Tanggal || "").trim();
        const jId = String(j.ID_Jurnal || "").trim();
        if (tgl.startsWith(year) && !jId.startsWith("CLO-") && String(j.Kode_Akun).trim() === code) {
          totD += Number(j.Debit) || 0;
          totK += Number(j.Kredit) || 0;
        }
      });

      const net = (normal === "D") ? (totD - totK) : (totK - totD);
      if (Math.abs(net) < 0.01) return;

      if (acc.Kategori === "Pendapatan") {
        netProfit += net;
      } else {
        netProfit -= net;
      }

      // Jurnal penutup membalik saldo akun nominal menjadi nol
      if (normal === "D") {
        if (net > 0) {
          closingLines.push({ kodeAkun: code, debit: 0, kredit: net });
        } else {
          closingLines.push({ kodeAkun: code, debit: Math.abs(net), kredit: 0 });
        }
      } else {
        if (net > 0) {
          closingLines.push({ kodeAkun: code, debit: net, kredit: 0 });
        } else {
          closingLines.push({ kodeAkun: code, debit: 0, kredit: Math.abs(net) });
        }
      }
    });

    if (closingLines.length > 0 && Math.abs(netProfit) >= 0.01) {
      if (netProfit > 0) {
        closingLines.push({ kodeAkun: retainedEarningsCode, debit: 0, kredit: netProfit });
      } else {
        closingLines.push({ kodeAkun: retainedEarningsCode, debit: Math.abs(netProfit), kredit: 0 });
      }

      closingJournalId = "CLO-" + year + "12";
      const jSheet = ss.getSheetByName(CONFIG.SHEETS.JURNAL);
      const closingDate = year + "-12-31";
      const rowsToAppend = closingLines.map(cl => [
        closingJournalId,
        closingDate,
        "CLOSING-" + year,
        cl.kodeAkun,
        "",
        "Jurnal Penutup Akhir Tahun " + year,
        cl.debit,
        cl.kredit,
        "",
        nowStr
      ]);
      jSheet.getRange(jSheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
    }
  }

  const logSheet = ss.getSheetByName(CONFIG.SHEETS.TUTUP_BUKU);
  logSheet.appendRow([periode, "Closed", closingJournalId, nowStr]);

  return jsonResponse({
    status: "ok",
    message: isDecember
      ? "Tutup buku akhir tahun " + periode + " berhasil. Jurnal penutup (" + closingJournalId + ") telah dibuat."
      : "Periode " + periode + " berhasil dikunci (Closed)."
  });
}

/* ==================== HELPERS ==================== */

function resolveUserRole(token) {
  if (!token) return null;
  if (token === CONFIG.API_TOKEN) return "admin";
  if (CONFIG.VIEWER_TOKEN && token === CONFIG.VIEWER_TOKEN) return "viewer";
  return null;
}

function validateBalancedLines(lines) {
  let totD = 0;
  let totK = 0;
  lines.forEach(l => {
    totD += Number(l.debit) || 0;
    totK += Number(l.kredit) || 0;
  });
  if (Math.abs(totD - totK) > 0.01 || totD <= 0) {
    throw new Error("Jurnal tidak seimbang (Debit: " + totD + ", Kredit: " + totK + ").");
  }
}

function isPeriodLocked(ss, periode) {
  const logSheet = ss.getSheetByName(CONFIG.SHEETS.TUTUP_BUKU);
  if (!logSheet) return false;
  const rows = readSheetAsObjects(logSheet);
  return rows.some(r => String(r.Periode).trim() === periode && String(r.Status).trim().toLowerCase() === "closed");
}

function ensureRequiredSheets(ss) {
  const schemas = {
    [CONFIG.SHEETS.COA]: ["Kode_Akun", "Nama_Akun", "Kategori", "Sub_Kategori", "Saldo_Normal", "Pos_Arus_Kas"],
    [CONFIG.SHEETS.SALDO_AWAL]: ["Periode", "Kode_Akun", "Kode_Pembantu", "Debit", "Kredit"],
    [CONFIG.SHEETS.JURNAL]: ["ID_Jurnal", "Tanggal", "No_Bukti", "Kode_Akun", "Kode_Pembantu", "Keterangan", "Debit", "Kredit", "Kategori_Arus_Kas", "Created_At"],
    [CONFIG.SHEETS.PEMBANTU]: ["Kode_Pembantu", "Nama_Entitas", "Tipe", "Kontak"],
    [CONFIG.SHEETS.TUTUP_BUKU]: ["Periode", "Status", "ID_Jurnal_Penutup", "Closed_At"]
  };

  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(schemas[name]);
    }
  });
}

function readSheetAsObjects(sheet) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0].map(h => String(h).trim());
  const result = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(cell => cell === "" || cell === null)) continue;

    const obj = {};
    headers.forEach((h, idx) => {
      let val = row[idx];
      if (val instanceof Date) {
        val = formatCellDate(val);
      }
      obj[h] = val;
    });
    result.push(obj);
  }
  return result;
}

function formatCellDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val || "").trim();
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
