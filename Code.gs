const SPREADSHEET_ID = '14OYCL9z0EswoIT_ma1YjvoTx5ffZtOAgVSEjHCsNa6s';
const SHEET_NAME = 'Absensi';
const DRIVE_FOLDER_ID = '1BjfDVr13USBx6qh4_gXffxy79UKWlIlh';
const PARTICIPANTS_SHEET_NAME = 'Master Peserta';
const ALIASES_SHEET_NAME = 'Alias Nama';
const ATTENDANCE_HEADERS = [
  'id', 'date', 'dateLabel', 'name', 'department', 'attendanceType',
  'status', 'arrival', 'reason', 'location', 'photo', 'createdAt',
  'supportingDocument', 'participantId'
];
const PARTICIPANT_HEADERS = [
  'participantId', 'fullName', 'nim', 'faculty', 'department',
  'studyProgram', 'university', 'phone', 'email', 'internshipStart',
  'internshipEnd', 'internshipStatus', 'createdAt', 'updatedAt', 'deletedAt'
];
const ALIAS_HEADERS = [
  'aliasId', 'attendanceId', 'participantId', 'aliasName', 'normalizedName',
  'status', 'department', 'submittedDate', 'createdAt', 'verifiedAt'
];

function authorizeServices() {
  SpreadsheetApp.openById(SPREADSHEET_ID).getName();
  DriveApp.getFolderById(DRIVE_FOLDER_ID).getName();
  return 'Spreadsheet dan Google Drive siap digunakan';
}

function doGet(e) {
  if (e && e.parameter) {
    if (e.parameter.action === 'cleanup') {
      const result = cleanupOldFiles30Days();
      return json({
        ok: true,
        message: `Pembersihan berhasil: ${result.deletedCount} foto absensi (>30 hari) telah dipindahkan ke tempat sampah Google Drive. Data absensi admin dan bukti pendukung tetap tersimpan.`,
        deletedCount: result.deletedCount,
        skippedCount: result.skippedCount
      });
    }
    if (e.parameter.action === 'setupTrigger') {
      const msg = setupDailyCleanupTrigger();
      return json({ ok: true, message: msg });
    }
    if (e.parameter.action === 'googleAuthConfig') {
      const clientId = PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_ID') || '';
      return json(clientId
        ? { ok: true, clientId: clientId }
        : { ok: false, message: 'Properti Script GOOGLE_CLIENT_ID belum dikonfigurasi.' });
    }
  }

  const sheet = getSheet();
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  const displayValues = dataRange.getDisplayValues();
  if (values.length <= 1) {
    return json({ ok: true, records: [], identityMap: getIdentityMap() });
  }

  const headers = values.shift();
  const arrivalIndex = headers.indexOf('arrival');
  const records = values.map((row, rowIndex) => {
    const record = headers.reduce((acc, header, index) => {
      acc[header] = row[index];
      return acc;
    }, {});
    if (arrivalIndex !== -1 && record.arrival) {
      const displayedArrival = normalizeSheetTime(displayValues[rowIndex + 1][arrivalIndex]);
      if (displayedArrival) record.arrival = displayedArrival;
    }
    record._row = rowIndex + 2;
    return record;
  }).map(record => {
    record.photo = normalizePhotoUrl(record.photo);
    if (!record.supportingDocument && record.proof) {
      record.supportingDocument = record.proof;
    }
    return record;
  });

  return json({ ok: true, records: records, identityMap: getIdentityMap() });
}

function normalizeSheetTime(value) {
  const match = String(value || '').match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?\s*$/i);
  if (!match) return '';
  let hour = Number(match[1]);
  if (match[3]) {
    const meridiem = match[3].toUpperCase();
    if (hour < 1 || hour > 12) return '';
    if (meridiem === 'AM' && hour === 12) hour = 0;
    if (meridiem === 'PM' && hour !== 12) hour += 12;
  }
  if (hour > 23 || Number(match[2]) > 59) return '';
  return `${String(hour).padStart(2, '0')}:${match[2]}`;
}

function doPost(event) {
  let data;
  try {
    data = JSON.parse(event.postData.contents);
  } catch (error) {
    return json({ ok: false, message: `Data permintaan tidak valid: ${error.message}` });
  }

  if (data.action) {
    try {
      return json(handleMasterDataAction(data));
    } catch (error) {
      return json({ ok: false, message: error.message });
    }
  }

  let rowNumber = 0;
  let rowWritten = false;
  try {
    const sheet = getSheet();
    const id = data.id || new Date().getTime();
    const identity = resolveAttendanceIdentity(data.name, data.participantId, id, data.department, data.date);
    const lastRow = sheet.getLastRow();
    const existing = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext()
      : null;
    rowNumber = existing ? existing.getRow() : lastRow + 1;
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = existing
      ? sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0]
      : Array(headers.length).fill('');
    const record = {
      id: id,
      date: data.date || '',
      dateLabel: data.dateLabel || '',
      name: data.name || '',
      department: data.department || '',
      attendanceType: data.attendanceType || '',
      status: data.status || '',
      arrival: data.arrival || '',
      reason: data.reason || '',
      location: formatLocation(data.location),
      createdAt: data.createdAt || new Date().toISOString(),
      participantId: identity.participantId
    };
    headers.forEach((header, index) => {
      if (Object.prototype.hasOwnProperty.call(record, header)) row[index] = record[header];
    });
    const arrivalColumn = headers.indexOf('arrival') + 1;
    if (arrivalColumn > 0) sheet.getRange(rowNumber, arrivalColumn).setNumberFormat('@');
    sheet.getRange(rowNumber, 1, 1, headers.length).setValues([row]);
    SpreadsheetApp.flush();
    rowWritten = true;

    const photo = savePhoto(data.photo, data.name);
    if (!photo.url) throw new Error('Foto tidak valid atau gagal disimpan ke Google Drive');
    sheet.getRange(rowNumber, headers.indexOf('photo') + 1).setValue(photo.url);
    SpreadsheetApp.flush();
    if (sheet.getRange(rowNumber, headers.indexOf('photo') + 1).getValue() !== photo.url) {
      throw new Error('Tautan foto tidak berhasil ditulis ke spreadsheet');
    }

    if (data.supportingDocument) {
      const document = saveSupportingDocument(data.supportingDocument, data.supportingDocumentName, data.name);
      if (!document.url) throw new Error('Bukti pendukung tidak valid atau gagal disimpan ke Google Drive');
      sheet.getRange(rowNumber, headers.indexOf('supportingDocument') + 1).setValue(document.url);
      SpreadsheetApp.flush();
      if (sheet.getRange(rowNumber, headers.indexOf('supportingDocument') + 1).getValue() !== document.url) {
        throw new Error('Tautan bukti pendukung tidak berhasil ditulis ke spreadsheet');
      }
    }

    if (photo.sharingError) {
      return json({
        ok: true,
        row: rowNumber,
        warning: `Foto dan link sudah disimpan, tetapi izin berbagi Drive gagal: ${photo.sharingError}`
      });
    }

    return json({
      ok: true,
      row: rowNumber,
      participantId: identity.participantId,
      pendingAlias: identity.pendingAlias,
      message: identity.pendingAlias
        ? 'Absensi tersimpan dan variasi nama menunggu verifikasi admin'
        : 'Absensi berhasil disimpan'
    });
  } catch (error) {
    if (rowWritten) {
      return json({ ok: false, row: rowNumber, message: `Data absensi tersimpan di spreadsheet (baris ${rowNumber}), tetapi foto atau bukti pendukung gagal disimpan: ${error.message}` });
    }
    return json({ ok: false, message: error.message });
  }
}

function getSheet() {
  if (SPREADSHEET_ID === 'ISI_ID_GOOGLE_SHEET_DI_SINI') {
    throw new Error('SPREADSHEET_ID belum dikonfigurasi');
  }

  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, ATTENDANCE_HEADERS.length).setValues([ATTENDANCE_HEADERS]);
  } else if (sheet.getLastColumn() > 0) {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    ATTENDANCE_HEADERS.forEach(header => {
      if (headers.indexOf(header) === -1) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(header);
        headers.push(header);
      }
    });
  }

  return sheet;
}

function getManagedSheet(name, requiredHeaders) {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    return sheet;
  }

  const headers = sheet.getLastColumn()
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    : [];
  requiredHeaders.forEach(header => {
    if (headers.indexOf(header) === -1) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(header);
      headers.push(header);
    }
  });
  return sheet;
}

function getParticipantsSheet() {
  return getManagedSheet(PARTICIPANTS_SHEET_NAME, PARTICIPANT_HEADERS);
}

function getAliasesSheet() {
  return getManagedSheet(ALIASES_SHEET_NAME, ALIAS_HEADERS);
}

function readSheetObjects(sheet) {
  if (sheet.getLastRow() <= 1 || sheet.getLastColumn() === 0) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values.shift().map(header => String(header || ''));
  return values.map(row => headers.reduce((record, header, index) => {
    const value = row[index];
    record[header] = value instanceof Date && !Number.isNaN(value.getTime())
      ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : value;
    return record;
  }, {})).filter(record => Object.keys(record).some(key => record[key] !== '' && record[key] != null));
}

function normalizeParticipantName(value) {
  return String(value || '').normalize('NFKC').trim().replace(/\s+/g, ' ').toLocaleLowerCase('id-ID');
}

function getIdentityMap() {
  const participants = readSheetObjects(getParticipantsSheet()).map(person => ({
    participantId: String(person.participantId || ''),
    fullName: String(person.fullName || ''),
    department: String(person.department || ''),
    internshipStatus: String(person.internshipStatus || '')
  }));
  const aliases = readSheetObjects(getAliasesSheet())
    .filter(alias => alias.status === 'ACTIVE')
    .map(alias => ({
      participantId: String(alias.participantId || ''),
      aliasName: String(alias.aliasName || ''),
      normalizedName: String(alias.normalizedName || '')
    }));
  return { participants: participants, aliases: aliases };
}

function verifyGoogleAdminToken(idToken) {
  const properties = PropertiesService.getScriptProperties();
  const clientId = properties.getProperty('GOOGLE_CLIENT_ID');
  const allowedEmails = String(properties.getProperty('ADMIN_EMAILS') || '')
    .split(',')
    .map(email => email.trim().toLocaleLowerCase('en-US'))
    .filter(Boolean);
  if (!clientId) throw new Error('Properti Script GOOGLE_CLIENT_ID belum dikonfigurasi.');
  if (!allowedEmails.length) throw new Error('Properti Script ADMIN_EMAILS belum dikonfigurasi.');
  if (!idToken) throw new Error('Token login Google tidak tersedia. Silakan masuk kembali.');

  let response;
  try {
    response = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo', {
      method: 'post',
      payload: { id_token: String(idToken) },
      muteHttpExceptions: true
    });
  } catch (error) {
    throw new Error(`Verifikasi akun Google gagal: ${error.message}`);
  }
  if (response.getResponseCode() !== 200) {
    throw new Error('Token login Google tidak valid atau telah kedaluwarsa. Silakan masuk kembali.');
  }

  let claims;
  try {
    claims = JSON.parse(response.getContentText());
  } catch (error) {
    throw new Error('Respons verifikasi akun Google tidak valid.');
  }
  const email = String(claims.email || '').trim().toLocaleLowerCase('en-US');
  const issuer = String(claims.iss || '');
  if (claims.aud !== clientId ||
    !['accounts.google.com', 'https://accounts.google.com'].includes(issuer) ||
    String(claims.email_verified).toLowerCase() !== 'true' ||
    !claims.sub ||
    !Number.isFinite(Number(claims.exp)) ||
    Number(claims.exp) <= Math.floor(Date.now() / 1000)) {
    throw new Error('Identitas Google tidak dapat diverifikasi untuk aplikasi ini.');
  }
  if (!allowedEmails.includes(email)) {
    throw new Error('Akun Google ini tidak diizinkan mengelola Master Peserta.');
  }
  return email;
}

function handleMasterDataAction(data) {
  if (data.action === 'adminLogin') {
    const email = verifyGoogleAdminToken(data.idToken);
    return { ok: true, email: email, message: 'Akses admin Google berhasil diverifikasi.' };
  }

  const email = verifyGoogleAdminToken(data.idToken);
  if (data.action === 'getParticipantDetails') {
    return getParticipantDetails(data.participantId);
  }
  if (data.action === 'getMasterData') {
    ensureUnlinkedAttendanceReviews();
    return {
      ok: true,
      email: email,
      participants: readSheetObjects(getParticipantsSheet()).filter(person => !person.deletedAt),
      aliases: readSheetObjects(getAliasesSheet())
    };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Data sedang diperbarui admin lain. Silakan coba kembali.');
  try {
    if (data.action === 'saveParticipant') return saveParticipant(data);
    if (data.action === 'archiveParticipant') return archiveParticipant(data.participantId);
    if (data.action === 'deactivateParticipant') return deactivateParticipant(data.participantId);
    if (data.action === 'deleteParticipant') return deleteParticipant(data.participantId, data.confirmPermanent);
    if (data.action === 'addAlias') return addParticipantAlias(data);
    if (data.action === 'editAlias') return editParticipantAlias(data);
    if (data.action === 'verifyAlias') return verifyPendingAlias(data.aliasId, data.participantId);
    if (data.action === 'rejectAlias') return rejectPendingAlias(data.aliasId);
    if (data.action === 'deleteAlias') return deleteParticipantAlias(data.aliasId);
    throw new Error('Aksi master data tidak dikenali.');
  } finally {
    lock.releaseLock();
  }
}

function saveParticipant(data) {
  const requestedParticipantId = String(data.participantId || '').trim();
  const fullName = String(data.fullName || '').trim();
  const status = String(data.internshipStatus || '').trim();
  const sheet = getParticipantsSheet();
  const participants = readSheetObjects(sheet);
  const existing = requestedParticipantId
    ? participants.find(person =>
      String(person.participantId || '').toLocaleLowerCase('id-ID') === requestedParticipantId.toLocaleLowerCase('id-ID')
    )
    : null;
  if (requestedParticipantId && !existing) {
    throw new Error('ID Peserta dibuat otomatis oleh sistem. Kosongkan ID saat menambahkan peserta baru.');
  }
  const participantId = existing ? String(existing.participantId) : generateParticipantId(participants);
  if (!/^[A-Za-z0-9._-]{2,40}$/.test(participantId)) {
    throw new Error('ID Peserta wajib 2–40 karakter dan hanya boleh berisi huruf, angka, titik, garis bawah, atau tanda hubung.');
  }
  if (!fullName) throw new Error('Nama lengkap wajib diisi.');
  if (!['Aktif', 'Selesai Magang', 'Nonaktif'].includes(status)) throw new Error('Status magang tidak valid.');

  const internshipStart = validateDate(data.internshipStart, 'Tanggal mulai magang');
  const internshipEnd = validateDate(data.internshipEnd, 'Tanggal selesai magang');
  if (internshipStart && internshipEnd && internshipEnd < internshipStart) {
    throw new Error('Tanggal selesai magang tidak boleh sebelum tanggal mulai.');
  }

  if (existing && existing.deletedAt) {
    throw new Error('Peserta yang sudah dihapus tidak dapat diedit. Buat peserta baru dengan ID otomatis.');
  }
  const nim = String(data.nim || '').trim();
  if (nim && participants.some(person =>
    String(person.participantId) !== participantId &&
    String(person.nim || '').trim().toLocaleLowerCase('id-ID') === nim.toLocaleLowerCase('id-ID')
  )) {
    throw new Error('NIM/NIS tersebut sudah terdaftar pada peserta lain.');
  }

  const participant = {};
  PARTICIPANT_HEADERS.forEach(header => {
    if (header !== 'createdAt' && header !== 'updatedAt') participant[header] = String(data[header] || '').trim();
  });
  participant.participantId = existing ? String(existing.participantId) : participantId;
  participant.fullName = fullName;
  participant.nim = nim;
  participant.internshipStart = internshipStart;
  participant.internshipEnd = internshipEnd;
  participant.createdAt = existing ? existing.createdAt : new Date().toISOString();
  participant.updatedAt = new Date().toISOString();
  participant.deletedAt = '';

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const existingRow = existing
    ? findSheetRowByValue(sheet, 'participantId', participant.participantId)
    : 0;
  const rowNumber = existingRow || sheet.getLastRow() + 1;
  const row = existingRow
    ? sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0]
    : Array(headers.length).fill('');
  ['internshipStart', 'internshipEnd'].forEach(header => {
    const column = headers.indexOf(header) + 1;
    if (column > 0) sheet.getRange(rowNumber, column).setNumberFormat('@');
  });
  headers.forEach((header, index) => {
    if (Object.prototype.hasOwnProperty.call(participant, header)) row[index] = participant[header];
  });
  sheet.getRange(rowNumber, 1, 1, headers.length).setValues([row]);
  if (!existing) persistParticipantIdSequence(participantId);
  return { ok: true, message: 'Data peserta berhasil disimpan.', participant: participant };
}

function generateParticipantId(participants) {
  const highestNumber = participants.reduce((highest, person) => {
    const match = String(person.participantId || '').match(/^MGN-(\d+)$/i);
    return match ? Math.max(highest, Number(match[1])) : highest;
  }, 0);
  const savedNext = Number(PropertiesService.getScriptProperties().getProperty('NEXT_PARTICIPANT_ID')) || 1;
  return `MGN-${String(Math.max(highestNumber + 1, savedNext)).padStart(4, '0')}`;
}

function persistParticipantIdSequence(participantId) {
  const match = String(participantId || '').match(/^MGN-(\d+)$/i);
  if (!match) return;
  const nextId = Number(match[1]) + 1;
  const properties = PropertiesService.getScriptProperties();
  const savedNext = Number(properties.getProperty('NEXT_PARTICIPANT_ID')) || 1;
  properties.setProperty('NEXT_PARTICIPANT_ID', String(Math.max(savedNext, nextId)));
}

function validateDate(value, label) {
  const date = String(value || '').trim();
  if (!date) return '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || Number.isNaN(new Date(`${date}T00:00:00Z`).getTime())) {
    throw new Error(`${label} tidak valid.`);
  }
  return date;
}

function archiveParticipant(participantId) {
  const id = String(participantId || '').trim();
  const sheet = getParticipantsSheet();
  const rowNumber = findSheetRowByValue(sheet, 'participantId', id);
  if (!rowNumber) throw new Error('Peserta tidak ditemukan.');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(rowNumber, headers.indexOf('internshipStatus') + 1).setValue('Nonaktif');
  sheet.getRange(rowNumber, headers.indexOf('updatedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Peserta diarsipkan sebagai Nonaktif. Riwayat presensinya tetap tersimpan.' };
}

function deactivateParticipant(participantId) {
  const id = String(participantId || '').trim();
  const sheet = getParticipantsSheet();
  const rowNumber = findSheetRowByValue(sheet, 'participantId', id);
  if (!rowNumber) throw new Error('Peserta tidak ditemukan.');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(rowNumber, headers.indexOf('internshipStatus') + 1).setValue('Nonaktif');
  sheet.getRange(rowNumber, headers.indexOf('updatedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Peserta dinonaktifkan. Riwayat presensinya tetap tersimpan.' };
}

function getParticipantDetails(participantId) {
  const id = String(participantId || '').trim();
  const participant = findParticipantById(id);
  if (!participant) throw new Error('Peserta tidak ditemukan.');
  const aliases = readSheetObjects(getAliasesSheet())
    .filter(alias => String(alias.participantId || '') === id);
  const attendanceHistory = getParticipantAttendanceHistory(id, participant);
  return {
    ok: true,
    participant: participant,
    aliases: aliases,
    attendanceHistory: attendanceHistory,
    attendanceCount: attendanceHistory.length
  };
}

function getParticipantAttendanceHistory(participantId, participant) {
  const sheet = getSheet();
  const range = sheet.getDataRange();
  const values = range.getValues();
  if (values.length <= 1) return [];
  const displayValues = range.getDisplayValues();
  const headers = values[0].map(header => String(header || ''));
  const participantIndex = headers.indexOf('participantId');
  const nameIndex = headers.indexOf('name');
  const dateIndex = headers.indexOf('date');
  const dateLabelIndex = headers.indexOf('dateLabel');
  const arrivalIndex = headers.indexOf('arrival');
  const checkoutIndex = ['checkout', 'checkOut', 'departure', 'checkOutTime', 'departureTime', 'timeOut', 'check_out']
    .map(header => headers.indexOf(header))
    .find(index => index >= 0);
  const knownNames = new Set([normalizeParticipantName(participant.fullName)]);
  readSheetObjects(getAliasesSheet())
    .filter(alias => String(alias.participantId || '') === String(participantId))
    .forEach(alias => knownNames.add(normalizeParticipantName(alias.aliasName)));

  return values.slice(1).map((row, index) => {
    const rowNumber = index + 2;
    const record = headers.reduce((result, header, column) => {
      result[header] = row[column];
      return result;
    }, {});
    const linkedId = participantIndex >= 0 ? String(row[participantIndex] || '') : '';
    const typedName = nameIndex >= 0 ? String(row[nameIndex] || '') : '';
    const directlyLinked = linkedId === String(participantId);
    const safelyRecognizedName = !linkedId && knownNames.has(normalizeParticipantName(typedName));
    if (!directlyLinked && !safelyRecognizedName) return null;

    const dateValue = dateIndex >= 0 && row[dateIndex]
      ? row[dateIndex]
      : dateLabelIndex >= 0 ? row[dateLabelIndex] : '';
    const date = dateValue instanceof Date && !Number.isNaN(dateValue.getTime())
      ? Utilities.formatDate(dateValue, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(dateValue || '');
    return {
      date: date,
      name: typedName,
      status: String(record.status || ''),
      attendanceType: String(record.attendanceType || ''),
      arrival: arrivalIndex >= 0 ? normalizeSheetTime(displayValues[rowNumber - 1][arrivalIndex]) : '',
      checkout: checkoutIndex !== undefined ? String(displayValues[rowNumber - 1][checkoutIndex] || '') : '',
      department: String(record.department || ''),
      reason: String(record.reason || '')
    };
  }).filter(Boolean).sort((a, b) => String(b.date).localeCompare(String(a.date)));
}

function deleteParticipant(participantId, confirmPermanent) {
  const id = String(participantId || '').trim();
  const sheet = getParticipantsSheet();
  const rowNumber = findSheetRowByValue(sheet, 'participantId', id);
  if (!rowNumber) throw new Error('Peserta tidak ditemukan.');
  if (confirmPermanent !== true && String(confirmPermanent).toLowerCase() !== 'true') {
    throw new Error('Konfirmasi penghapusan permanen belum diberikan.');
  }
  const participant = readSheetRowObject(sheet, rowNumber);
  const history = getParticipantAttendanceHistory(id, participant);
  if (history.length) {
    throw new Error(`Peserta memiliki ${history.length} catatan presensi. Penghapusan permanen dibatalkan; arsipkan peserta agar riwayat tetap terhubung.`);
  }

  const aliasSheet = getAliasesSheet();
  const aliasRows = readSheetObjects(aliasSheet)
    .filter(alias => String(alias.participantId || '') === id)
    .map(alias => findSheetRowByValue(aliasSheet, 'aliasId', String(alias.aliasId)))
    .filter(aliasRow => aliasRow > 0)
    .sort((a, b) => b - a);
  aliasRows.forEach(aliasRow => aliasSheet.deleteRow(aliasRow));
  sheet.deleteRow(rowNumber);
  return { ok: true, message: `Data peserta ${id} dan alias terkait telah dihapus permanen.` };
}

function addParticipantAlias(data) {
  const aliasName = String(data.aliasName || '').trim();
  const normalizedName = normalizeParticipantName(aliasName);
  const participantId = String(data.participantId || '').trim();
  if (!normalizedName) throw new Error('Alias nama wajib diisi.');

  const participant = findParticipantById(participantId);
  if (!participant) throw new Error('Peserta tidak ditemukan.');
  if (participant.internshipStatus !== 'Aktif') throw new Error('Alias hanya dapat dikelola untuk peserta aktif.');
  if (normalizeParticipantName(participant.fullName) === normalizedName) {
    throw new Error('Alias sama dengan nama utama peserta.');
  }

  const aliases = readSheetObjects(getAliasesSheet());
  const participants = readSheetObjects(getParticipantsSheet());
  if (participants.some(person =>
    String(person.participantId) !== participantId &&
    normalizeParticipantName(person.fullName) === normalizedName
  ) || aliases.some(alias =>
    alias.status === 'ACTIVE' &&
    String(alias.participantId) !== participantId &&
    String(alias.normalizedName) === normalizedName
  )) {
    throw new Error('Alias ini sama dengan nama atau alias peserta lain. Pilih variasi yang tidak ambigu.');
  }
  if (aliases.some(alias =>
    alias.status === 'ACTIVE' &&
    String(alias.participantId) === participantId &&
    String(alias.normalizedName) === normalizedName &&
    !String(alias.attendanceId || '')
  )) {
    return { ok: true, message: 'Alias ini sudah terdaftar untuk peserta tersebut.' };
  }
  appendAliasRow({
    aliasId: Utilities.getUuid(),
    attendanceId: '',
    participantId: participantId,
    aliasName: aliasName,
    normalizedName: normalizedName,
    status: 'ACTIVE',
    department: '',
    submittedDate: '',
    createdAt: new Date().toISOString(),
    verifiedAt: new Date().toISOString()
  });
  return { ok: true, message: 'Alias berhasil ditambahkan dan diverifikasi admin.' };
}

function editParticipantAlias(data) {
  const aliasId = String(data.aliasId || '').trim();
  const aliasName = String(data.aliasName || '').trim();
  const normalizedName = normalizeParticipantName(aliasName);
  if (!normalizedName) throw new Error('Alias nama wajib diisi.');

  const sheet = getAliasesSheet();
  const rowNumber = findSheetRowByValue(sheet, 'aliasId', aliasId);
  if (!rowNumber) throw new Error('Alias tidak ditemukan.');
  const alias = readSheetRowObject(sheet, rowNumber);
  if (alias.status !== 'ACTIVE') {
    throw new Error('Hanya alias terverifikasi yang dapat diedit.');
  }

  const participant = findParticipantById(String(alias.participantId || ''));
  if (!participant || participant.internshipStatus !== 'Aktif') {
    throw new Error('Alias hanya dapat diedit untuk peserta aktif.');
  }
  if (normalizeParticipantName(participant.fullName) === normalizedName) {
    throw new Error('Alias sama dengan nama utama peserta.');
  }

  const participants = readSheetObjects(getParticipantsSheet());
  const aliases = readSheetObjects(sheet);
  const conflictsWithParticipant = participants.some(person =>
    String(person.participantId) !== String(participant.participantId) &&
    normalizeParticipantName(person.fullName) === normalizedName
  );
  const conflictsWithAlias = aliases.some(item =>
    String(item.aliasId) !== aliasId &&
    item.status === 'ACTIVE' &&
    String(item.normalizedName) === normalizedName
  );
  if (conflictsWithParticipant || conflictsWithAlias) {
    throw new Error('Alias ini sama dengan nama atau alias peserta lain. Pilih variasi yang tidak ambigu.');
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(rowNumber, headers.indexOf('aliasName') + 1).setValue(aliasName);
  sheet.getRange(rowNumber, headers.indexOf('normalizedName') + 1).setValue(normalizedName);
  sheet.getRange(rowNumber, headers.indexOf('verifiedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Alias nama berhasil diperbarui.' };
}

function verifyPendingAlias(aliasId, participantId) {
  const aliasesSheet = getAliasesSheet();
  const aliasRow = findSheetRowByValue(aliasesSheet, 'aliasId', String(aliasId || '').trim());
  if (!aliasRow) throw new Error('Permintaan alias tidak ditemukan.');
  const alias = readSheetRowObject(aliasesSheet, aliasRow);
  if (alias.status !== 'PENDING') throw new Error('Permintaan alias ini sudah diproses.');

  const participant = findParticipantById(String(participantId || '').trim());
  if (!participant) throw new Error('Peserta tujuan tidak ditemukan.');
  if (participant.internshipStatus !== 'Aktif') throw new Error('Alias hanya dapat diarahkan ke peserta aktif.');

  const attendanceSheet = getSheet();
  const attendanceRow = findAttendanceRowById(attendanceSheet, String(alias.attendanceId || ''));
  if (!attendanceRow) throw new Error('Baris presensi terkait tidak ditemukan; alias tidak diubah.');

  const activeAliases = readSheetObjects(aliasesSheet);
  const hasActiveAlias = activeAliases.some(item =>
    item.status === 'ACTIVE' &&
    String(item.participantId) === participant.participantId &&
    String(item.normalizedName) === String(alias.normalizedName)
  );
  const nameConflictsWithOtherParticipant = readSheetObjects(getParticipantsSheet()).some(item =>
    String(item.participantId) !== participant.participantId &&
    normalizeParticipantName(item.fullName) === String(alias.normalizedName)
  ) || activeAliases.some(item =>
    item.status === 'ACTIVE' &&
    String(item.participantId) !== participant.participantId &&
    String(item.normalizedName) === String(alias.normalizedName)
  );
  if (!hasActiveAlias && !nameConflictsWithOtherParticipant) {
    appendAliasRow({
      aliasId: Utilities.getUuid(),
      attendanceId: '',
      participantId: participant.participantId,
      aliasName: alias.aliasName,
      normalizedName: alias.normalizedName,
      status: 'ACTIVE',
      department: '',
      submittedDate: '',
      createdAt: new Date().toISOString(),
      verifiedAt: new Date().toISOString()
    });
  }

  const attendanceHeaders = attendanceSheet.getRange(1, 1, 1, attendanceSheet.getLastColumn()).getValues()[0];
  attendanceSheet.getRange(attendanceRow, attendanceHeaders.indexOf('participantId') + 1)
    .setValue(participant.participantId);
  const aliasHeaders = aliasesSheet.getRange(1, 1, 1, aliasesSheet.getLastColumn()).getValues()[0];
  aliasesSheet.getRange(aliasRow, aliasHeaders.indexOf('participantId') + 1).setValue(participant.participantId);
  aliasesSheet.getRange(aliasRow, aliasHeaders.indexOf('status') + 1).setValue('VERIFIED');
  aliasesSheet.getRange(aliasRow, aliasHeaders.indexOf('verifiedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Nama diverifikasi dan baris presensi ini ditautkan ke ID Peserta.' };
}

function rejectPendingAlias(aliasId) {
  const sheet = getAliasesSheet();
  const rowNumber = findSheetRowByValue(sheet, 'aliasId', String(aliasId || '').trim());
  if (!rowNumber) throw new Error('Permintaan alias tidak ditemukan.');
  const alias = readSheetRowObject(sheet, rowNumber);
  if (alias.status !== 'PENDING') throw new Error('Hanya permintaan alias yang menunggu verifikasi dapat ditolak.');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(rowNumber, headers.indexOf('status') + 1).setValue('REJECTED');
  sheet.getRange(rowNumber, headers.indexOf('verifiedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Permintaan alias ditolak. Baris presensi tetap tidak tertaut.' };
}

function deleteParticipantAlias(aliasId) {
  const sheet = getAliasesSheet();
  const rowNumber = findSheetRowByValue(sheet, 'aliasId', String(aliasId || '').trim());
  if (!rowNumber) throw new Error('Alias tidak ditemukan.');
  const alias = readSheetRowObject(sheet, rowNumber);
  if (alias.status !== 'ACTIVE') {
    throw new Error('Hanya alias terverifikasi yang dapat dihapus dari daftar alias.');
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(rowNumber, headers.indexOf('status') + 1).setValue('DELETED');
  sheet.getRange(rowNumber, headers.indexOf('verifiedAt') + 1).setValue(new Date().toISOString());
  return { ok: true, message: 'Alias dihapus dari pemetaan aktif. Riwayat presensi yang sudah tertaut tetap aman.' };
}

function findParticipantById(participantId) {
  if (!participantId) return null;
  return readSheetObjects(getParticipantsSheet()).find(person =>
    String(person.participantId || '') === participantId && !person.deletedAt
  ) || null;
}

function findSheetRowByValue(sheet, header, value) {
  if (sheet.getLastRow() <= 1) return 0;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const column = headers.indexOf(header);
  if (column < 0) throw new Error(`Kolom ${header} tidak ditemukan pada sheet ${sheet.getName()}.`);
  const values = sheet.getRange(2, column + 1, sheet.getLastRow() - 1, 1).getDisplayValues();
  const index = values.findIndex(row => String(row[0]) === String(value));
  return index < 0 ? 0 : index + 2;
}

function readSheetRowObject(sheet, rowNumber) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0];
  return headers.reduce((record, header, index) => {
    record[String(header || '')] = row[index];
    return record;
  }, {});
}

function appendAliasRow(alias) {
  const sheet = getAliasesSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.appendRow(headers.map(header => Object.prototype.hasOwnProperty.call(alias, header) ? alias[header] : ''));
}

function resolveAttendanceIdentity(name, requestedParticipantId, attendanceId, department, date) {
  const normalizedName = normalizeParticipantName(name);
  if (!normalizedName) return { participantId: '', pendingAlias: false };

  const participants = readSheetObjects(getParticipantsSheet());
  const aliases = readSheetObjects(getAliasesSheet()).filter(alias => alias.status === 'ACTIVE');
  const requestedId = String(requestedParticipantId || '').trim();
  if (requestedId) {
    const selected = participants.find(person => String(person.participantId) === requestedId);
    if (!selected) throw new Error('ID Peserta yang dipilih tidak ditemukan.');
    const matchesSelectedName = normalizeParticipantName(selected.fullName) === normalizedName ||
      aliases.some(alias => String(alias.participantId) === requestedId &&
        String(alias.normalizedName) === normalizedName);
    if (matchesSelectedName) {
      if (selected.deletedAt || selected.internshipStatus !== 'Aktif') {
        throw new Error('Masa magang peserta telah selesai. Hubungi admin bila data presensi ini perlu dikoreksi.');
      }
      return { participantId: requestedId, pendingAlias: false };
    }

    queuePendingAlias(attendanceId, name, department, date, normalizedName);
    return { participantId: '', pendingAlias: true };
  }

  const candidateIds = new Set();
  participants.filter(person => normalizeParticipantName(person.fullName) === normalizedName)
    .forEach(person => candidateIds.add(String(person.participantId)));
  aliases.filter(alias => String(alias.normalizedName) === normalizedName)
    .forEach(alias => candidateIds.add(String(alias.participantId)));

  if (candidateIds.size === 1) {
    const participantId = Array.from(candidateIds)[0];
    const participant = participants.find(person => String(person.participantId) === participantId);
    if (participant && (participant.deletedAt || participant.internshipStatus !== 'Aktif')) {
      throw new Error('Masa magang peserta telah selesai. Hubungi admin bila data presensi ini perlu dikoreksi.');
    }
    if (participant) return { participantId: participantId, pendingAlias: false };
  }

  queuePendingAlias(attendanceId, name, department, date, normalizedName);
  return { participantId: '', pendingAlias: true };
}

function queuePendingAlias(attendanceId, aliasName, department, date, normalizedName) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Data alias sedang diperbarui. Silakan kirim ulang presensi.');
  try {
    const sheet = getAliasesSheet();
    const aliases = readSheetObjects(sheet);
    const alreadyQueued = aliases.some(alias =>
      String(alias.attendanceId || '') === String(attendanceId) &&
      String(alias.normalizedName || '') === normalizedName
    );
    if (alreadyQueued) return;
    appendAliasRow({
      aliasId: Utilities.getUuid(),
      attendanceId: String(attendanceId),
      participantId: '',
      aliasName: String(aliasName || '').trim(),
      normalizedName: normalizedName,
      status: 'PENDING',
      department: String(department || '').trim(),
      submittedDate: String(date || ''),
      createdAt: new Date().toISOString(),
      verifiedAt: ''
    });
  } finally {
    lock.releaseLock();
  }
}

function ensureUnlinkedAttendanceReviews() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Daftar verifikasi sedang diproses admin lain. Silakan muat ulang.');
  try {
    const attendanceSheet = getSheet();
    const aliasSheet = getAliasesSheet();
    const attendanceValues = attendanceSheet.getDataRange().getValues();
    if (attendanceValues.length <= 1) return;
    const attendanceHeaders = attendanceValues[0].map(header => String(header || ''));
    const participantColumn = attendanceHeaders.indexOf('participantId');
    const idColumn = attendanceHeaders.indexOf('id');
    const nameColumn = attendanceHeaders.indexOf('name');
    const departmentColumn = attendanceHeaders.indexOf('department');
    const dateColumn = attendanceHeaders.indexOf('date');
    const aliases = readSheetObjects(aliasSheet);
    const reviewedAttendanceIds = new Set(aliases.map(alias => String(alias.attendanceId || '')).filter(Boolean));
    const newAliases = [];

    attendanceValues.slice(1).forEach((row, index) => {
      if (String(row[participantColumn] || '').trim()) return;
      let attendanceId = String(row[idColumn] || '').trim();
      if (!attendanceId) {
        attendanceId = `LEGACY-${Utilities.getUuid()}`;
        attendanceSheet.getRange(index + 2, idColumn + 1).setValue(attendanceId);
      }
      if (reviewedAttendanceIds.has(attendanceId)) return;
      const name = String(row[nameColumn] || '').trim();
      const normalizedName = normalizeParticipantName(name);
      if (!normalizedName) return;
      newAliases.push({
        aliasId: Utilities.getUuid(),
        attendanceId: attendanceId,
        participantId: '',
        aliasName: name,
        normalizedName: normalizedName,
        status: 'PENDING',
        department: String(row[departmentColumn] || '').trim(),
        submittedDate: String(row[dateColumn] || ''),
        createdAt: new Date().toISOString(),
        verifiedAt: ''
      });
    });

    if (!newAliases.length) return;
    const headers = aliasSheet.getRange(1, 1, 1, aliasSheet.getLastColumn()).getValues()[0];
    const rows = newAliases.map(alias =>
      headers.map(header => Object.prototype.hasOwnProperty.call(alias, header) ? alias[header] : '')
    );
    aliasSheet.getRange(aliasSheet.getLastRow() + 1, 1, rows.length, headers.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}

function findAttendanceRowById(sheet, attendanceId) {
  if (!attendanceId) return 0;
  if (/^ROW:\d+$/.test(attendanceId)) {
    const rowNumber = Number(attendanceId.slice(4));
    return rowNumber > 1 && rowNumber <= sheet.getLastRow() ? rowNumber : 0;
  }
  return findSheetRowByValue(sheet, 'id', attendanceId);
}

function formatLocation(location) {
  if (!location) return '';
  const latitude = Number(location.latitude);
  const longitude = Number(location.longitude);
  const coordinates = Number.isFinite(latitude) && Number.isFinite(longitude)
    ? `Koordinat: ${latitude.toFixed(6)}, ${longitude.toFixed(6)}`
    : '';
  const label = String(location.label || '').trim();
  return [label, coordinates].filter(Boolean).join(' | ');
}

function savePhoto(photoData, name) {
  if (!photoData || !photoData.startsWith('data:image/')) return '';

  const match = photoData.match(/^data:(image\/[^;]+);base64,(.+)$/);
  if (!match) return '';

  const folder = DRIVE_FOLDER_ID
    ? DriveApp.getFolderById(DRIVE_FOLDER_ID)
    : DriveApp.getRootFolder();
  const extension = match[1].split('/')[1].replace('jpeg', 'jpg');
  const safeName = String(name || 'peserta').replace(/[^\w-]+/g, '-');
  const blob = Utilities.newBlob(
    Utilities.base64Decode(match[2]),
    match[1],
    `${safeName}-${new Date().getTime()}.${extension}`
  );
  const file = folder.createFile(blob);
  let sharingError = '';
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (error) {
    sharingError = error.message;
  }
  return { url: file.getUrl(), sharingError: sharingError };
}

function saveSupportingDocument(dataUrl, fileName, name) {
  const match = String(dataUrl || '').match(/^data:(application\/pdf|image\/(?:jpeg|png|webp));base64,([\s\S]+)$/);
  if (!match) throw new Error('Bukti pendukung harus berupa PDF, JPEG, PNG, atau WEBP.');

  const mimeType = match[1];
  const content = Utilities.base64Decode(match[2]);
  if (content.length > 5 * 1024 * 1024) throw new Error('Bukti pendukung tidak boleh lebih besar dari 5 MB.');
  const extension = mimeType === 'application/pdf' ? 'pdf' : mimeType.split('/')[1].replace('jpeg', 'jpg');
  const safeName = String(name || 'peserta').replace(/[^\w-]+/g, '-');
  const safeFileName = String(fileName || 'bukti-pendukung').replace(/[^\w.-]+/g, '-');
  const blob = Utilities.newBlob(
    content,
    mimeType,
    `${safeName}-bukti-${new Date().getTime()}-${safeFileName || `dokumen.${extension}`}`
  );
  const folder = DRIVE_FOLDER_ID
    ? DriveApp.getFolderById(DRIVE_FOLDER_ID)
    : DriveApp.getRootFolder();
  const file = folder.createFile(blob);
  return { url: file.getUrl() };
}

function normalizePhotoUrl(url) {
  if (!url) return '';
  const value = String(url);
  if (value.includes('drive.google.com/thumbnail')) return value;

  const match = value.match(/\/file\/d\/([^/]+)/) || value.match(/[?&]id=([^&]+)/);
  return match ? `https://drive.google.com/thumbnail?id=${match[1]}&sz=w1600` : value;
}

function json(value) {
  return ContentService
    .createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Menghapus/memindahkan hanya foto absensi di Google Drive yang telah berumur lebih dari 30 hari.
 * Data absensi di Spreadsheet serta bukti pendukung tidak dihapus.
 */
function cleanupOldFiles30Days() {
  const folder = DRIVE_FOLDER_ID
    ? DriveApp.getFolderById(DRIVE_FOLDER_ID)
    : DriveApp.getRootFolder();
  const files = folder.getFiles();
  const now = new Date().getTime();
  const thirtyDaysInMillis = 30 * 24 * 60 * 60 * 1000;
  let deletedCount = 0;
  let skippedCount = 0;
  const failures = [];

  while (files.hasNext()) {
    const file = files.next();
    const createdTime = file.getDateCreated().getTime();
    const isImage = file.getMimeType().indexOf('image/') === 0;
    const isAttendancePhoto = isImage && /^[\w-]+-\d{13}\.[a-z0-9]+$/i.test(file.getName());
    if (isAttendancePhoto && now - createdTime > thirtyDaysInMillis) {
      try {
        file.setTrashed(true);
        deletedCount++;
      } catch (error) {
        const failure = `${file.getName()}: ${error.message}`;
        failures.push(failure);
        Logger.log('Gagal memindahkan file ke sampah: ' + failure);
      }
    } else {
      skippedCount++;
    }
  }

  const summary = `Pembersihan Drive selesai: ${deletedCount} foto absensi (>30 hari) dipindahkan ke tempat sampah. ${skippedCount} berkas lain atau foto yang masih baru dipertahankan.`;
  Logger.log(summary);
  if (failures.length) {
    throw new Error(`${summary} ${failures.length} berkas gagal dibersihkan: ${failures.slice(0, 10).join('; ')}`);
  }
  return { ok: true, deletedCount: deletedCount, skippedCount: skippedCount };
}

/**
 * Memasang trigger otomatis harian di Google Apps Script (berjalan setiap hari jam 01.00 pagi)
 * sehingga foto absensi berumur lebih dari 30 hari di Google Drive otomatis terhapus secara berkala.
 */
function setupDailyCleanupTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'cleanupOldFiles30Days') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('cleanupOldFiles30Days')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();

  Logger.log('Trigger harian pembersihan berkas >30 hari berhasil dipasang.');
  return 'Trigger pembersihan otomatis harian berhasil dipasang. Foto absensi di Google Drive yang melewati 30 hari akan otomatis dipindahkan ke sampah.';
}
