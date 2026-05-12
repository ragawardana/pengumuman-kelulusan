/**
 * BACKEND: PENGUMUMAN KELULUSAN
 * Deskripsi: Integrasi Frontend SPA dengan Google Sheets API.
 */

// SECURITY: Mengambil API Key/Secret dari Script Properties
function getDb() {
    const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error("CRITICAL: SPREADSHEET_ID belum diset di Script Properties!");
    return SpreadsheetApp.openById(id);
}

function getDriveFolder() {
    const id = PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID');
    if (!id) throw new Error("CRITICAL: DRIVE_FOLDER_ID belum diset di Script Properties!");
    return DriveApp.getFolderById(id);
}

// 1. Fungsi Utama untuk Melayani Halaman Web
function doGet(e) {
    try {
        // Coba inisialisasi awal. Jika database hilang, error akan terlempar di sini
        const ssId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
        if (!ssId) throw new Error("SPREADSHEET_ID belum dikonfigurasi di lingkungan produksi!");

        return HtmlService.createHtmlOutputFromFile('Index')
            .setTitle('Sistem Pengumuman Kelulusan')
            .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
            .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');

    } catch (error) {
        // 1. Kirim laporan ke markas
        notifyDeveloper(error, "doGet (App Initialization)", "Pengguna Publik");

        // 2. Tampilkan Graceful Fallback UI (HTML Statis Ringan)
        const fallbackHtml = `
            <!DOCTYPE html>
            <html lang="id">
            <head>
                <meta charset="UTF-8">
                <meta name="viewport" content="width=device-width, initial-scale=1.0">
                <title>Sistem Dalam Perbaikan</title>
                <style>
                    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f8fafc; color: #334155; display: flex; align-items: center; justify-content: center; height: 100vh; margin: 0; text-align: center; padding: 20px; }
                    .card { background: white; padding: 40px 30px; border-radius: 20px; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.1); max-width: 400px; border-top: 5px solid #ef4444; }
                    h2 { color: #dc2626; margin-top: 0; }
                    p { font-size: 14px; line-height: 1.6; }
                    .ref { font-size: 11px; color: #94a3b8; margin-top: 20px; font-family: monospace; }
                </style>
            </head>
            <body>
                <div class="card">
                    <h2>⚠️ Sistem Sedang Gangguan</h2>
                    <p>Mohon maaf, layanan pengumuman kelulusan tidak dapat diakses saat ini.</p>
                    <p>Tim teknis kami <strong>telah menerima notifikasi otomatis</strong> dan sedang menangani masalah ini secepat mungkin.</p>
                    <div class="ref">Error Ref: ${new Date().getTime()}</div>
                </div>
            </body>
            </html>
        `;
        return HtmlService.createHtmlOutput(fallbackHtml).setTitle('Gangguan Sistem');
    }
}

/**
 * 2. INISIALISASI DATABASE
 * Setup/Update struktur tabel. Aman dijalankan berulang kali (Idempotent).
 */
function setupDatabase() {
    const ss = getDb(); // <-- Menggunakan brankas rahasia

    // Definisi struktur tabel dan kolom (header) TERBARU
    const schema = {
        'users': ['id', 'username', 'password', 'role'],
        'school': [
            'id', 'school_name', 'academic_year', 'principal_name', 'principal_nip',
            'tingkat_daerah', 'instansi', 'upt', 'alamat', 'npsn', 'logo_daerah', 'logo_sekolah',
            'no_surat_skl', 'no_surat_skhus', 'no_surat_rekap', 'no_sk_kelulusan', 'tempat_surat', 'tanggal_surat'
        ],
        'schedule': ['id', 'announcement_date', 'announcement_time', 'timezone'],
        'classes': ['id', 'kelas_nama', 'guru_id'],
        'teachers': ['id', 'nip', 'nama_guru', 'username', 'kelas_ajar', 'user_id', 'subject_ids'],
        'subjects': ['id', 'subject_name'],
        'subject_methods': ['id', 'subject_id', 'method'],
        'students': ['id', 'nisn', 'nama', 'kelas', 'tempat_lahir', 'tanggal_lahir', 'nama_ortu', 'status', 'photo_id', 'nis', 'no_peserta_tka', 'photo'],
        'scores': ['id', 'student_id', 'subject_id', 'method', 'score'],
        'rekap_semester': ['id', 'student_id', 'subject_id', 'smt_4_1', 'smt_4_2', 'smt_5_1', 'smt_5_2', 'smt_6_1']
    };

    for (let tableName in schema) {
        let sheet = ss.getSheetByName(tableName);

        // 1. Skenario Fresh Install: Jika sheet belum ada, buat baru
        if (!sheet) {
            sheet = ss.insertSheet(tableName);
            sheet.appendRow(schema[tableName]);
            sheet.getRange(1, 1, 1, schema[tableName].length).setFontWeight('bold').setBackground('#E2E8F0');
            sheet.setFrozenRows(1);
        }
        // 2. Skenario Migrasi Terbuka (Open Source): Cek apakah ada kolom baru yang kurang
        else {
            const existingHeaders = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
            const expectedHeaders = schema[tableName];

            if (existingHeaders.length < expectedHeaders.length) {
                // Cari header yang ada di skema terbaru tetapi belum ada di Spreadsheet
                const missingHeaders = expectedHeaders.filter(h => !existingHeaders.includes(h));

                if (missingHeaders.length > 0) {
                    const startCol = existingHeaders.length + 1;
                    const range = sheet.getRange(1, startCol, 1, missingHeaders.length);
                    range.setValues([missingHeaders]);
                    range.setFontWeight('bold').setBackground('#E2E8F0');
                    Logger.log(`Tabel '${tableName}' diperbarui dengan kolom baru: ${missingHeaders.join(', ')}`);
                }
            }
        }
    }

    // Buat akun Admin bawaan jika tabel 'users' baru saja dibuat (hanya ada baris header)
    const userSheet = ss.getSheetByName('users');
    if (userSheet && userSheet.getLastRow() === 1) {
        // FIX: Gunakan hashPassword agar Admin bisa login di instalasi awal
        userSheet.appendRow([generateUUID(), 'admin', hashPassword('admin123'), 'admin']);
    }

    // Pembersihan ruang: Hapus "Sheet1" bawaan default jika masih ada dan tidak terpakai
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1) {
        ss.deleteSheet(defaultSheet);
    }

    Logger.log("Pangkalan data (database) berhasil diinisialisasi dan divalidasi!");
}

function MIGRATE_PASSWORDS() {
    const ss = getDb();
    const sheet = ss.getSheetByName('users');
    const data = sheet.getDataRange().getValues();
    const salt = PropertiesService.getScriptProperties().getProperty('PASSWORD_SALT');

    if (!salt) {
        // Peringatan jika salt belum diset di Script Properties
        Logger.log("PERINGATAN: PASSWORD_SALT belum diset. Menggunakan fallback.");
    }

    for (let i = 1; i < data.length; i++) {
        let currentPass = data[i][2]; // Kolom password
        // Jika panjang password bukan 64 karakter (SHA-256), maka itu teks biasa
        if (currentPass && currentPass.toString().length !== 64) {
            let newHash = hashPassword(currentPass.toString());
            sheet.getRange(i + 1, 3).setNumberFormat('@').setValue(newHash);
        }
    }
    Logger.log("Migrasi password selesai.");
}

function INIT_SECURE_SALT() {
    const salt = Utilities.getUuid() + Utilities.getUuid(); // 64 karakter acak
    PropertiesService.getScriptProperties().setProperty('PASSWORD_SALT', salt);
    Logger.log("Salt baru telah disimpan: " + salt);
    // ⚠️ CATAT salt ini di tempat aman, lalu hapus baris Logger di atas!
}

function MIGRATE_SCORES_LOCKED() {
  const ss = getDb();
  const sheet = ss.getSheetByName('scores');
  if (!sheet) throw new Error("Sheet 'scores' tidak ditemukan.");
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (!headers.includes('locked')) {
    const newColIndex = headers.length + 1;
    sheet.getRange(1, newColIndex).setValue('locked')
      .setFontWeight('bold').setBackground('#E2E8F0');
    Logger.log("✅ Kolom 'locked' ditambahkan di scores.");
  } else {
    Logger.log("ℹ️ Kolom 'locked' sudah ada.");
  }
}

/**
 * DATA PUBLIK (SECURE)
 * Info sekolah & jadwal; bebas data sensitif.
 */
function backendGetPublicConfig() {
    const cache = CacheService.getScriptCache();
    const cachedData = cache.get('PUBLIC_CONFIG');

    // Jika data ada di RAM Cache Google, langsung lempar (Milisec Eksekusi!)
    if (cachedData) {
        return JSON.parse(cachedData);
    }

    // Jika tidak ada di cache, baru panggil Sheets API
    const sheetsToFetch = ['school', 'schedule', 'subjects'];
    const bulkData = _readBulk(sheetsToFetch);

    // 🛡️ STABILITY FIX: Gunakan fallback `|| []` agar terhindar dari TypeError jika sheet kosong
    const schoolSheetData = bulkData['school'] || [];
    const schoolData = schoolSheetData.length > 1 ? schoolSheetData[1] : [];

    const schedSheetData = bulkData['schedule'] || [];
    const schedData = schedSheetData.length > 1 ? schedSheetData[1] : [];

    const subjectData = bulkData['subjects'] || [];
    const subjectsPublic = subjectData.length > 1 ? subjectData.slice(1).map(row => ({
        id: row[0] !== null && row[0] !== undefined ? row[0].toString() : '',
        subject_name: row[1] !== null && row[1] !== undefined ? row[1].toString() : ''
    })) : []; // Fallback array kosong jika belum ada data mapel

    const result = {
        school: {
            school_name: schoolData[1] || '',
            academic_year: schoolData[2] || ''
        },
        schedule: {
            announcement_date: schedData[1] || '',
            announcement_time: schedData[2] || ''
        },
        subjects: subjectsPublic
    };

    // Simpan ke Cache selama 10 Menit (600 detik)
    cache.put('PUBLIC_CONFIG', JSON.stringify(result), 600);

    return result;
}

/**
 * FUNGSI PENGAMBILAN DATA (DENGAN SERVER-SIDE ROLE FILTERING)
 */
function backendGetTeacherDashboard(token, userAgent) {
    try {
        const session = validateSessionBound(token, userAgent);
        if (session.role !== 'teacher') throw new Error("Akses Ditolak: Anda bukan guru.");

        // ⚡ 1. Tarik semua tabel yang relevan dalam 1 API Call
        const db = _readBulk(['teachers', 'students', 'scores', 'subject_methods', 'subjects', 'rekap_semester', 'classes']);

        // 2. Identifikasi Profil Guru & Wewenang
        const teacherProfile = db['teachers'].find(row => row[5] === session.id); // index 5 = user_id
        if (!teacherProfile) throw new Error("Profil guru tidak ditemukan.");

        // Parse array multi-kelas dan multi-mapel
        const allowedClasses = (teacherProfile[4] || '').toString().split(',').map(c => c.trim()).filter(c => c);
        const allowedSubjectIds = (teacherProfile[6] || '').toString().split(',').map(id => id.trim()).filter(id => id);

        if (allowedSubjectIds.length === 0 || allowedClasses.length === 0) {
            return { success: false, message: "Anda belum ditugaskan untuk mengajar kelas atau mata pelajaran apa pun. Hubungi Admin." };
        }

        // 🛡️ 3. FILTERING KEAMANAN SISI SERVER
        // Hanya kirim kelas yang ada di daftar allowedClasses
        const authorizedClasses = _convertTableToJson(db['classes'] || [])
            .filter(cls => allowedClasses.includes(cls.kelas_nama));

        // Hanya kirim siswa yang berada di kelas-kelas tersebut
        const authorizedStudents = _convertTableToJson(db['students'] || [])
            .filter(s => allowedClasses.includes(s.kelas));

        const authorizedSubjects = _convertTableToJson(db['subjects'] || [])
            .filter(sub => allowedSubjectIds.includes(sub.id.toString()));

        const authorizedMethods = _convertTableToJson(db['subject_methods'] || [])
            .filter(m => allowedSubjectIds.includes(m.subject_id.toString()));

        const authorizedScores = _convertTableToJson(db['scores'] || [])
            .filter(sc => allowedSubjectIds.includes(sc.subject_id.toString()));

        const authorizedRekap = _convertTableToJson(db['rekap_semester'] || [])
            .filter(rk => allowedSubjectIds.includes(rk.subject_id.toString()));

        return {
            success: true,
            target_class: allowedClasses[0], // Jadikan kelas pertama di array sebagai default awal
            classes: authorizedClasses, // Data dropdown
            students: authorizedStudents,
            subjects: authorizedSubjects,
            subject_methods: authorizedMethods,
            scores: authorizedScores,
            rekap_semester: authorizedRekap
        };
    } catch (error) {
        notifyDeveloper(error, "backendGetTeacherDashboard", "");
        throw error;
    }
}

// Tambahkan di Code.gs (Backend)
function backendGetAdminData(token, userAgent) {
    const session = validateSessionBound(token, userAgent);
    if (session.role !== 'admin') throw new Error("Otorisasi Ditolak.");

    const sheetsToFetch = [
        'school', 'schedule', 'classes', 'teachers',
        'subjects', 'subject_methods', 'students', 'scores',
        'rekap_semester'
    ];
    const data = {};

    try {
        const bulkData = _readBulk(sheetsToFetch);

        sheetsToFetch.forEach(sheetName => {
            const rawValues = bulkData[sheetName];

            if (rawValues && rawValues.length > 1) {
                const headers = rawValues[0];
                data[sheetName] = rawValues.slice(1).map(row => {
                    let obj = {};
                    headers.forEach((h, i) => {
                        obj[h] = row[i] !== null && row[i] !== undefined ? row[i].toString() : '';
                    });
                    return obj;
                });
            } else {
                data[sheetName] = [];
            }
        });

        return {
            ...data,
            school: data.school && data.school.length > 0 ? data.school[0] : {},
            schedule: data.schedule && data.schedule.length > 0 ? data.schedule[0] : {}
        };

    } catch (e) {
        throw new Error("Gagal mengambil data Admin: Pastikan Google Sheets API Service aktif! " + e.message);
    }
}

/**
 * 4. VALIDASI KELULUSAN (SERVER-SIDE)
 */
function backendCekKelulusan(nisn, validationKey) {
    const cache = CacheService.getScriptCache();

    // 1. 🛡️ ANTI-BRUTE FORCE (RATE LIMITING)
    const bruteForceKey = `BF_${nisn}`;
    let attempts = cache.get(bruteForceKey);

    if (attempts && parseInt(attempts) >= 3) {
        throw new Error("Terlalu banyak percobaan gagal. Akses untuk NISN ini diblokir selama 5 menit untuk alasan keamanan.");
    }

    try {
        // 2. VALIDASI WAKTU (Anggap sudah menggunakan Cache seperti perbaikan sebelumnya)
        const targetTime = cache.get('SCHEDULE_TARGET_TIME');
        const now = new Date().getTime();
        if (targetTime && now < parseInt(targetTime)) {
            return { success: false, message: "Akses ditolak: Waktu pengumuman belum tiba." };
        }

        const ss = getDb();
        const studentSheet = ss.getSheetByName('students');

        // 3. ⚡ PERFORMANCE OPTIMIZATION: O(1) Lookup menggunakan TextFinder
        const textFinder = studentSheet.createTextFinder(nisn.toString().trim()).matchEntireCell(true);
        const cell = textFinder.findNext();

        if (!cell) {
            // Catat kegagalan
            cache.put(bruteForceKey, (parseInt(attempts || 0) + 1).toString(), 300); // Blokir 5 menit (300 dtk)
            return { success: false, message: "Kredensial tidak valid atau data tidak ditemukan." };
        }

        const rowIndex = cell.getRow();
        const sHeaders = studentSheet.getRange(1, 1, 1, studentSheet.getLastColumn()).getValues()[0];
        const sRowData = studentSheet.getRange(rowIndex, 1, 1, studentSheet.getLastColumn()).getValues()[0];

        const validationIdx = sHeaders.indexOf('tanggal_lahir');

        // Validasi Password (Tanggal Lahir)
        const dbDob = sRowData[validationIdx] ? sRowData[validationIdx].toString().substring(0, 10) : '';
        const inputDob = validationKey ? validationKey.toString().substring(0, 10) : '';

        if (dbDob !== inputDob) {
            // Catat kegagalan
            cache.put(bruteForceKey, (parseInt(attempts || 0) + 1).toString(), 300);
            return { success: false, message: "Kredensial tidak valid atau data tidak ditemukan." };
        }

        // Jika sukses, hapus jejak kegagalan dari memori
        cache.remove(bruteForceKey);

        // Bangun Object Siswa
        let studentObj = {};
        sHeaders.forEach((h, idx) => studentObj[h] = sRowData[idx].toString());

        // 4. 🛠️ ARCHITECT FIX: Ambil SELURUH Data Nilai (Scores & Rekap)
        const db = _readBulk(['scores', 'rekap_semester', 'subject_methods', 'subjects']);

        const scores = [];
        const scHeaders = db['scores'][0] || [];
        const studentIdIdx = scHeaders.indexOf('student_id');

        for (let i = 1; i < db['scores'].length; i++) {
            if (db['scores'][i][studentIdIdx].toString() === studentObj.id) {
                let scObj = {};
                scHeaders.forEach((h, idx) => scObj[h] = db['scores'][i][idx].toString());
                scores.push(scObj);
            }
        }

        const rekap = [];
        const rkHeaders = db['rekap_semester'][0] || [];
        const rkStudentIdIdx = rkHeaders.indexOf('student_id');

        for (let i = 1; i < db['rekap_semester'].length; i++) {
            if (db['rekap_semester'][i][rkStudentIdIdx].toString() === studentObj.id) {
                let rkObj = {};
                rkHeaders.forEach((h, idx) => rkObj[h] = db['rekap_semester'][i][idx].toString());
                rekap.push(rkObj);
            }
        }

        // Konversi Subjects & Methods untuk Frontend agar bisa merender nama mapel dengan benar
        const subjects = _convertTableToJson(db['subjects'] || []);
        const methods = _convertTableToJson(db['subject_methods'] || []);

        return {
            success: true,
            student: studentObj,
            scores: scores,
            rekap_semester: rekap, // Data yang sebelumnya hilang kini terselamatkan
            subjects: subjects,
            methods: methods
        };
    } catch (error) {
        notifyDeveloper(error, "backendCekKelulusan", nisn);
        throw error;
    }
}

function backendSaveTeacherCompound(token, csrfToken, userAgent, payload) {
    const userSession = validateSessionBound(token, userAgent);
    _verifyCsrf(token, csrfToken);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error("Sistem sibuk. Mohon tunggu.");

    try {
        const ss = getDb();
        const tSheet = ss.getSheetByName('teachers');
        const uSheet = ss.getSheetByName('users');

        let userIdToUse = payload.user_id;
        const isNew = !payload.id;

        // 1. MANAJEMEN AKUN (Tabel 'users')
        if (isNew) {
            // MODE TAMBAH BARU
            if (!payload.password || payload.password.length < 6) throw new Error("Password minimal 6 karakter.");
            userIdToUse = generateUUID();

            const uHeaders = uSheet.getRange(1, 1, 1, uSheet.getLastColumn()).getValues()[0];
            const newRowUser = uHeaders.map(h => {
                if (h === 'id') return userIdToUse;
                if (h === 'username') return payload.username.toString().trim();
                if (h === 'password') return hashPassword(payload.password);
                if (h === 'role') return 'teacher';
                return '';
            });
            uSheet.appendRow(newRowUser);
        } else {
            // MODE EDIT - Ambil user_id dari database (Anti-IDOR)
            const tDataAll = tSheet.getDataRange().getValues();
            const existingTeacher = tDataAll.find(row => row[0].toString() === payload.id.toString());
            if (!existingTeacher) throw new Error("Data guru tidak ditemukan.");

            userIdToUse = existingTeacher[5]; // Ambil user_id asli dari kolom ke-6

            // Update Password/Username jika diisi
            const uDataAll = uSheet.getDataRange().getValues();
            const userRowIdx = uDataAll.findIndex(row => row[0].toString() === userIdToUse.toString());
            if (userRowIdx > 0) {
                if (payload.password && payload.password.trim() !== '') {
                    uSheet.getRange(userRowIdx + 1, 3).setNumberFormat('@').setValue(hashPassword(payload.password));
                }
                uSheet.getRange(userRowIdx + 1, 2).setNumberFormat('@').setValue(payload.username.trim());
            }
        }

        // 2. MANAJEMEN PROFIL (Tabel 'teachers')
        const tHeaders = tSheet.getRange(1, 1, 1, tSheet.getLastColumn()).getValues()[0];

        // Sanitasi input array (kelas dan mapel)
        const cleanClassIds = payload.kelas_ajar ? payload.kelas_ajar.replace(/\s+/g, '') : '';
        const cleanSubjectIds = payload.subject_ids ? payload.subject_ids.replace(/\s+/g, '') : '';

        if (isNew) {
            const tId = generateUUID();
            const newRowTeacher = tHeaders.map(h => {
                if (h === 'id') return tId;
                if (h === 'user_id') return userIdToUse;
                if (h === 'kelas_ajar') return cleanClassIds;
                if (h === 'subject_ids') return cleanSubjectIds;
                return payload[h] !== undefined ? payload[h].toString() : '';
            });
            tSheet.appendRow(newRowTeacher);
        } else {
            const tDataAll = tSheet.getDataRange().getValues();
            const tRowIdx = tDataAll.findIndex(row => row[0].toString() === payload.id.toString());

            if (tRowIdx > 0) {
                const updatedRowTeacher = tHeaders.map((h, colIndex) => {
                    if (h === 'user_id') return userIdToUse; // Dikunci
                    if (h === 'kelas_ajar') return cleanClassIds;
                    if (h === 'subject_ids') return cleanSubjectIds;
                    const val = payload[h] !== undefined ? payload[h] : tDataAll[tRowIdx][colIndex];
                    return val !== null && val !== undefined ? val.toString() : '';
                });
                tSheet.getRange(tRowIdx + 1, 1, 1, tHeaders.length).setValues([updatedRowTeacher]);
            }
        }

        // 📡 AUDIT TRAIL: Catat aktivitas simpan guru
        notifyMonitoring("👨‍🏫 Simpan Data Guru", userSession.username, isNew ? "Registrasi Guru baru" : `Update Guru (ID: ${payload.id || '-'})`);

        return { success: true, message: "Guru dan Akun berhasil disimpan secara atomik." };
    } finally {
        lock.releaseLock();
    }
}

function backendSaveClassCompound(token, payload) {
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    if (!payload.kelas_nama) throw new Error("Nama kelas wajib diisi.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(40000)) throw new Error("Sistem sibuk. Mohon tunggu.");

    try {
        const ss = getDb();
        const cSheet = ss.getSheetByName('classes');
        const tSheet = ss.getSheetByName('teachers');
        const sSheet = ss.getSheetByName('students');

        const cData = cSheet.getDataRange().getValues();
        let isNew = !payload.id;
        let oldClassName = "";

        // 1. UPDATE/INSERT TABEL CLASSES
        if (isNew) {
            // Cek Duplikasi Nama Kelas (Case-Insensitive)
            const isDuplicate = cData.some((row, idx) => idx > 0 && row[1].toString().toLowerCase() === payload.kelas_nama.toLowerCase());
            if (isDuplicate) throw new Error("Nama kelas sudah ada!");

            payload.id = generateUUID();
            cSheet.appendRow([payload.id, payload.kelas_nama, payload.guru_id || '']);
        } else {
            const cRowIdx = cData.findIndex((row, idx) => idx > 0 && row[0].toString() === payload.id);
            if (cRowIdx > 0) {
                oldClassName = cData[cRowIdx][1].toString(); // Backup nama lama untuk Cascade
                cSheet.getRange(cRowIdx + 1, 2, 1, 2).setNumberFormat('@').setValues([[payload.kelas_nama, payload.guru_id || '']]);
            } else { throw new Error("Data kelas tidak ditemukan."); }
        }

        // 2. SINKRONISASI WALI KELAS (Tabel Teachers)
        const tData = tSheet.getDataRange().getValues();

        // Lepaskan tugas dari guru lama yang sebelumnya memegang kelas ini
        for (let i = 1; i < tData.length; i++) {
            if (tData[i][4] === oldClassName || tData[i][4] === payload.kelas_nama) {
                tSheet.getRange(i + 1, 5).setValue('');
            }
        }

        // Tugaskan ke Guru Baru (jika guru_id dipilih)
        if (payload.guru_id) {
            const newGuruIdx = tData.findIndex((row, idx) => idx > 0 && row[0] === payload.guru_id);
            if (newGuruIdx > 0) {
                tSheet.getRange(newGuruIdx + 1, 5).setNumberFormat('@').setValue(payload.kelas_nama);
            }
        }

        // 3. CASCADE UPDATE KE TABEL SISWA (Jika Nama Kelas Berubah)
        if (!isNew && oldClassName !== payload.kelas_nama && oldClassName !== "") {
            const sData = sSheet.getDataRange().getValues();
            for (let i = 1; i < sData.length; i++) {
                if (sData[i][3].toString() === oldClassName) { // Kolom 'kelas' di tabel students
                    sSheet.getRange(i + 1, 4).setNumberFormat('@').setValue(payload.kelas_nama);
                }
            }
        }

        return { success: true, message: "Kelas dan seluruh relasinya berhasil disinkronisasi." };
    } catch (e) {
        throw new Error("Gagal menyimpan: " + e.message);
    } finally {
        lock.releaseLock();
    }
}

function backendDeleteClassSafe(token, classId) {
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error("Sistem sibuk.");

    try {
        const ss = getDb();
        const cSheet = ss.getSheetByName('classes');
        const cData = cSheet.getDataRange().getValues();
        const targetRowIdx = cData.findIndex((row, idx) => idx > 0 && row[0].toString() === classId.toString());

        if (targetRowIdx === -1) throw new Error("Kelas tidak ditemukan.");
        const className = cData[targetRowIdx][1].toString();

        // 🛡️ SAFEGUARD: Validasi Keberadaan Siswa
        const sSheet = ss.getSheetByName('students');
        const sData = sSheet.getDataRange().getValues();
        const hasStudents = sData.some((row, idx) => idx > 0 && row[3].toString() === className);

        if (hasStudents) {
            throw new Error(`Gagal: Kelas ${className} masih memiliki siswa terdaftar.`);
        }

        // Cleanup: Hapus tugas wali kelas pada guru terkait
        const tSheet = ss.getSheetByName('teachers');
        const tData = tSheet.getDataRange().getValues();
        const guruRowIdx = tData.findIndex((row, idx) => idx > 0 && row[4].toString() === className);
        if (guruRowIdx > 0) tSheet.getRange(guruRowIdx + 1, 5).setValue('');

        cSheet.deleteRow(targetRowIdx + 1);
        return { success: true, message: "Kelas berhasil dihapus bersih." };
    } catch (e) {
        throw new Error(e.message);
    } finally {
        lock.releaseLock();
    }
}

function backendSaveSubjectCompound(token, payload) {
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    // payload format yang diharapkan dari frontend:
    // { id: '...', subject_name: 'Matematika', methods: ['Formatif', 'Sumatif'] }

    if (!payload.subject_name || !payload.methods || payload.methods.length === 0) {
        throw new Error("Penolakan Keamanan: Nama mapel dan minimal 1 metode wajib diisi.");
    }

    // Proteksi Duplikasi Metode di Server-side
    const uniqueMethods = [...new Set(payload.methods)];

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error("Sistem sibuk. Coba lagi.");

    try {
        const ss = getDb();
        const subSheet = ss.getSheetByName('subjects');
        const methSheet = ss.getSheetByName('subject_methods');

        let subjectId = payload.id;

        // 1. SIMPAN/UPDATE MATA PELAJARAN
        if (!subjectId) {
            subjectId = 'sub_' + new Date().getTime(); // Prefix untuk kemudahan baca
            subSheet.appendRow([subjectId, payload.subject_name]);
        } else {
            const subData = subSheet.getDataRange().getValues();
            const rowIndex = subData.findIndex(row => row[0].toString() === subjectId.toString());
            if (rowIndex > 0) {
                subSheet.getRange(rowIndex + 1, 2).setNumberFormat('@').setValue(payload.subject_name);
            } else {
                throw new Error("Mapel tidak ditemukan.");
            }
        }

        // 2. SINKRONISASI METODE (Hapus yang lama, masukkan yang baru - Idempotent pattern)
        const methData = methSheet.getDataRange().getValues();
        let rowsToDelete = [];

        // Cari baris metode lama yang terkait dengan mapel ini
        for (let i = methData.length - 1; i > 0; i--) {
            if (methData[i][1].toString() === subjectId.toString()) {
                rowsToDelete.push(i + 1);
            }
        }

        // Hapus baris lama dari bawah ke atas agar index tidak bergeser
        rowsToDelete.forEach(rowIdx => methSheet.deleteRow(rowIdx));

        // Insert metode baru secara massal (Batch Insert)
        const newMethodRows = uniqueMethods.map(method => [
            generateUUID(), subjectId, method
        ]);

        if (newMethodRows.length > 0) {
            methSheet.getRange(methSheet.getLastRow() + 1, 1, newMethodRows.length, 3)
                .setNumberFormat('@')
                .setValues(newMethodRows);
        }

        return { success: true, message: "Mata pelajaran berhasil disinkronisasi." };

    } catch (e) {
        throw new Error("Transaksi Gagal: " + e.message);
    } finally {
        lock.releaseLock();
    }
}

function backendDeleteSubjectCascade(token, subjectId) {
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(40000)) throw new Error("Sistem sibuk melakukan pembersihan. Coba lagi.");

    try {
        const ss = getDb();

        // 1. HAPUS MAPEL UTAMA
        const subSheet = ss.getSheetByName('subjects');
        const subData = subSheet.getDataRange().getValues();
        const subRowIdx = subData.findIndex(row => row[0].toString() === subjectId.toString());
        if (subRowIdx > 0) subSheet.deleteRow(subRowIdx + 1);

        // 2. CASCADING DELETE: Hapus Metode Terkait
        const methSheet = ss.getSheetByName('subject_methods');
        const methData = methSheet.getDataRange().getValues();
        for (let i = methData.length - 1; i > 0; i--) {
            if (methData[i][1].toString() === subjectId.toString()) {
                methSheet.deleteRow(i + 1);
            }
        }

        // 3. CLEANUP PROFIL GURU: Hapus ID Mapel dari akses guru (Subj-BAC)
        const tSheet = ss.getSheetByName('teachers');
        const tData = tSheet.getDataRange().getValues();
        for (let i = 1; i < tData.length; i++) {
            let currentSubjects = (tData[i][6] || '').toString(); // Kolom subject_ids
            if (currentSubjects.includes(subjectId)) {
                let updatedSubjects = currentSubjects.split(',')
                    .filter(id => id.trim() !== subjectId.toString())
                    .join(',');
                tSheet.getRange(i + 1, 7).setNumberFormat('@').setValue(updatedSubjects);
            }
        }

        // CATATAN ARSITEK: Untuk tabel 'scores' dan 'rekap_semester', secara arsitektur sebaiknya 
        // dibiarkan (Soft Delete) sebagai arsip historis, atau diserahkan pada kebijakan 
        // institusi apakah nilai siswa harus ikut dihapus permanen.

        return { success: true, message: "Mata pelajaran beserta relasi metodenya berhasil dihapus bersih." };

    } catch (e) {
        throw new Error("Gagal melakukan cascading delete: " + e.message);
    } finally {
        lock.releaseLock();
    }
}

function backendDeleteStudentCascade(token, studentId) {
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak: Hanya Admin yang dapat menghapus data siswa.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(40000)) throw new Error("Sistem sibuk melakukan pembersihan data. Coba lagi.");

    try {
        const ss = getDb();

        // 1. HAPUS PROFIL SISWA
        const sSheet = ss.getSheetByName('students');
        const sData = sSheet.getDataRange().getValues();
        const sRowIdx = sData.findIndex(row => row[0].toString() === studentId.toString());
        if (sRowIdx > 0) sSheet.deleteRow(sRowIdx + 1);
        else throw new Error("Siswa tidak ditemukan.");

        // 2. CASCADING DELETE: Hapus Asesmen Akhir Siswa (Tabel 'scores')
        const scoreSheet = ss.getSheetByName('scores');
        const scoreData = scoreSheet.getDataRange().getValues();
        // Loop terbalik (dari bawah ke atas) agar penghapusan baris tidak menggeser index
        for (let i = scoreData.length - 1; i > 0; i--) {
            // Index 1 adalah kolom 'student_id'
            if (scoreData[i][1].toString() === studentId.toString()) {
                scoreSheet.deleteRow(i + 1);
            }
        }

        // 3. CASCADING DELETE: Hapus Rekap Semester (Tabel 'rekap_semester')
        const rekapSheet = ss.getSheetByName('rekap_semester');
        const rekapData = rekapSheet.getDataRange().getValues();
        for (let i = rekapData.length - 1; i > 0; i--) {
            // Index 1 adalah kolom 'student_id'
            if (rekapData[i][1].toString() === studentId.toString()) {
                rekapSheet.deleteRow(i + 1);
            }
        }

        return { success: true, message: "Siswa dan seluruh rekam nilainya berhasil dihapus bersih." };

    } catch (e) {
        throw new Error("Gagal menghapus siswa: " + e.message);
    } finally {
        lock.releaseLock();
    }
}

/**
 * FUNGSI PENYIMPANAN DATA (DENGAN LOCK SERVICE & OPTIMASI GETVALUES)
 */
function backendSaveData(token, csrfToken, tableName, payload) {
    // 1. SATPAM: Siapa yang mencoba menyimpan?
    const userSession = validateSession(token);
    _verifyCsrf(token, csrfToken);

    // 2. OTORISASI: Guru tidak boleh mengubah tabel sekolah atau akun!
    const adminOnlyTables = ['school', 'schedule', 'classes', 'teachers', 'subjects', 'users'];
    if (userSession.role !== 'admin' && adminOnlyTables.includes(tableName)) {
        throw new Error("Akses ditolak: Anda tidak memiliki izin Admin.");
    }

    // 3. Inisialisasi Pengunci Transaksi
    const lock = LockService.getScriptLock();

    // 4. Coba mengunci proses maksimal selama 30.000 milidetik (30 detik)
    if (!lock.tryLock(30000)) {
        throw new Error("Sistem sedang sibuk. Mohon tunggu beberapa detik dan coba lagi.");
    }

    try {
        const ss = getDb(); // <-- Menggunakan brankas rahasia
        const sheet = ss.getSheetByName(tableName);
        if (!sheet) throw new Error("Tabel '" + tableName + "' tidak ditemukan.");

        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

        // OPTIMASI: getValues() jauh lebih cepat daripada getDisplayValues()
        const allData = sheet.getDataRange().getValues();
        const idIndex = headers.indexOf('id');

        // SECURITY INTERCEPTOR: Hash password jika tabelnya adalah 'users'
        if (tableName === 'users' && payload.password && payload.password.length < 64) {
            payload.password = hashPassword(payload.password);
        }

        // SECURITY INTERCEPTOR: Cegah Guru mengedit siswa kelas lain (IDOR Patch) & Filter Subjek (Subj-BAC)
        if (userSession.role === 'teacher' && (tableName === 'scores' || tableName === 'rekap_semester')) {
            const tData = ss.getSheetByName('teachers').getDataRange().getValues();
            const teacherProfile = tData.find(row => row[5] === userSession.id); // index 5 = user_id

            // 🛡️ CEK KELAS
            const targetClass = teacherProfile?.[4];
            const sData = ss.getSheetByName('students').getDataRange().getValues();
            const studentExistsInClass = sData.some(row => row[0] === payload.student_id && row[3] === targetClass);
            if (!studentExistsInClass) throw new Error("Peringatan Keamanan: Ini bukan siswa kelas Anda!");

            // 🛡️ CEK MATA PELAJARAN (NEW)
            const allowedSubjectIds = (teacherProfile?.[6] || '').toString().split(','); // index 6 = subject_ids
            if (!allowedSubjectIds.includes(payload.subject_id.toString())) {
                throw new Error("Peringatan Keamanan: Anda tidak berhak mengubah nilai mata pelajaran ini!");
            }
        }

        // =========================================================
        // 🛡️ SECURITY INTERCEPTOR: Sanitasi Input Nilai Asesmen
        // =========================================================
        if (tableName === 'scores' && payload.score !== undefined) {
            payload.score = _sanitizeGradeInput(payload.score);
        }

        // =========================================================
        // 🛡️ SECURITY INTERCEPTOR: Validasi Unique NISN & Sanitasi Tanggal
        // =========================================================
        if (tableName === 'students') {
            const nisnIndex = headers.indexOf('nisn');
            const nisnBaru = payload.nisn ? payload.nisn.toString().trim() : '';

            if (!nisnBaru) throw new Error("NISN tidak boleh kosong!");

            // Cek duplikasi NISN di seluruh data
            for (let i = 1; i < allData.length; i++) {
                // Jika NISN sama, DAN ID-nya berbeda (artinya ini data siswa lain, bukan sedang edit diri sendiri)
                if (allData[i][nisnIndex].toString().trim() === nisnBaru &&
                    allData[i][idIndex].toString() !== payload.id) {
                    throw new Error(`Integritas Gagal: NISN ${nisnBaru} sudah digunakan oleh siswa lain!`);
                }
            }

            // Sanitasi Format Tanggal Lahir (Password) agar selalu YYYY-MM-DD
            if (payload.tanggal_lahir) {
                // Pastikan format string aman
                payload.tanggal_lahir = payload.tanggal_lahir.toString().substring(0, 10);
            }
        }
        // =========================================================
        // 🛡️ SECURITY INTERCEPTOR: Validasi Jadwal Pengumuman
        // =========================================================
        if (tableName === 'schedule') {
            if (payload.announcement_date && !/^\d{4}-\d{2}-\d{2}$/.test(payload.announcement_date)) {
                throw new Error("Format tanggal tidak valid (YYYY-MM-DD).");
            }
            if (payload.announcement_time && !/^\d{2}:\d{2}(:\d{2})?$/.test(payload.announcement_time)) {
                throw new Error("Format waktu tidak valid (HH:mm atau HH:mm:ss).");
            }
            if (payload.timezone && !/^[+-]\d{2}:\d{2}$/.test(payload.timezone)) {
                throw new Error("Format zona waktu tidak valid (±HH:mm).");
            }
        }

        if (!payload.id) {
            // Mode INSERT
            payload.id = generateUUID();
            let newRow = headers.map(header => {
                // Jangan paksa toString() jika itu angka, agar Spreadsheet bisa mengenalinya
                const val = payload[header];
                return (val !== undefined && val !== null) ? val : '';
            });

            const targetRow = sheet.getLastRow() + 1;
            const range = sheet.getRange(targetRow, 1, 1, newRow.length);
            
            // Hanya gunakan format teks jika BUKAN tabel nilai/rekap
            if (tableName !== 'scores' && tableName !== 'rekap_semester') {
                range.setNumberFormat('@');
            }
            range.setValues([newRow]);
        } else {
            // ⚡ PERFORMANCE FIX: Mode UPDATE dengan V8 Array Indexing
            // Ekstrak HANYA kolom ID untuk pencarian berkecepatan tinggi (O(N) yang dioptimasi engine)
            const idList = allData.map(row => row[idIndex].toString());
            const targetIndex = idList.indexOf(payload.id.toString());

            if (targetIndex > -1) {
                // targetIndex 0 adalah header, data dimulai dari index 1.
                // Row di Spreadsheet dimulai dari 1. Jadi baris aslinya adalah targetIndex + 1.
                let rowIndex = targetIndex + 1;

                let updatedRow = headers.map((header, colIndex) => {
                    const val = payload[header] !== undefined ? payload[header] : allData[targetIndex][colIndex];
                    return val !== null && val !== undefined ? val : '';
                });

                const range = sheet.getRange(rowIndex, 1, 1, headers.length);
                
                // Hanya gunakan format teks jika BUKAN tabel nilai/rekap
                if (tableName !== 'scores' && tableName !== 'rekap_semester') {
                    range.setNumberFormat('@');
                }
                range.setValues([updatedRow]);
            } else {
                // Jika ID dikirim tapi tidak ditemukan, kembalikan error (Jangan Fallback Insert agar data tidak duplikat)
                throw new Error("Integritas Data Gagal: ID tidak ditemukan untuk di-update.");
            }
        }
        // 🛡️ CACHE INVALIDATION: Jika admin mengubah jadwal atau konfigurasi, hancurkan cache lama
        if (tableName === 'schedule' || tableName === 'school') {
            CacheService.getScriptCache().remove('SCHEDULE_TARGET_TIME');
            CacheService.getScriptCache().remove('PUBLIC_CONFIG');

            // ⚡ INSTANT CACHE UPDATE: Jika ini tabel schedule, langsung hitung timestamp target
            if (tableName === 'schedule') {
                if (payload.announcement_date && payload.announcement_time) {
                    let timeStr = payload.announcement_time;
                    if (timeStr.length === 5) timeStr += ':00'; // Pastikan format HH:mm:ss
                    const tz = payload.timezone || '+08:00';
                    const targetTime = new Date(`${payload.announcement_date}T${timeStr}${tz}`).getTime();
                    if (!isNaN(targetTime)) {
                        // Simpan ke cache selama 6 jam (21600 detik)
                        CacheService.getScriptCache().put('SCHEDULE_TARGET_TIME', targetTime.toString(), 21600);
                    }
                }
            }
        }

        // 🛡️ SECURITY FIX: Jangan pernah mengembalikan hash password ke klien
        if (tableName === 'users' && payload.password) {
            delete payload.password; // Hapus properti password dari memori V8 sebelum direturn
        }

        // 📡 AUDIT TRAIL: Catat perubahan status kelulusan siswa
        if (tableName === 'students' && payload.status) {
          notifyMonitoring("🎓 Ubah Status Kelulusan", userSession.username, `Siswa ID ${payload.id} → ${payload.status}`);
        }

        return { success: true, data: payload };
    } catch (error) {
        notifyDeveloper(error, `backendSaveData (${tableName})`, userSession?.username || "Unknown");
        throw new Error("Gagal menyimpan data: " + error.message);
    } finally {
        // 5. Wajib lepaskan kunci apapun yang terjadi
        lock.releaseLock();
    }
}

function backendLogin(username, password, userAgent = '') {
    try {
        if (!username || !password) return { success: false, message: 'Kredensial tidak lengkap' };

        const cache = CacheService.getScriptCache();
        // Sanitasi input untuk key cache agar case-insensitive
        const cleanUsername = username.toString().trim().toLowerCase();

        // 🛡️ ANTI BRUTE-FORCE: Cek apakah akun sedang terkunci
        const attemptKey = `LOCKOUT_${cleanUsername}`;
        let attempts = cache.get(attemptKey);

        if (attempts && parseInt(attempts) >= 5) {
            return {
                success: false,
                message: 'Akses diblokir sementara karena terlalu banyak percobaan gagal. Silakan coba lagi dalam 15 menit.'
            };
        }

        const ss = getDb();
        const sheet = ss.getSheetByName('users');
        if (!sheet) return { success: false, message: 'CRITICAL: Tabel pengguna tidak ditemukan.' };

        const data = sheet.getDataRange().getValues();
        if (data.length <= 1) return { success: false, message: 'Sistem belum memiliki pengguna.' };

        const headers = data[0];
        const userRow = data.slice(1).find(row => {
            const rowUsername = row[headers.indexOf('username')] !== null ? row[headers.indexOf('username')].toString().trim().toLowerCase() : '';
            return rowUsername === cleanUsername;
        });

        if (!userRow) {
            // Jika username tidak ada, tetap catat sebagai percobaan gagal (Mencegah Username Enumeration)
            cache.put(attemptKey, (parseInt(attempts || 0) + 1).toString(), 900); // 900 detik = 15 menit
            return { success: false, message: 'Username atau password salah.' };
        }

        const hashedInputPassword = hashPassword(password);
        const dbPassword = userRow[headers.indexOf('password')];

        // Verifikasi Password Hash
        if (dbPassword === hashedInputPassword) {
            // ✅ LOGIN BERHASIL: Bersihkan status kegagalan dari memori
            cache.remove(attemptKey);

            const token = generateUUID();
            const csrfToken = generateUUID();   // <-- BARU
            const role = userRow[headers.indexOf('role')];
            const id = userRow[headers.indexOf('id')];
            const userRealName = userRow[headers.indexOf('username')]; // Ambil casing aslinya

            const sessionPayload = JSON.stringify({
                id: id,
                role: role,
                username: userRealName,
                userAgent: userAgent
            });
            cache.put(token, sessionPayload, 21600);
            cache.put(`CSRF_${token}`, csrfToken, 21600); // ✅ SIMPAN CSRF TOKEN KE CACHE

            notifyMonitoring(`🔑 User Login: ${userRealName} (${role})`, "Login System");

            return {
                success: true,
                data: {
                    token: token,
                    role: role,
                    username: userRealName,
                    id: id,
                    csrfToken: csrfToken   // ✅ KELUARKAN CSRF TOKEN
                }
            };
        } else {
            // ❌ LOGIN GAGAL: Tambah hitungan gagal
            const newAttemptCount = parseInt(attempts || 0) + 1;
            cache.put(attemptKey, newAttemptCount.toString(), 900);

            const remainingAttempts = 5 - newAttemptCount;
            let msg = 'Username atau password salah.';
            if (remainingAttempts > 0 && remainingAttempts <= 2) {
                msg += ` (Sisa percobaan: ${remainingAttempts}x)`;
            }

            return { success: false, message: msg };
        }
    } catch (error) {
        // 1. Laporkan detail teknis ke Developer secara rahasia
        notifyDeveloper(error, "backendLogin Endpoint", username);

        // 2. Lemparkan error generik ke user agar aman (Obfuscation)
        return { success: false, message: 'Terjadi kesalahan internal server. Tim teknis telah dinotifikasi.' };
    }
}

/** 5. DELETE DATA */
/**
 * ARCHITECT FIX: Penghapusan Guru secara tuntas (Clean Delete)
 */
function backendDeleteData(token, csrfToken, userAgent, type, id) {
    const session = validateSessionBound(token, userAgent);
    _verifyCsrf(token, csrfToken);
    if (session.role !== 'admin') throw new Error("Akses ditolak.");

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error("Server sibuk.");

    try {
        const ss = getDb();
        const sheet = ss.getSheetByName(type);
        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const idIdx = headers.indexOf('id');

        for (let i = 1; i < data.length; i++) {
            if (data[i][idIdx] === id) {
                
                // Jika yang dihapus adalah guru, hapus juga akun loginnya di tabel 'users'
                if (type === 'teachers') {
                    const usernameIdx = headers.indexOf('username');
                    const teacherUsername = data[i][usernameIdx];
                    _deleteUserAccount(teacherUsername);
                }

                sheet.deleteRow(i + 1);
                return { success: true };
            }
        }
        throw new Error("ID tidak ditemukan di database.");
    } finally {
        lock.releaseLock();
    }
}

// Fungsi internal untuk menghapus akun user terkait guru
function _deleteUserAccount(username) {
    const ss = getDb();
    const userSheet = ss.getSheetByName('users');
    const userData = userSheet.getDataRange().getValues();
    for (let i = 1; i < userData.length; i++) {
        if (userData[i][1] === username) { // Index 1 adalah kolom username
            userSheet.deleteRow(i + 1);
            break;
        }
    }
}

/**
 * Advanced Helper: Read in Bulk (Architect Standard)
 * Menggunakan Advanced Sheets Service untuk mengambil banyak data dalam satu request.
 */
function _readBulk(sheetsToFetch) {
    const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error("CRITICAL: SPREADSHEET_ID belum diset di Script Properties!");

    const bulkData = {};

    try {
        const response = Sheets.Spreadsheets.Values.batchGet(id, {
            ranges: sheetsToFetch,
            majorDimension: "ROWS"
        });

        response.valueRanges.forEach((rangeObj, index) => {
            // Jika ada isinya, simpan. Jika kosong, pastikan menjadi array kosong.
            bulkData[sheetsToFetch[index]] = rangeObj.values || [];
        });

        return bulkData;
    } catch (e) {
        throw new Error("Gagal memuat bulk data: Pastikan Google Sheets API Service aktif! Detail: " + e.message);
    }
}

/**
 * 6. UTILITIES / HELPERS
 * Generate Unique ID (Safe Replacement for Date.now())
 */
function generateUUID() {
    return Utilities.getUuid();
}

function validateSession(token) {
    if (!token) throw new Error("Sesi tidak valid. Silakan login kembali.");
    const cache = CacheService.getScriptCache();
    const session = cache.get(token);
    if (!session) throw new Error("Sesi kedaluwarsa. Silakan login kembali.");
    return JSON.parse(session);
}

function validateSessionBound(token, userAgent) {
    if (!token) throw new Error("Token tidak ditemukan.");
    const sessionData = CacheService.getScriptCache().get(token);
    if (!sessionData) throw new Error("Sesi tidak valid atau telah kedaluwarsa.");
    const session = JSON.parse(sessionData);
    // Bandingkan userAgent (abaikan jika userAgent kosong, misal pengujian backend)
    if (session.userAgent && userAgent && session.userAgent !== userAgent) {
        throw new Error("Sesi tidak dikenali (Session Binding Violation). Silakan login ulang untuk keamanan.");
    }
    return session;
}

function _verifyCsrf(token, csrfToken) {
    if (!csrfToken) throw new Error("CSRF token tidak ditemukan.");
    const cache = CacheService.getScriptCache();
    const stored = cache.get(`CSRF_${token}`);
    if (!stored || stored !== csrfToken) {
        throw new Error("Validasi keamanan gagal. Refresh halaman dan coba lagi.");
    }
}

function backendLogout(token) {
    if (!token) return { success: false, message: "Token tidak ditemukan" };

    // Hapus sesi dari memori server secara permanen
    CacheService.getScriptCache().remove(token);

    return { success: true, message: "Sesi berhasil dihancurkan secara aman." };
}

/**
 * ENGINE SANITASI: Memaksa nilai ke float 0.00 - 100.00 (Safe Math)
 */
function _sanitizeGradeInput(val) {
    if (val === '' || val === null || val === undefined) return '';
    let num = parseFloat(val.toString().replace(',', '.'));
    if (isNaN(num)) return '';
    if (num > 100) num = 100;
    if (num < 0) num = 0;
    // Kembalikan number, bukan string
    return Math.round((num + Number.EPSILON) * 100) / 100;
}

/** 7. USER MANAGEMENT (SECURE) */
// Fetch user list (Excludes passwords)
function backendGetUsersSecure(token, userAgent) {
    // 1. SATPAM: Admin Only
    const userSession = validateSessionBound(token, userAgent);
    if (userSession.role !== 'admin') throw new Error("Akses ditolak.");

    const ss = getDb(); // <-- Menggunakan brankas rahasia
    const sheet = ss.getSheetByName('users');
    if (!sheet) return [];

    const data = sheet.getDataRange().getDisplayValues();
    if (data.length <= 1) return []; // Hanya ada header

    const headers = data[0];
    const rows = data.slice(1);

    return rows.map(row => {
        let obj = {};
        headers.forEach((h, i) => {
            // KUNCI KEAMANAN: Abaikan kolom password
            if (h !== 'password') {
                obj[h] = row[i];
            }
        });
        return obj;
    });
}

// Memproses ganti password atau ubah role
/**
 * REFACTORED: Secure Account Management System
 * Mendukung Admin (Global) dan Guru (Self-service)
 */
function backendUpdateUserAccount(token, csrfToken, userAgent, userId, action, value) {
    const session = validateSessionBound(token, userAgent);
    _verifyCsrf(token, csrfToken);
    
    // 🛡️ SECURITY BLOCK 1: Otorisasi Berdasarkan Peran
    const isAdmin = session.role === 'admin';
    const isTargetSelf = session.id === userId;

    // Guru dilarang keras mengubah role siapa pun
    if (action === 'change_role' && !isAdmin) {
        throw new Error("Pelanggaran Keamanan: Anda tidak memiliki wewenang mengubah hak akses.");
    }

    // Guru hanya boleh mereset password diri sendiri (Anti-IDOR)
    if (!isAdmin && !isTargetSelf) {
        throw new Error("Pelanggaran Keamanan: Anda tidak diizinkan mengubah kredensial pengguna lain.");
    }

    // 🛡️ SECURITY BLOCK 2: Validasi Input
    if (action === 'reset_password') {
        if (!value || value.toString().trim().length < 6) {
            throw new Error("Validasi Gagal: Kata sandi minimal 6 karakter.");
        }
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) throw new Error("Sistem sibuk. Mohon tunggu.");

    try {
        const ss = getDb();
        const sheet = ss.getSheetByName('users');
        const textFinder = sheet.createTextFinder(userId.toString()).matchEntireCell(true);
        const cell = textFinder.findNext();

        if (!cell) throw new Error("Data pengguna tidak ditemukan.");
        const rowIndex = cell.getRow();
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

        if (action === 'reset_password') {
            const passIndex = headers.indexOf('password') + 1;
            sheet.getRange(rowIndex, passIndex)
                 .setNumberFormat('@')
                 .setValue(hashPassword(value.trim()));
            
            return { success: true, message: 'Kata sandi berhasil diperbarui.' };

        } else if (action === 'change_role' && isAdmin) {
            const roleIndex = headers.indexOf('role') + 1;
            sheet.getRange(rowIndex, roleIndex)
                 .setNumberFormat('@')
                 .setValue(value);
            
            return { success: true, message: 'Hak akses berhasil diubah.' };
        }

    } catch (e) {
        throw new Error("Gagal memproses permintaan: " + e.message);
    } finally {
        lock.releaseLock();
    }
}

/** 8. PHOTO UPLOAD (CDN OPTIMIZED) */
function backendUploadStudentPhoto(token, studentId, base64Data, mimeType, fileName) {
  const session = validateSession(token);

  const allowedMimeTypes = ['image/jpeg', 'image/png', 'image/webp'];
  if (!allowedMimeTypes.includes(mimeType.toLowerCase())) {
    throw new Error("Kritis: Format berkas ditolak. Hanya izinkan JPG, PNG, atau WEBP.");
  }

  try {
    const ss = getDb();
    const studentSheet = ss.getSheetByName('students');
    const studentData = studentSheet.getDataRange().getValues();
    const headers = studentData[0];
    const nisnIndex = headers.indexOf('nisn');
    const idIndex = headers.indexOf('id');

    let nisn = '';
    for (let i = 1; i < studentData.length; i++) {
      if (studentData[i][idIndex].toString() === studentId.toString()) {
        nisn = studentData[i][nisnIndex].toString().trim();
        break;
      }
    }
    if (!nisn) throw new Error("Siswa tidak ditemukan atau NISN kosong.");

    const folder = getDriveFolder();
    const oldFileName = `FOTO_${nisn}`;
    const existingFiles = folder.getFilesByName(oldFileName);
    while (existingFiles.hasNext()) {
      existingFiles.next().setTrashed(true);
    }

    const cleanBase64 = base64Data.split(',')[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), mimeType, oldFileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const photoUrl = `https://drive.google.com/thumbnail?id=${file.getId()}&sz=w800`;

    notifyMonitoring("📸 Upload Foto Siswa", session.username, `Siswa ID: ${studentId}`);

    return backendSaveData(token, 'students', { id: studentId, photo: photoUrl });

  } catch (error) {
    notifyDeveloper(error, "backendUploadStudentPhoto", studentId || "Unknown");
    throw new Error("Gagal mengunggah foto: " + error.message);
  }
}

/** 10. SCHOOL LOGO UPLOAD (HEADER) */
/** 10. SCHOOL LOGO UPLOAD (SECURED & OPTIMIZED) */
function backendUploadSchoolAsset(token, type, base64Data, mimeType) {
    // 1. SATPAM: Validasi sesi dan peran
    const userSession = validateSession(token);
    if (userSession.role !== 'admin') {
        throw new Error("Akses ditolak: Hanya Admin yang dapat mengubah logo resmi.");
    }

    // 2. 🛡️ SERVER-SIDE SIZE VALIDATION (Anti-DoS)
    // Hitung ukuran asli file dari panjang string Base64 (~75% dari panjang string)
    const cleanBase64 = base64Data.split(',')[1];
    const approxSizeInBytes = cleanBase64.length * 0.75;
    const maxSizeBytes = 1.5 * 1024 * 1024; // Toleransi 1.5MB di level server

    if (approxSizeInBytes > maxSizeBytes) {
        throw new Error("Kritis: Ukuran aset terlalu besar. Server menolak berkas di atas 1MB.");
    }

    // 3. 🛡️ STRICT MIME-TYPE WHITELISTING
    const allowedMimeTypes = ['image/jpeg', 'image/png', 'image/webp'];
    if (!allowedMimeTypes.includes(mimeType.toLowerCase())) {
        throw new Error("Kritis: Format berkas ditolak. Hanya izinkan JPG, PNG, atau WEBP.");
    }

    // 4. MENGUNCI PROSES UNGGAH AGAR TIDAK BENTROK
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(40000)) throw new Error("Sistem sibuk memproses berkas lain. Coba lagi.");

    try {
        const folder = getDriveFolder();
        const fileName = type === 'logo_daerah' ? "LOGO_DAERAH" : "LOGO_SEKOLAH";

        // Pembersihan file duplikat lama
        const existingFiles = folder.getFilesByName(fileName);
        while (existingFiles.hasNext()) {
            existingFiles.next().setTrashed(true);
        }

        // Pembuatan blob dan file baru
        const blob = Utilities.newBlob(Utilities.base64Decode(cleanBase64), mimeType, fileName);
        const file = folder.createFile(blob);

        // Set izin publik
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

        // ⚡ ARCHITECT FIX: Gunakan API Thumbnail untuk menghindari error Deprecated Cookie
        const url = `https://drive.google.com/thumbnail?id=${file.getId()}&sz=w800`;

        // 5. 🛡️ PENULISAN DATABASE YANG AMAN
        const ss = getDb();
        const sheet = ss.getSheetByName('school');
        const data = sheet.getDataRange().getValues();
        const headers = data[0];

        let payload = {};

        if (data.length <= 1) {
            // FIX: Skenario Fresh Install (Data Kosong)
            // Sistem akan membuat ID baru dan mengisi kolom logo yang bersangkutan
            payload.id = generateUUID();
            payload[type] = url;

            // Simpan baris pertama menggunakan fungsi sentral
            backendSaveData(token, 'school', payload);
        } else {
            // Skenario Normal (Update data baris pertama)
            const existingId = data[1][0]; // Ambil ID dari baris data pertama
            payload.id = existingId;
            payload[type] = url;

            // Update menggunakan fungsi sentral
            backendSaveData(token, 'school', payload);
        }

        // 6. INVALIDASI CACHE (Agar perubahan logo langsung terlihat oleh publik)
        CacheService.getScriptCache().remove('PUBLIC_CONFIG');

        return { success: true, url: url };
    } catch (e) {
        notifyDeveloper(e, `backendUploadSchoolAsset (${type})`, userSession?.username || "Unknown");
        throw new Error("Gagal mengunggah aset visual: " + e.message);
    } finally {
        lock.releaseLock(); // Wajib dilepas apa pun yang terjadi
    }
}

// Security: Hash Password (SHA-256)
function hashPassword(password) {
    if (!password) return '';
    const salt = PropertiesService.getScriptProperties().getProperty('PASSWORD_SALT');
    if (!salt) throw new Error("CRITICAL: PASSWORD_SALT tidak dikonfigurasi. Jalankan INIT_SECURE_SALT().");
    const saltedPassword = password + salt;
    const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, saltedPassword);
    let txtHash = '';
    for (let i = 0; i < rawHash.length; i++) {
        let hashVal = rawHash[i];
        if (hashVal < 0) hashVal += 256;
        if (hashVal.toString(16).length == 1) txtHash += '0';
        txtHash += hashVal.toString(16);
    }
    return txtHash;
}

function MIGRATE_PASSWORDS() {
    const ss = getDb();
    const sheet = ss.getSheetByName('users');
    const data = sheet.getDataRange().getValues();

    // Mulai dari baris ke-2 (index 1) untuk skip header
    for (let i = 1; i < data.length; i++) {
        let currentPass = data[i][2]; // Kolom C (Password)
        // Jika password belum di-hash (panjang SHA-256 itu 64 karakter)
        if (currentPass && currentPass.toString().length !== 64) {
            let newHash = hashPassword(currentPass.toString());
            sheet.getRange(i + 1, 3).setNumberFormat('@').setValue(newHash);
        }
    }
    Logger.log("Migrasi password sukses! Semua password sekarang aman.");
}

// Fix password hash after update (Emergency)
function FIX_LOGIN_HASH_EMERGENCY() {
    const ss = getDb();
    const sheet = ss.getSheetByName('users');
    const data = sheet.getDataRange().getValues();

    let adminFixed = false;
    let guruFixed = false;

    // Loop mulai dari baris ke-2 (index 1) untuk melewati header
    for (let i = 1; i < data.length; i++) {
        let username = data[i][1].toString().trim(); // Kolom B (Username)

        if (username === 'admin') {
            // Hash ulang password admin sesuai keinginan Anda
            let newHash = hashPassword('rhasiabos123');
            sheet.getRange(i + 1, 3).setNumberFormat('@').setValue(newHash);
            adminFixed = true;
        }
        else if (username === 'ragawardana') {
            // Hash ulang password guru
            let newHash = hashPassword('rahasia123');
            sheet.getRange(i + 1, 3).setNumberFormat('@').setValue(newHash);
            guruFixed = true;
        }
    }

    if (adminFixed && guruFixed) {
        Logger.log("SUKSES: Password Admin dan Guru berhasil di-hash ulang menggunakan Salt yang baru!");
    } else {
        Logger.log("PERINGATAN: Tidak semua user ditemukan. Cek kembali penulisan username.");
    }
}

/**
 * RESET PASSWORD DARURAT
 * Gunakan ini jika Anda tidak bisa login setelah menjalankan INIT_SECURE_SALT().
 * Jalankan dari editor Apps Script.
 */
function RESET_ALL_PASSWORDS_EMERGENCY() {
    const ss = getDb();
    const sheet = ss.getSheetByName('users');
    const data = sheet.getDataRange().getValues();

    // Daftar username dan password baru yang diinginkan
    const resetList = [
        { username: 'admin', newPassword: 'admin123' },
        { username: 'ragawardana', newPassword: 'rahasia123' }
    ];

    for (let i = 1; i < data.length; i++) {
        const username = data[i][1].toString().trim();
        const match = resetList.find(r => r.username === username);
        if (match) {
            const newHash = hashPassword(match.newPassword);
            sheet.getRange(i + 1, 3).setNumberFormat('@').setValue(newHash);
            Logger.log(`✅ Password untuk ${username} berhasil direset dengan salt baru.`);
        }
    }
}

/**
 * API: Simpan Rekap Semester secara Batch
 */
function backendSaveRekapBatch(token, csrfToken, payloadArray) {
  const session = validateSession(token);
  _verifyCsrf(token, csrfToken);
  if (session.role !== 'teacher' && session.role !== 'admin') throw new Error("Akses ditolak.");

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error("Server sibuk memproses data lain, silakan coba lagi.");

  try {
    const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!spreadsheetId) throw new Error("CRITICAL: SPREADSHEET_ID belum dikonfigurasi.");

    const db = _readBulk(['rekap_semester', 'teachers', 'students']);
    const rawData = db['rekap_semester'] || [];
    const headers = rawData[0] || [];
    const lockedIndex = headers.indexOf('locked');
    if (lockedIndex === -1) throw new Error("Kolom 'locked' belum ada. Jalankan MIGRATE_REKAP_LOCKED().");

    // Validasi guru (Subj-BAC + locked)
    if (session.role === 'teacher') {
      const teacherProfile = db['teachers'].find(row => row[5] === session.id);
      if (!teacherProfile) throw new Error("Profil guru tidak ditemukan.");
      const allowedSubjectIds = (teacherProfile[6] || '').toString().split(',').map(id => id.trim()).filter(id => id);
      const allowedClasses = (teacherProfile[4] || '').toString().split(',').map(c => c.trim()).filter(c => c);

      for (let item of payloadArray) {
        if (!allowedSubjectIds.includes(item.subject_id.toString())) {
          throw new Error("Anda tidak berhak mengisi nilai untuk mata pelajaran ini.");
        }
        const student = (db['students'] || []).slice(1).find(r => r[0] === item.student_id);
        if (!student || !allowedClasses.includes(student[3])) {
          throw new Error("Siswa ini bukan di kelas Anda.");
        }
        const existingRow = rawData.slice(1).find(r => r[1] === item.student_id && r[2] === item.subject_id);
        if (existingRow && existingRow[lockedIndex] === true) {
          const studentName = student ? student[2] : item.student_id;
          throw new Error(`Nilai rekap untuk siswa ${studentName} sudah terkunci. Minta Admin untuk membuka.`);
        }
      }
    }

    // Pemetaan data
    const rekapMap = {};
    rawData.forEach((row, idx) => {
      if (idx === 0) return;
      const key = `${row[1]}_${row[2]}`;
      rekapMap[key] = idx + 1;
    });

    const semesterCols = ['smt_4_1', 'smt_4_2', 'smt_5_1', 'smt_5_2', 'smt_6_1'];
    const updateRequests = [];
    const appendRows = [];

    const getColumnLetter = (colIndex) => {
      let temp, letter = '';
      while (colIndex > 0) {
        temp = (colIndex - 1) % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        colIndex = (colIndex - temp - 1) / 26;
      }
      return letter;
    };
    const maxColLetter = getColumnLetter(headers.length);

    payloadArray.forEach(item => {
      semesterCols.forEach(col => {
        if (item[col] !== undefined) item[col] = _sanitizeGradeInput(item[col]);
      });

      const key = `${item.student_id}_${item.subject_id}`;
      // Nilai 'locked' untuk guru selalu true, untuk admin sesuai payload (bisa true/false)
      const lockValue = session.role === 'teacher' ? true : (item.locked === true ? true : false);

      const rowData = headers.map(h => {
        if (h === 'id') return item.id || Utilities.getUuid();
        if (h === 'locked') return lockValue;
        return item[h] !== undefined ? item[h].toString() : '';
      });

      if (rekapMap[key]) {
        const rowIndex = rekapMap[key];
        updateRequests.push({
          range: `rekap_semester!A${rowIndex}:${maxColLetter}${rowIndex}`,
          values: [rowData]
        });
      } else {
        appendRows.push(rowData);
      }
    });

    if (updateRequests.length > 0) {
      Sheets.Spreadsheets.Values.batchUpdate({
        valueInputOption: "USER_ENTERED",
        data: updateRequests
      }, spreadsheetId);
    }

    if (appendRows.length > 0) {
      const ss = getDb();
      const sheet = ss.getSheetByName('rekap_semester');
      sheet.getRange(sheet.getLastRow() + 1, 1, appendRows.length, headers.length).setValues(appendRows);
    }

    notifyMonitoring("📜 Simpan Rekap Raport", session.username, `${payloadArray.length} data tersimpan`);

    return { success: true, message: "Batch update berhasil and aman dari Race Condition." };
  } catch (error) {
    notifyDeveloper(error, "backendSaveRekapBatch", session?.username || "Unknown");
    throw error;
  } finally {
    lock.releaseLock();
  }
}

/**
 * API: Kunci/Buka Rekap Massal (Admin Only)
 */
function backendToggleRekapLock(token, csrfToken, subjectId, classId, doLock) {
  const session = validateSession(token);
  _verifyCsrf(token, csrfToken);
  if (session.role !== 'admin') throw new Error("Hanya admin yang dapat mengunci/membuka kunci.");

  const lockService = LockService.getScriptLock();
  if (!lockService.tryLock(30000)) throw new Error("Server sibuk.");

  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('rekap_semester');
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const lockedIndex = headers.indexOf('locked');
    if (lockedIndex === -1) throw new Error("Kolom 'locked' belum ada.");

    const studentsSheet = ss.getSheetByName('students');
    const studentsData = studentsSheet.getDataRange().getValues();
    const studentIdsInClass = studentsData.slice(1)
      .filter(row => row[3] === classId)
      .map(row => row[0].toString());

    let updated = 0;
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === subjectId && studentIdsInClass.includes(data[i][1].toString())) {
        sheet.getRange(i + 1, lockedIndex + 1).setValue(doLock);
        updated++;
      }
    }
    return { success: true, message: doLock ? `${updated} nilai terkunci.` : `${updated} kunci dibuka.` };
  } finally {
    lockService.releaseLock();
  }
}



/**
 * API: Simpan Asesmen Akhir secara Batch (Optimized & Secured)
 */
function backendSaveScoresBatch(token, csrfToken, userAgent, payloadArray) {
  const session = validateSessionBound(token, userAgent);
  _verifyCsrf(token, csrfToken);
  if (session.role !== 'teacher' && session.role !== 'admin') throw new Error("Akses ditolak.");

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error("Server sibuk, coba lagi.");

  try {
    const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    const db = _readBulk(['scores', 'teachers', 'students', 'subject_methods']);
    const rawData = db['scores'] || [];
    const headers = rawData[0] || [];

    // Pastikan kolom 'locked' ada
    const lockedIndex = headers.indexOf('locked');
    if (lockedIndex === -1) throw new Error("Kolom 'locked' belum ada. Jalankan MIGRATE_SCORES_LOCKED().");

    // --- VALIDASI KHUSUS UNTUK GURU ---
    if (session.role === 'teacher') {
      const teacherProfile = (db['teachers'] || []).slice(1).find(row => row[5] === session.id);
      if (!teacherProfile) throw new Error("Profil guru tidak ditemukan.");
      const allowedSubjectIds = (teacherProfile[6] || '').toString().split(',').map(id => id.trim()).filter(id => id);
      const allowedClasses = (teacherProfile[4] || '').toString().split(',').map(c => c.trim()).filter(c => c);

      for (let item of payloadArray) {
        // 1. Tolak TKA
        if (item.method === 'TKA') {
          throw new Error("Nilai dengan metode TKA hanya dapat diisi oleh Admin.");
        }
        // 2. Tolak mapel di luar wewenang
        if (!allowedSubjectIds.includes(item.subject_id.toString())) {
          throw new Error("Anda tidak berhak mengisi nilai untuk mata pelajaran ini.");
        }
        // 3. Tolak siswa di luar kelas
        const student = (db['students'] || []).slice(1).find(r => r[0] === item.student_id);
        if (!student || !allowedClasses.includes(student[3])) {
          throw new Error("Siswa ini bukan di kelas Anda.");
        }
        // 4. Tolak jika sudah terkunci
        const existingRow = rawData.slice(1).find(r =>
          r[1] === item.student_id && r[2] === item.subject_id && r[3] === item.method
        );
        if (existingRow && existingRow[lockedIndex] === true) {
          const studentName = student ? student[2] : item.student_id;
          throw new Error(`Nilai untuk siswa ${studentName} pada metode ${item.method} sudah terkunci. Minta Admin untuk membuka.`);
        }
      }
    }

    // --- PEMETAAN DATA & EKSEKUSI ---
    const scoreMap = {};
    rawData.forEach((row, idx) => {
      if (idx === 0) return;
      const key = `${row[1]}_${row[2]}_${row[3]}`;
      scoreMap[key] = idx + 1;
    });

    function colLetter(n) {
      let s = '';
      while (n > 0) {
        s = String.fromCharCode((n - 1) % 26 + 65) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    }
    const lastCol = colLetter(headers.length);

    const updateRequests = [];
    const appendRows = [];

    payloadArray.forEach(item => {
      if (item.score !== undefined) item.score = _sanitizeGradeInput(item.score);
      const key = `${item.student_id}_${item.subject_id}_${item.method}`;
      const rowData = headers.map(h => {
        if (h === 'id') return item.id || Utilities.getUuid();
        if (h === 'locked') return session.role === 'teacher' ? true : (item.locked === true ? true : false);
        return item[h] !== undefined ? item[h].toString() : '';
      });

      if (scoreMap[key]) {
        updateRequests.push({
          range: `scores!A${scoreMap[key]}:${lastCol}${scoreMap[key]}`,
          values: [rowData]
        });
      } else {
        appendRows.push(rowData);
      }
    });

    if (updateRequests.length > 0) {
      Sheets.Spreadsheets.Values.batchUpdate({
        valueInputOption: "USER_ENTERED",
        data: updateRequests
      }, spreadsheetId);
    }
    if (appendRows.length > 0) {
      const ss = getDb();
      const sheet = ss.getSheetByName('scores');
      sheet.getRange(sheet.getLastRow() + 1, 1, appendRows.length, headers.length).setValues(appendRows);
    }

    return { success: true, message: "Batch update berhasil." };
  } finally {
    lock.releaseLock();
  }
}

function backendToggleScoreLock(token, subjectId, classId, doLock) {
  const session = validateSession(token);
  if (session.role !== 'admin') throw new Error("Hanya admin yang dapat mengunci/membuka kunci.");

  const lockService = LockService.getScriptLock();
  if (!lockService.tryLock(30000)) throw new Error("Server sibuk.");

  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('scores');
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const lockedIndex = headers.indexOf('locked');
    if (lockedIndex === -1) throw new Error("Kolom 'locked' belum ada. Jalankan MIGRATE_SCORES_LOCKED().");

    // Dapatkan ID siswa di kelas tersebut
    const studentsSheet = ss.getSheetByName('students');
    const studentsData = studentsSheet.getDataRange().getValues();
    const studentIdsInClass = studentsData.slice(1)
      .filter(row => row[3] === classId)
      .map(row => row[0].toString());

    let updated = 0;
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === subjectId && studentIdsInClass.includes(data[i][1].toString())) {
        sheet.getRange(i + 1, lockedIndex + 1).setValue(doLock);
        updated++;
      }
    }
    return { success: true, message: doLock ? `${updated} nilai terkunci.` : `${updated} kunci dibuka.` };
  } finally {
    lockService.releaseLock();
  }
}

/** @api Get Final Diploma Report (Calculated) */
function backendGetIjazahReport(token, classId) {
    const session = validateSession(token);

    // 🚀 READ IN BULK: Ambil semua data kalkulasi dalam 1x request
    const sheetsToFetch = ['rekap_semester', 'scores', 'subject_methods', 'students', 'subjects'];
    const bulkData = _readBulk(sheetsToFetch);

    // 1. Tarik Data (JSON Mapping)
    const rekapData = _convertTableToJson(bulkData['rekap_semester']);
    const scoreData = _convertTableToJson(bulkData['scores']);
    const methodData = _convertTableToJson(bulkData['subject_methods']);
    const studentData = _convertTableToJson(bulkData['students']);
    const allSubs = _convertTableToJson(bulkData['subjects']);

    const studentsInClass = studentData.filter(s => s.kelas === classId);

    // 2. ⚡ PERFORMANCE FIX: Bangun Hash Map O(1) Lookup
    const mapScores = {};   // { studentId_subjectId: totalScore }
    const mapMethods = {};  // { subjectId: methodCount }
    const mapRekap = {};    // { studentId_subjectId: rekapRowObject }

    // Pra-komputasi Target Metode
    methodData.forEach(m => {
        if (!mapMethods[m.subject_id]) mapMethods[m.subject_id] = 0;
        mapMethods[m.subject_id]++;
    });

    // Pra-komputasi Nilai Asesmen Akhir (S6.2)
    scoreData.forEach(sc => {
        const key = `${sc.student_id}_${sc.subject_id}`;
        if (!mapScores[key]) mapScores[key] = 0;
        mapScores[key] += parseFloat(sc.score || 0);
    });

    // Pra-komputasi Rekap Semester
    rekapData.forEach(r => {
        const key = `${r.student_id}_${r.subject_id}`;
        mapRekap[key] = r;
    });

    // 3. Eksekusi Kalkulasi (Super Cepat tanpa array.filter di dalam loop)
    const report = studentsInClass.map(student => {
        let totalNilaiSiswa = 0;
        const studentResults = allSubs.map(sub => {
            const key = `${student.id}_${sub.id}`;
            const rekapRow = mapRekap[key] || {};

            const methodCount = mapMethods[sub.id] || 0;
            const sumS62 = mapScores[key] || 0;
            const s62 = methodCount > 0 ? _roundSecure(sumS62 / methodCount) : 0;

            const s41 = parseFloat(rekapRow.smt_4_1 || 0);
            const s42 = parseFloat(rekapRow.smt_4_2 || 0);
            const s51 = parseFloat(rekapRow.smt_5_1 || 0);
            const s52 = parseFloat(rekapRow.smt_5_2 || 0);
            const s61 = parseFloat(rekapRow.smt_6_1 || 0);

            const mandatoryFields = [rekapRow.smt_4_1, rekapRow.smt_4_2, rekapRow.smt_5_1, rekapRow.smt_5_2, rekapRow.smt_6_1];
            const isComplete = mandatoryFields.every(f => f !== '' && f !== undefined && f !== null);

            const nIjazah = isComplete ? _roundSecure((s41 + s42 + s51 + s52 + s61 + s62) / 6) : 0;
            totalNilaiSiswa += nIjazah;

            return {
                subject_name: sub.subject_name,
                semesters: rekapRow,
                s62: s62,
                nIjazah: nIjazah,
                isComplete: isComplete
            };
        });

        return {
            student_info: student,
            results: studentResults,
            final_avg: allSubs.length > 0 ? _roundSecure(totalNilaiSiswa / allSubs.length) : 0
        };
    });

    return report;
}

// Helper Privat
function _convertTableToJson(rawData) {
    const headers = rawData[0];
    return rawData.slice(1).map(row => {
        let obj = {};
        headers.forEach((h, i) => obj[h] = row[i]);
        return obj;
    });
}

/** Safe 2-decimal rounding helper */
const _roundSecure = (num) => Math.round((num + Number.EPSILON) * 100) / 100;

// Server-side Engine: Calculate S6.2 & Diploma Grades
function _calculateIjazahLogic(studentId, subjectId, rekapRow, allScores, allMethods) {
    // 1. Ambil target metode untuk Mapel ini (Pembagi Asertif)
    const targetMethods = allMethods
        .filter(m => m.subject_id === subjectId)
        .map(m => m.method);

    if (targetMethods.length === 0) return { s62: 0, nIjazah: 0, complete: false };

    // 2. Hitung S6.2 dari tabel scores (Asesmen Akhir)
    const studentScores = allScores.filter(sc => sc.student_id === studentId && sc.subject_id === subjectId);
    const sumS62 = studentScores.reduce((acc, curr) => acc + parseFloat(curr.score || 0), 0);
    const s62 = _roundSecure(sumS62 / targetMethods.length);

    // 3. Ambil Nilai 5 Semester dari input manual
    const s41 = parseFloat(rekapRow.smt_4_1 || 0);
    const s42 = parseFloat(rekapRow.smt_4_2 || 0);
    const s51 = parseFloat(rekapRow.smt_5_1 || 0);
    const s52 = parseFloat(rekapRow.smt_5_2 || 0);
    const s61 = parseFloat(rekapRow.smt_6_1 || 0);

    // 4. Validasi Kelengkapan (Security Check)
    // Cek apakah ada field yang benar-benar kosong (bukan 0)
    const mandatoryFields = [rekapRow.smt_4_1, rekapRow.smt_4_2, rekapRow.smt_5_1, rekapRow.smt_5_2, rekapRow.smt_6_1];
    const isComplete = mandatoryFields.every(f => f !== '' && f !== undefined && f !== null);

    // 5. Kalkulasi Akhir Nilai Ijazah (Rerata 6 Semester)
    const nIjazah = isComplete ? _roundSecure((s41 + s42 + s51 + s52 + s61 + s62) / 6) : 0;

    return {
        s62: s62,
        nIjazah: nIjazah,
        isComplete: isComplete
    };
}

// Helper: Spreadsheet ID Gen & Validation (Internal Only)
// 1. Membuat Menu Rahasia di Google Sheets
function onOpen() {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('🛠️ Alat Admin')
        .addItem('⚡ Sinkronisasi ID (Siswa & Rekap)', 'processBatchPastedData')
        .addToUi();
}

// 2. Mesin Utama Pemroses Data (Tarik RAM -> Proses -> Tembak)
function processBatchPastedData() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Kunci proses agar tidak bentrok
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
        return ui.alert("⚠️ Sistem sedang memproses data lain. Coba lagi nanti.");
    }

    try {
        let stats = { siswaBaru: 0, rekapBaru: 0 };

        // --- Process Table: students ---
        const sheetStudents = ss.getSheetByName('students');
        if (sheetStudents && sheetStudents.getLastRow() > 1) {
            const range = sheetStudents.getDataRange();
            const data = range.getValues();
            const headers = data[0]; // Ambil nama kolom

            const idIdx = headers.indexOf('id');
            const nisnIdx = headers.indexOf('nisn');
            const statusIdx = headers.indexOf('status');

            if (idIdx > -1 && nisnIdx > -1) {
                let updated = false;

                for (let i = 1; i < data.length; i++) {
                    // Jika ID kosong TAPI kolom NISN ada isinya (indikasi baris baru di-paste)
                    if (!data[i][idIdx] && data[i][nisnIdx]) {
                        data[i][idIdx] = Utilities.getUuid(); // Suntik UUID

                        // Set status default ke 'belum' jika kosong
                        if (statusIdx > -1 && !data[i][statusIdx]) {
                            data[i][statusIdx] = 'belum';
                        }

                        stats.siswaBaru++;
                        updated = true;
                    }
                }
                // Tembak sekaligus semua perubahan dalam 1 API call (Super Cepat)
                if (updated) range.setValues(data);
            }
        }

        // Patch: rekap_semester (Kemendikdas Saintek)
        const sheetRekap = ss.getSheetByName('rekap_semester');
        if (sheetRekap && sheetRekap.getLastRow() > 1) {
            const range = sheetRekap.getDataRange();
            const data = range.getValues();
            const headers = data[0];

            const idIdx = headers.indexOf('id');
            const studentIdIdx = headers.indexOf('student_id');

            // Cari semua index kolom yang merupakan nilai semester
            const scoreCols = ['smt_4_1', 'smt_4_2', 'smt_5_1', 'smt_5_2', 'smt_6_1']
                .map(h => headers.indexOf(h))
                .filter(idx => idx > -1);

            if (idIdx > -1 && studentIdIdx > -1) {
                let updated = false;

                for (let i = 1; i < data.length; i++) {
                    // 1. SATPAM NILAI: Validasi 0.00 - 100.00
                    scoreCols.forEach(colIdx => {
                        let cellVal = data[i][colIdx];
                        if (cellVal !== '' && cellVal !== null) {
                            // Antisipasi guru mengetik koma (85,50) menjadi titik (85.50)
                            let rawScore = cellVal.toString().replace(',', '.');
                            let score = parseFloat(rawScore);

                            if (!isNaN(score)) {
                                if (score > 100) score = 100.00;
                                if (score < 0) score = 0.00;

                                // Simpan nilainya (dibulatkan 2 desimal di level komputasi)
                                const finalScore = Math.round((score + Number.EPSILON) * 100) / 100;

                                // Jika ada perubahan/koreksi nilai dari aslinya, tandai untuk di-update
                                if (data[i][colIdx] !== finalScore) {
                                    data[i][colIdx] = finalScore;
                                    updated = true;
                                }
                            } else {
                                // Kosongkan jika diketik sembarangan (misal: "hadir")
                                if (data[i][colIdx] !== '') {
                                    data[i][colIdx] = '';
                                    updated = true;
                                }
                            }
                        }
                    });

                    // 2. Suntik ID Baru
                    if (!data[i][idIdx] && data[i][studentIdIdx]) {
                        data[i][idIdx] = Utilities.getUuid();
                        stats.rekapBaru++;
                        updated = true;
                    }
                }

                if (updated) {
                    // Tembak kembali data ke Spreadsheet
                    range.setValues(data);
                }

                // 3. UI/UX SPREADSHEET FIX: Paksa tampilan seluruh kolom nilai menjadi 2 desimal (0.00)
                // Ini akan selalu dijalankan setiap klik "Sinkronisasi" agar rapi
                scoreCols.forEach(colIdx => {
                    // colIdx + 1 karena index array dimulai dari 0, tapi kolom Spreadsheet dimulai dari 1
                    sheetRekap.getRange(2, colIdx + 1, data.length - 1, 1).setNumberFormat("0.00");
                });
            }
        }

        // AKHIR PROSES: Berikan feedback ke user
        if (stats.siswaBaru > 0 || stats.rekapBaru > 0) {
            ui.alert(`✅ Sinkronisasi Berhasil!\n\n- Siswa Baru: ${stats.siswaBaru}\n- Rekap Baru: ${stats.rekapBaru}\n\nSistem telah otomatis menyuntikkan ID dan merapikan format nilai.`);
        } else {
            ui.alert("ℹ️ Tidak ada data baru yang perlu disinkronisasi.");
        }

    } catch (err) {
        ui.alert("❌ Terjadi kesalahan: " + err.message);
    } finally {
        lock.releaseLock();
    }
}

// One-time execution: subject_ids setup
function MIGRATE_SUBJ_BAC_SECURITY() {
    const ss = getDb();
    const sheet = ss.getSheetByName('teachers');
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    // Jika kolom subject_ids belum ada, tambahkan di ujung kanan
    if (!headers.includes('subject_ids')) {
        const newColIndex = headers.length + 1;
        sheet.getRange(1, newColIndex).setValue('subject_ids')
            .setFontWeight('bold')
            .setBackground('#E2E8F0');
        Logger.log("✅ Migrasi Berhasil: Kolom 'subject_ids' telah ditambahkan pada tabel 'teachers'.");
    } else {
        Logger.log("ℹ️ Kolom 'subject_ids' sudah ada. Tidak ada perubahan.");
    }
}

// Run once: Hardening spreadsheet data validation
function ENFORCE_SPREADSHEET_VALIDATION() {
    try {
        const ss = getDb(); // Pastikan fungsi getDb() mengembalikan object SpreadsheetApp.getActiveSpreadsheet() atau sejenisnya

        // 1. Buat Aturan Ketat: Angka 0.00 s/d 100.00, tolak input salah secara absolut
        const rule = SpreadsheetApp.newDataValidation()
            .requireNumberBetween(0, 100)
            .setAllowInvalid(false) // KUNCI UTAMA: Tolak seketika!
            .setHelpText('Integritas Data Gagal: Nilai wajib berupa angka antara 0.00 hingga 100.00.')
            .build();

        // 2. Kunci Tabel 'scores' (Asesmen Akhir)
        const scoreSheet = ss.getSheetByName('scores');
        if (scoreSheet && scoreSheet.getLastRow() > 0) {
            const maxRows = scoreSheet.getMaxRows();

            // Mencegah error jika sheet hanya terdiri dari 1 baris (hanya header saja)
            if (maxRows > 1) {
                const headers = scoreSheet.getRange(1, 1, 1, scoreSheet.getLastColumn()).getValues()[0];
                const scoreColIndex = headers.indexOf('score') + 1; // Index 1-based

                if (scoreColIndex > 0) {
                    // Terapkan ke seluruh baris di bawah header
                    const range = scoreSheet.getRange(2, scoreColIndex, maxRows - 1, 1);
                    range.setDataValidation(rule);
                    range.setNumberFormat('0.00'); // Paksa format visual 2 desimal
                    Logger.log('✅ Kunci validasi tabel scores berhasil diaktifkan.');
                } else {
                    Logger.log('⚠️ Kolom "score" tidak ditemukan di tabel scores.');
                }
            }
        } else {
            Logger.log('⚠️ Tabel "scores" tidak ditemukan atau belum ada datanya.');
        }

        // 3. Kunci Tabel 'rekap_semester' (Raport)
        const rekapSheet = ss.getSheetByName('rekap_semester');
        if (rekapSheet && rekapSheet.getLastRow() > 0) {
            const maxRows = rekapSheet.getMaxRows();

            if (maxRows > 1) {
                const headers = rekapSheet.getRange(1, 1, 1, rekapSheet.getLastColumn()).getValues()[0];
                const semesterCols = ['smt_4_1', 'smt_4_2', 'smt_5_1', 'smt_5_2', 'smt_6_1'];

                let appliedCount = 0;
                semesterCols.forEach(colName => {
                    const colIndex = headers.indexOf(colName) + 1;
                    if (colIndex > 0) {
                        const range = rekapSheet.getRange(2, colIndex, maxRows - 1, 1);
                        range.setDataValidation(rule);
                        range.setNumberFormat('0.00');
                        appliedCount++;
                    } else {
                        Logger.log(`⚠️ Kolom "${colName}" tidak ditemukan.`);
                    }
                });

                if (appliedCount > 0) {
                    Logger.log(`✅ Kunci validasi tabel rekap_semester berhasil diaktifkan pada ${appliedCount} kolom.`);
                }
            }
        } else {
            Logger.log('⚠️ Tabel "rekap_semester" tidak ditemukan atau belum ada datanya.');
        }

    } catch (error) {
        // Menangkap error jika fungsi getDb() gagal atau terjadi masalah lain
        Logger.log('❌ Terjadi kesalahan pada script: ' + error.message);
    }
}

/**
 * 📡 TELEMETRY SYSTEM: Real-Time Error Reporting (Null-Safe Version)
 */
/**
 * API: Log Error dari Frontend (Klien)
 */
function backendLogClientError(token, message, stack, context) {
  try {
    const session = validateSession(token);
    notifyDeveloper(new Error(message), `Client: ${context}`, session.username);
  } catch (e) {
    // gagal log, abaikan agar tidak loop
  }
}

function notifyDeveloper(errorObj, contextInfo = "Sistem Global", userIdentifier = "Anonim") {
    try {
        const webhookUrl = PropertiesService.getScriptProperties().getProperty('WEBHOOK_ERROR');
        if (!webhookUrl) return; // Jika belum diset, abaikan secara senyap

        // 🛡️ ARCHITECT FIX: Proteksi Null-Safety (Mencegah crash jika errorObj kosong)
        const safeError = errorObj || {}; 
        const errorMessage = safeError.message || String(errorObj || "Unknown/Undefined Error Caught");
        let stackTrace = safeError.stack || "Tidak ada stack trace yang tersedia";
        
        // Batasi panjang stack trace agar tidak melanggar limit karakter Discord
        if (stackTrace.length > 200) stackTrace = stackTrace.substring(0, 200) + '...';

        // Pastikan parameter lain juga aman dari tipe data yang salah
        const safeContext = String(contextInfo || "Unknown Context");
        const safeUser = String(userIdentifier || "Anonim");

        // Format Payload untuk Discord
        const payload = {
            content: "🚨 **CRITICAL SYSTEM ALERT** 🚨",
            embeds: [{
                title: `💥 Exception Caught in: ${safeContext}`,
                color: 16711680, // Hex warna merah untuk alert
                fields: [
                    { name: "👤 User Context", value: safeUser, inline: true },
                    { name: "⏰ Timestamp", value: new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' }), inline: true },
                    { name: "📝 Error Message", value: `\`\`\`${errorMessage}\`\`\``, inline: false },
                    { name: "🔍 Stack Trace", value: `\`\`\`javascript\n${stackTrace}\n\`\`\``, inline: false }
                ],
                footer: { text: "Sistem Pengumuman Kelulusan Auto-Logger" }
            }]
        };

        // Eksekusi asinkron dengan pelindung HTTP Exception
        UrlFetchApp.fetch(webhookUrl, {
            method: "post",
            contentType: "application/json",
            payload: JSON.stringify(payload),
            muteHttpExceptions: true
        });

    } catch (e) {
        // 🛡️ ARCHITECT FIX: Proteksi ganda pada blok tangkapan logger
        const fallbackMsg = (e && e.message) ? e.message : String(e);
        Logger.log("FATAL: GAGAL MENGIRIM WEBHOOK: " + fallbackMsg);
    }
}

/**
 * 📡 MONITORING SYSTEM: Audit Trail (Activity Logging)
 */
function notifyMonitoring(action, username, details = "") {
  try {
    const webhookUrl = PropertiesService.getScriptProperties().getProperty('WEBHOOK_MONITORING');
    if (!webhookUrl) return;

    // Tentukan warna embed berdasarkan aksi
    let color = 3447003; // biru default
    if (action.includes("Login")) color = 3066993; // hijau
    else if (action.includes("Simpan") || action.includes("Ubah")) color = 15844367; // emas
    else if (action.includes("Hapus")) color = 15158332; // merah
    else if (action.includes("Upload")) color = 10181046; // ungu

    const payload = {
      embeds: [{
        title: `📌 ${action}`,
        color: color,
        fields: [
          { name: "👤 User", value: username || "Anonim", inline: true },
          { name: "⏰ Waktu", value: new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' }), inline: true },
          { name: "📝 Detail", value: details || "-", inline: false }
        ],
        footer: { text: "Sistem Pengumuman Kelulusan - Audit Trail" }
      }]
    };

    UrlFetchApp.fetch(webhookUrl, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch (e) {
    // gagal kirim monitoring, jangan ganggu alur utama
    Logger.log("Gagal kirim monitoring: " + e.message);
  }
}

function TRIGGER_WEBHOOK_AUTH() {
    // Fungsi ini hanya untuk memancing jendela perizinan Google
    UrlFetchApp.fetch("https://google.com", { muteHttpExceptions: true });
    Logger.log("Otorisasi External Request Berhasil!");
}

/**
 * Fungsi pembantu untuk memicu jendela otorisasi Google.
 * Jalankan fungsi ini sekali secara manual dari editor skrip.
 */
function authorize() {
    // Melakukan permintaan HTTP ringan untuk memancing izin 'External Request'
    const response = UrlFetchApp.fetch("https://google.com", { muteHttpExceptions: true });
    Logger.log("Status Otorisasi: " + response.getResponseCode());
    Logger.log("Otorisasi UrlFetchApp berhasil diaktifkan.");
}
function testWebhook() {
  const url = PropertiesService.getScriptProperties().getProperty('WEBHOOK_ERROR');
  if (!url) { Logger.log("ERROR: WEBHOOK_ERROR tidak ditemukan."); return; }

  const payload = { content: "🚨 Test dari Apps Script" };
  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  Logger.log("Response code: " + code);
  if (code === 429) {
    const headers = response.getHeaders();
    Logger.log("Retry-After: " + (headers['Retry-After'] || 'tidak diketahui'));
  } else {
    Logger.log("Response body: " + response.getContentText());
  }
}

/** 8. MAINTENANCE UTILITIES (RUN MANUALLY IF NEEDED) */

/**
 * Membersihkan cache konfigurasi publik secara manual.
 * Jalankan ini jika perubahan Nama Sekolah atau Identitas tidak muncul di publik.
 */
function clearPublicCache() {
    CacheService.getScriptCache().remove('PUBLIC_CONFIG');
    Logger.log("✅ Cache PUBLIC_CONFIG berhasil dihapus.");
}

/**
 * Membersihkan cache jadwal pengumuman secara manual.
 * Jalankan ini jika countdown masih muncul padahal jadwal sudah dikosongkan.
 */
function clearScheduleCache() {
    CacheService.getScriptCache().remove('SCHEDULE_TARGET_TIME');
    CacheService.getScriptCache().remove('PUBLIC_CONFIG');
    Logger.log("✅ Cache jadwal dan konfigurasi berhasil dibersihkan.");
}

/**
 * Migrasi Kolom Locked untuk Rekap Semester.
 * Jalankan fungsi ini sekali dari editor Apps Script.
 */
function MIGRATE_REKAP_LOCKED() {
  const ss = getDb();
  const sheet = ss.getSheetByName('rekap_semester');
  if (!sheet) throw new Error("Sheet 'rekap_semester' tidak ditemukan.");
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (!headers.includes('locked')) {
    const newColIndex = headers.length + 1;
    sheet.getRange(1, newColIndex).setValue('locked')
      .setFontWeight('bold').setBackground('#E2E8F0');
    Logger.log("✅ Kolom 'locked' ditambahkan di rekap_semester.");
  } else {
    Logger.log("ℹ️ Kolom 'locked' sudah ada.");
  }
}