import express from 'express';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import multer from 'multer';
import {
  BACKUP_DIR,
  DATA_DIR,
  availableYears,
  createYearDatabase,
  fmtDate,
  fmtDateOnly,
  fmtNum,
  fmtQty,
  getActiveDbYear,
  getDateFormatPattern,
  getMaterialJenisList,
  getSearchYears,
  gudangDb,
  gudangRangeTahun,
  gudangTahunDb,
  konfigurasiGet,
  konfigurasiSet,
  listExistingDbYears,
  logAktivitas,
  normalizeDateFormatInput,
  parseFlexibleDateToIso,
  resolveTahun,
  setActiveDbYear,
  usersDb,
} from '../db.ts';
import {
  hashPassword,
  popFlash,
  requireGudangAdmin,
  setFlash,
  verifyPhpBcrypt,
  type AppUser,
} from '../auth.ts';
import { buildGudangNav, getDashboardAnalytics, getMasterLookups } from '../gudangData.ts';
import {
  DOSIS_KODE_AKTIVITAS_TABLE,
  dosisToKodeAktivitas,
  generateRencanaBloks,
  parseTahunTanamRules,
} from '../rencanaHelper.ts';
import {
  buildStyledWorkbookBuffer,
  parseExcelUpload,
  parseMultiMaterialItems,
  parseNumericCell,
} from '../excelHelper.ts';

export const gudangAdminRouter = express.Router();
gudangAdminRouter.use(requireGudangAdmin);

const uploadExcel = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024 },
});

function getCommonLocals(req: express.Request, res: express.Response, activeGroup: string) {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.query.tahun || req.body?.tahun || req.session.tahun);
  req.session.tahun = tahun;
  return {
    user,
    tahun,
    activeDbYear: getActiveDbYear(),
    searchRange: gudangRangeTahun(),
    years: availableYears(),
    nav: buildGudangNav(user, req.originalUrl, activeGroup),
    flashSuccess: popFlash(req, 'success'),
    flashError: popFlash(req, 'error'),
    fmtNum,
    fmtQty,
    fmtDate,
    fmtDateOnly,
    dateFormatPattern: getDateFormatPattern(),
    today: new Date().toISOString().slice(0, 10),
  };
}

function sendXlsx(res: express.Response, filename: string, buf: Buffer) {
  const safeName = filename.replace(/[^a-zA-Z0-9._-]+/g, '_');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${safeName}"`);
  res.send(buf);
}

// ============================================================================
// 1. Dashboard Ringkasan
// ============================================================================
gudangAdminRouter.get(['/', '/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'dashboard');
  const from = typeof req.query.from === 'string' ? req.query.from : undefined;
  const to = typeof req.query.to === 'string' ? req.query.to : undefined;
  if (from && /^\d{4}-\d{2}-\d{2}$/.test(from)) {
    konfigurasiSet('gudang_dashboard_from', from, common.user.id);
  }
  if (to && /^\d{4}-\d{2}-\d{2}$/.test(to)) {
    konfigurasiSet('gudang_dashboard_to', to, common.user.id);
  }
  const data = getDashboardAnalytics({ tahun: common.tahun, from, to });
  res.render('gudang/admin/dashboard', { ...common, data });
});

gudangAdminRouter.post('/presentasi-plans', (req, res) => {
  const user = res.locals.user as AppUser;
  const raw = req.body.plans;
  const ids = (Array.isArray(raw) ? raw : raw ? [raw] : [])
    .map(Number)
    .filter((n) => Number.isInteger(n) && n > 0);
  konfigurasiSet('gudang_dashboard_presentasi_plans', JSON.stringify(ids), user.id);
  setFlash(req, 'success', 'Pilihan presentasi rencana kerja untuk dashboard publik berhasil disimpan.');
  res.redirect('/gudang/admin/');
});

gudangAdminRouter.post('/account', (req, res) => {
  const user = res.locals.user as AppUser;
  const newUsername = String(req.body.username || '').trim();
  const currentPassword = String(req.body.current_password || '');
  const newPassword = String(req.body.new_password || '');
  const confirmPassword = String(req.body.confirm_password || '');

  if (!newUsername || newUsername.length < 3) {
    setFlash(req, 'error', 'Username minimal 3 karakter.');
    return res.redirect('/gudang/admin/');
  }

  const row = usersDb().prepare('SELECT id, username, password_hash FROM users WHERE id = ?').get(user.id) as any;
  if (!row || !verifyPhpBcrypt(currentPassword, String(row.password_hash))) {
    setFlash(req, 'error', 'Password saat ini salah.');
    return res.redirect('/gudang/admin/');
  }

  if (newPassword && newPassword.length < 4) {
    setFlash(req, 'error', 'Password baru minimal 4 karakter.');
    return res.redirect('/gudang/admin/');
  }
  if (newPassword && newPassword !== confirmPassword) {
    setFlash(req, 'error', 'Konfirmasi password baru tidak cocok.');
    return res.redirect('/gudang/admin/');
  }

  try {
    if (newPassword) {
      usersDb()
        .prepare('UPDATE users SET username = ?, password_hash = ? WHERE id = ?')
        .run(newUsername, hashPassword(newPassword), user.id);
    } else {
      usersDb().prepare('UPDATE users SET username = ? WHERE id = ?').run(newUsername, user.id);
    }
    logAktivitas(
      resolveTahun(req.session.tahun),
      { id: user.id, username: newUsername },
      'update',
      'admin_account',
      newUsername,
      newPassword ? 'Ubah username & password admin' : 'Ubah username admin',
      req.ip || null
    );
    setFlash(req, 'success', 'Akun admin berhasil diperbarui.');
  } catch (err: any) {
    setFlash(req, 'error', `Gagal memperbarui akun: ${err.message}`);
  }
  res.redirect('/gudang/admin/');
});

// ============================================================================
// 2. Master Blok (Tanpa tambah BArea & SLOC · Lengkap Excel Export/Import Template)
// ============================================================================
gudangAdminRouter.get(['/master/blok', '/master/blok/', '/master/blok/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'master');
  const { bareas, slocs, bareaMap, slocMap } = getMasterLookups();
  const gdb = gudangDb();
  const q = String(req.query.q || '').trim();
  const bareaId = String(req.query.barea_id || '').trim();
  const slocId = String(req.query.sloc_id || '').trim();
  const tahunTanam = String(req.query.tahun_tanam || '').trim();

  const tahunTanamList = (
    gdb
      .prepare('SELECT DISTINCT tahun_tanam FROM blok WHERE COALESCE(is_active,1)=1 AND tahun_tanam IS NOT NULL ORDER BY tahun_tanam')
      .all() as Array<{ tahun_tanam: number }>
  ).map((r) => r.tahun_tanam);

  const where: string[] = ['COALESCE(is_active,1)=1'];
  const args: any[] = [];
  if (q) {
    where.push("(blok LIKE ? OR COALESCE(wbs_plant,'') LIKE ? OR COALESCE(plant,'') LIKE ? OR COALESCE(keterangan,'') LIKE ?)");
    args.push(`%${q}%`, `%${q}%`, `%${q}%`, `%${q}%`);
  }
  if (bareaId && /^\d+$/.test(bareaId)) {
    where.push('barea_id = ?');
    args.push(Number(bareaId));
  }
  if (slocId && /^\d+$/.test(slocId)) {
    where.push('sloc_id = ?');
    args.push(Number(slocId));
  }
  if (tahunTanam && /^\d{4}$/.test(tahunTanam)) {
    where.push('tahun_tanam = ?');
    args.push(Number(tahunTanam));
  }

  const whereSql = where.join(' AND ');
  const totalCount = Number((gdb.prepare(`SELECT COUNT(*) AS c FROM blok WHERE ${whereSql}`).get(...args) as any)?.c ?? 0);
  const rawRows = gdb
    .prepare(`SELECT * FROM blok WHERE ${whereSql} ORDER BY blok COLLATE NOCASE LIMIT 400`)
    .all(...args) as any[];

  const rows = rawRows.map((r) => {
    const b = bareaMap.get(Number(r.barea_id));
    const s = slocMap.get(Number(r.sloc_id));
    return { ...r, barea_nama: b ? `${b.kode} — ${b.nama}` : '-', sloc_kode: s ? s.kode : '-' };
  });

  res.render('gudang/admin/blok', {
    ...common,
    rows,
    totalCount,
    bareas,
    slocs,
    tahunTanamList,
    q,
    bareaId,
    slocId,
    tahunTanam,
  });
});

gudangAdminRouter.get(['/master/blok/export.xlsx', '/master/blok/export.csv'], async (_req, res) => {
  const { bareaMap, slocMap } = getMasterLookups();
  const rows = gudangDb().prepare('SELECT * FROM blok WHERE COALESCE(is_active,1)=1 ORDER BY blok COLLATE NOCASE').all() as any[];

  const dataRows = rows.map((r) => {
    const b = bareaMap.get(Number(r.barea_id));
    const s = slocMap.get(Number(r.sloc_id));
    return {
      blok: r.blok ?? '',
      barea: b ? b.kode : '',
      sloc: s ? s.kode : '',
      hektar: r.hektar !== null && r.hektar !== undefined ? Number(r.hektar) : '',
      populasi_statement: r.populasi_hektar_statement !== null && r.populasi_hektar_statement !== undefined ? Number(r.populasi_hektar_statement) : '',
      populasi_dabeo: r.populasi_dabeo !== null && r.populasi_dabeo !== undefined ? Number(r.populasi_dabeo) : '',
      tahun_tanam: r.tahun_tanam !== null && r.tahun_tanam !== undefined ? Number(r.tahun_tanam) : '',
      plant: r.plant ?? '',
      wbs_plant: r.wbs_plant ?? '',
      gl_acc: r.gl_acc ?? '',
      keterangan: r.keterangan ?? '',
    };
  });

  const buf = await buildStyledWorkbookBuffer({
    sheetName: 'Master Blok',
    title: 'DATA MASTER BLOK — WEBGUDANG',
    columns: [
      { header: 'Blok', key: 'blok', width: 14 },
      { header: 'BArea', key: 'barea', width: 14 },
      { header: 'SLOC', key: 'sloc', width: 12 },
      { header: 'Hektar', key: 'hektar', width: 12, numFmt: '#,##0.00', align: 'right' },
      { header: 'Populasi_Statement', key: 'populasi_statement', width: 18, numFmt: '#,##0', align: 'right' },
      { header: 'Populasi_Dabeo', key: 'populasi_dabeo', width: 16, numFmt: '#,##0', align: 'right' },
      { header: 'Tahun_Tanam', key: 'tahun_tanam', width: 14, align: 'center' },
      { header: 'Plant', key: 'plant', width: 14 },
      { header: 'WBS_Plant', key: 'wbs_plant', width: 22 },
      { header: 'GL_Acc', key: 'gl_acc', width: 12 },
      { header: 'Keterangan', key: 'keterangan', width: 24 },
    ],
    rows: dataRows,
  });

  sendXlsx(res, 'master-blok-template.xlsx', buf);
});

gudangAdminRouter.post('/master/blok/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) terlebih dahulu.');
    return res.redirect('/gudang/admin/master/blok/');
  }

  try {
    const { rows } = await parseExcelUpload(req.file.buffer, [
      'blok', 'barea', 'sloc', 'hektar', 'populasi_statement', 'populasi_dabeo', 'tahun_tanam', 'plant', 'wbs_plant', 'gl_acc', 'keterangan',
    ]);
    if (rows.length === 0) {
      setFlash(req, 'error', 'File Excel kosong atau format kolom tidak dikenali.');
      return res.redirect('/gudang/admin/master/blok/');
    }

    const gdb = gudangDb();
    const { bareas, slocs } = getMasterLookups();
    const bareaByCode = new Map<string, number>();
    for (const b of bareas) {
      bareaByCode.set(b.kode.toUpperCase(), Number(b.id));
      bareaByCode.set(b.nama.toUpperCase(), Number(b.id));
    }
    const slocByCode = new Map<string, number>();
    for (const s of slocs) {
      slocByCode.set(s.kode.toUpperCase(), Number(s.id));
    }

    const findStmt = gdb.prepare('SELECT id FROM blok WHERE UPPER(blok) = UPPER(?) LIMIT 1');
    const insStmt = gdb.prepare(
      `INSERT INTO blok (blok, barea_id, sloc_id, hektar, populasi_hektar_statement, populasi_dabeo, tahun_tanam, plant, wbs_plant, gl_acc, keterangan, is_active, created_by)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)`
    );
    const updStmt = gdb.prepare(
      `UPDATE blok
       SET barea_id=?, sloc_id=?, hektar=?, populasi_hektar_statement=?, populasi_dabeo=?, tahun_tanam=?, plant=?, wbs_plant=?, gl_acc=?, keterangan=?, is_active=1, updated_at=datetime('now'), updated_by=?
       WHERE id=?`
    );

    let inserted = 0;
    let updated = 0;
    for (const row of rows) {
      const blokKode = String(row.blok ?? '').trim();
      if (!blokKode) continue;

      const bareaRaw = String(row.barea ?? '').trim().split(/\s*[—-]\s*/)[0].trim().toUpperCase();
      const slocRaw = String(row.sloc ?? '').trim().toUpperCase();
      const bareaId = bareaRaw ? bareaByCode.get(bareaRaw) ?? null : null;
      const slocId = slocRaw ? slocByCode.get(slocRaw) ?? null : null;
      const hektar = parseNumericCell(row.hektar);
      const popStmt = parseNumericCell(row.populasi_statement ?? row.pop_statement);
      const popDabeo = parseNumericCell(row.populasi_dabeo ?? row.pop_dabeo);
      const tt = parseNumericCell(row.tahun_tanam ?? row.thn_tanam);
      const plant = String(row.plant ?? '').trim() || null;
      const wbsPlant = String(row.wbs_plant ?? '').trim() || null;
      const glAcc = String(row.gl_acc ?? '').trim() || null;
      const keterangan = String(row.keterangan ?? '').trim() || null;

      const existing = findStmt.get(blokKode) as { id: number } | undefined;
      if (existing?.id) {
        updStmt.run(bareaId, slocId, hektar, popStmt, popDabeo, tt, plant, wbsPlant, glAcc, keterangan, user.id, existing.id);
        updated++;
      } else {
        insStmt.run(blokKode, bareaId, slocId, hektar, popStmt, popDabeo, tt, plant, wbsPlant, glAcc, keterangan, user.id);
        inserted++;
      }
    }

    logAktivitas(resolveTahun(req.session.tahun), user, 'import', 'master_blok', `${inserted + updated} blok`, `Import Excel Blok: ${inserted} baru, ${updated} diperbarui`, req.ip || null);
    setFlash(req, 'success', `Import Master Blok selesai: ${inserted} blok baru ditambahkan, ${updated} blok diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel Blok: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/blok/');
});

gudangAdminRouter.post('/master/blok/create.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const blok = String(req.body.blok || '').trim();
  if (!blok) {
    setFlash(req, 'error', 'Kode blok wajib diisi.');
    return res.redirect('/gudang/admin/master/blok/');
  }
  try {
    gudangDb()
      .prepare(
        `INSERT INTO blok (blok, barea_id, sloc_id, hektar, populasi_hektar_statement, populasi_dabeo, tahun_tanam, plant, wbs_plant, gl_acc, keterangan, created_by)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
      )
      .run(
        blok,
        req.body.barea_id ? Number(req.body.barea_id) : null,
        req.body.sloc_id ? Number(req.body.sloc_id) : null,
        req.body.hektar !== '' && req.body.hektar !== undefined ? Number(req.body.hektar) : null,
        req.body.populasi_hektar_statement !== '' && req.body.populasi_hektar_statement !== undefined ? Number(req.body.populasi_hektar_statement) : null,
        req.body.populasi_dabeo !== '' && req.body.populasi_dabeo !== undefined ? Number(req.body.populasi_dabeo) : null,
        req.body.tahun_tanam ? Number(req.body.tahun_tanam) : null,
        String(req.body.plant || '').trim() || null,
        String(req.body.wbs_plant || '').trim() || null,
        String(req.body.gl_acc || '').trim() || null,
        String(req.body.keterangan || '').trim() || null,
        user.id
      );
    logAktivitas(resolveTahun(req.session.tahun), user, 'create', 'master_blok', blok, 'Tambah blok baru', req.ip || null);
    setFlash(req, 'success', `Blok ${blok} berhasil ditambahkan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menambah blok: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/blok/');
});

gudangAdminRouter.post('/master/blok/update.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const id = Number(req.body.id || 0);
  const blok = String(req.body.blok || '').trim();
  if (!(id > 0) || !blok) {
    setFlash(req, 'error', 'Data blok tidak valid.');
    return res.redirect('/gudang/admin/master/blok/');
  }
  try {
    gudangDb()
      .prepare(
        `UPDATE blok
         SET blok=?, barea_id=?, sloc_id=?, hektar=?, populasi_hektar_statement=?, populasi_dabeo=?, tahun_tanam=?, plant=?, wbs_plant=?, gl_acc=?, keterangan=?, updated_at=datetime('now'), updated_by=?
         WHERE id=?`
      )
      .run(
        blok,
        req.body.barea_id ? Number(req.body.barea_id) : null,
        req.body.sloc_id ? Number(req.body.sloc_id) : null,
        req.body.hektar !== '' && req.body.hektar !== undefined ? Number(req.body.hektar) : null,
        req.body.populasi_hektar_statement !== '' && req.body.populasi_hektar_statement !== undefined ? Number(req.body.populasi_hektar_statement) : null,
        req.body.populasi_dabeo !== '' && req.body.populasi_dabeo !== undefined ? Number(req.body.populasi_dabeo) : null,
        req.body.tahun_tanam ? Number(req.body.tahun_tanam) : null,
        String(req.body.plant || '').trim() || null,
        String(req.body.wbs_plant || '').trim() || null,
        String(req.body.gl_acc || '').trim() || null,
        String(req.body.keterangan || '').trim() || null,
        user.id,
        id
      );
    logAktivitas(resolveTahun(req.session.tahun), user, 'update', 'master_blok', blok, `Perbarui blok #${id}`, req.ip || null);
    setFlash(req, 'success', `Blok ${blok} berhasil diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal memperbarui blok: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/blok/');
});

gudangAdminRouter.post('/master/blok/delete.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const id = Number(req.body.id);
  if (id > 0) {
    gudangDb().prepare('UPDATE blok SET is_active = 0 WHERE id = ?').run(id);
    logAktivitas(resolveTahun(req.session.tahun), user, 'delete', 'master_blok', String(id), 'Nonaktifkan blok', req.ip || null);
    setFlash(req, 'success', 'Blok berhasil dihapus.');
  }
  res.redirect('/gudang/admin/master/blok/');
});

// ============================================================================
// 3. Master Material (Tanpa Supplier · Ganti dengan Kelola Jenis + Dropdown + Excel)
// ============================================================================
gudangAdminRouter.get(['/master/material', '/master/material/', '/master/material/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'master');
  const gdb = gudangDb();
  const q = String(req.query.q || '').trim();
  const jenis = String(req.query.jenis || '').trim();

  const satuans = gdb.prepare('SELECT id, nama, singkatan FROM satuan WHERE COALESCE(is_active,1)=1 ORDER BY nama').all();
  const jenisRecords = getMaterialJenisList();

  const where: string[] = ['COALESCE(m.is_active,1)=1'];
  const args: any[] = [];
  if (q) {
    where.push("(m.kode LIKE ? OR m.nama LIKE ? OR COALESCE(m.keterangan,'') LIKE ?)");
    args.push(`%${q}%`, `%${q}%`, `%${q}%`);
  }
  if (jenis) {
    where.push('UPPER(m.jenis) = UPPER(?)');
    args.push(jenis);
  }

  const rows = gdb
    .prepare(
      `SELECT m.*, COALESCE(s.singkatan, '') AS satuan_singkatan
       FROM material m
       LEFT JOIN satuan s ON s.id = m.satuan_id
       WHERE ${where.join(' AND ')}
       ORDER BY m.kode COLLATE NOCASE`
    )
    .all(...args);

  res.render('gudang/admin/material', {
    ...common,
    rows,
    satuans,
    jenisRecords,
    q,
    jenis,
  });
});

gudangAdminRouter.get(['/master/material/export.xlsx', '/master/material/export.csv'], async (_req, res) => {
  const rows = gudangDb()
    .prepare(
      `SELECT m.kode, m.nama, m.jenis, COALESCE(s.singkatan,'') AS satuan, m.keterangan
       FROM material m LEFT JOIN satuan s ON s.id = m.satuan_id
       WHERE COALESCE(m.is_active,1)=1 ORDER BY m.kode COLLATE NOCASE`
    )
    .all() as any[];

  const buf = await buildStyledWorkbookBuffer({
    sheetName: 'Master Material',
    title: 'DATA MASTER MATERIAL — WEBGUDANG',
    columns: [
      { header: 'Kode', key: 'kode', width: 18 },
      { header: 'Nama_Material', key: 'nama', width: 32 },
      { header: 'Jenis', key: 'jenis', width: 18 },
      { header: 'Satuan', key: 'satuan', width: 12, align: 'center' },
      { header: 'Keterangan', key: 'keterangan', width: 30 },
    ],
    rows: rows.map((r) => ({
      kode: r.kode ?? '',
      nama: r.nama ?? '',
      jenis: r.jenis ?? '',
      satuan: r.satuan ?? '',
      keterangan: r.keterangan ?? '',
    })),
  });
  sendXlsx(res, 'master-material-template.xlsx', buf);
});

gudangAdminRouter.post('/master/material/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) terlebih dahulu.');
    return res.redirect('/gudang/admin/master/material/');
  }
  try {
    const { rows } = await parseExcelUpload(req.file.buffer, ['kode', 'nama_material', 'nama', 'jenis', 'satuan', 'keterangan']);
    if (rows.length === 0) {
      setFlash(req, 'error', 'File Excel kosong atau format kolom tidak sesuai.');
      return res.redirect('/gudang/admin/master/material/');
    }

    const gdb = gudangDb();
    const satuans = gdb.prepare('SELECT id, nama, singkatan FROM satuan WHERE COALESCE(is_active,1)=1').all() as Array<{ id: number; nama: string; singkatan: string }>;
    const satuanLookup = new Map<string, number>();
    for (const s of satuans) {
      satuanLookup.set(s.singkatan.toUpperCase(), Number(s.id));
      satuanLookup.set(s.nama.toUpperCase(), Number(s.id));
    }

    const insJenis = gdb.prepare('INSERT OR IGNORE INTO material_jenis (nama, is_active) VALUES (?, 1)');
    const findMat = gdb.prepare('SELECT id FROM material WHERE UPPER(kode) = UPPER(?) LIMIT 1');
    const insMat = gdb.prepare(
      'INSERT INTO material (kode, nama, jenis, satuan_id, keterangan, is_active, created_by) VALUES (?, ?, ?, ?, ?, 1, ?)'
    );
    const updMat = gdb.prepare(
      "UPDATE material SET nama=?, jenis=?, satuan_id=?, keterangan=?, is_active=1, updated_at=datetime('now'), updated_by=? WHERE id=?"
    );

    let inserted = 0;
    let updated = 0;
    for (const row of rows) {
      const kode = String(row.kode ?? '').trim();
      const nama = String(row.nama_material ?? row.nama ?? '').trim();
      if (!kode || !nama) continue;
      const jenisVal = String(row.jenis ?? '').trim() || null;
      if (jenisVal) insJenis.run(jenisVal);
      const satRaw = String(row.satuan ?? '').trim().toUpperCase();
      const satuanId = satRaw ? satuanLookup.get(satRaw) ?? null : null;
      const ket = String(row.keterangan ?? '').trim() || null;

      const exist = findMat.get(kode) as { id: number } | undefined;
      if (exist?.id) {
        updMat.run(nama, jenisVal, satuanId, ket, user.id, exist.id);
        updated++;
      } else {
        insMat.run(kode, nama, jenisVal, satuanId, ket, user.id);
        inserted++;
      }
    }

    logAktivitas(resolveTahun(req.session.tahun), user, 'import', 'master_material', `${inserted + updated} material`, `Import Excel: ${inserted} baru, ${updated} diperbarui`, req.ip || null);
    setFlash(req, 'success', `Import Master Material selesai: ${inserted} baru, ${updated} diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel Material: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/create.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const kode = String(req.body.kode || '').trim();
  const nama = String(req.body.nama || '').trim();
  if (!kode || !nama) {
    setFlash(req, 'error', 'Kode dan nama material wajib diisi.');
    return res.redirect('/gudang/admin/master/material/');
  }
  try {
    const jenisVal = String(req.body.jenis || '').trim() || null;
    gudangDb()
      .prepare('INSERT INTO material (kode, nama, jenis, satuan_id, keterangan, created_by) VALUES (?, ?, ?, ?, ?, ?)')
      .run(
        kode,
        nama,
        jenisVal,
        req.body.satuan_id ? Number(req.body.satuan_id) : null,
        String(req.body.keterangan || '').trim() || null,
        user.id
      );
    logAktivitas(resolveTahun(req.session.tahun), user, 'create', 'master_material', kode, nama, req.ip || null);
    setFlash(req, 'success', `Material ${nama} berhasil ditambahkan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menambah material: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/update.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const id = Number(req.body.id || 0);
  const kode = String(req.body.kode || '').trim();
  const nama = String(req.body.nama || '').trim();
  if (!(id > 0) || !kode || !nama) {
    setFlash(req, 'error', 'Data material tidak valid.');
    return res.redirect('/gudang/admin/master/material/');
  }
  try {
    gudangDb()
      .prepare(
        `UPDATE material
         SET kode=?, nama=?, jenis=?, satuan_id=?, keterangan=?, updated_at=datetime('now'), updated_by=?
         WHERE id=?`
      )
      .run(
        kode,
        nama,
        String(req.body.jenis || '').trim() || null,
        req.body.satuan_id ? Number(req.body.satuan_id) : null,
        String(req.body.keterangan || '').trim() || null,
        user.id,
        id
      );
    logAktivitas(resolveTahun(req.session.tahun), user, 'update', 'master_material', kode, `Perbarui material ${nama}`, req.ip || null);
    setFlash(req, 'success', `Material ${nama} berhasil diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal memperbarui material: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/satuan-create', (req, res) => {
  const nama = String(req.body.nama || '').trim();
  const singkatan = String(req.body.singkatan || '').trim();
  if (!nama || !singkatan) {
    setFlash(req, 'error', 'Nama dan singkatan satuan wajib diisi.');
    return res.redirect('/gudang/admin/master/material/');
  }
  try {
    gudangDb().prepare('INSERT INTO satuan (nama, singkatan) VALUES (?, ?)').run(nama, singkatan);
    setFlash(req, 'success', `Satuan ${nama} (${singkatan}) berhasil ditambahkan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menambah satuan: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/jenis-create', (req, res) => {
  const nama = String(req.body.nama || '').trim();
  if (!nama) {
    setFlash(req, 'error', 'Nama jenis material wajib diisi.');
    return res.redirect('/gudang/admin/master/material/');
  }
  try {
    gudangDb()
      .prepare(
        `INSERT INTO material_jenis (nama, is_active) VALUES (?, 1)
         ON CONFLICT(nama) DO UPDATE SET is_active = 1`
      )
      .run(nama);
    setFlash(req, 'success', `Jenis material "${nama}" berhasil didaftarkan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menambah jenis material: ${err.message}`);
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/jenis-delete', (req, res) => {
  const id = Number(req.body.id || 0);
  if (id > 0) {
    gudangDb().prepare('UPDATE material_jenis SET is_active = 0 WHERE id = ?').run(id);
    setFlash(req, 'success', 'Jenis material berhasil dihapus dari daftar pilihan.');
  }
  res.redirect('/gudang/admin/master/material/');
});

gudangAdminRouter.post('/master/material/delete.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const id = Number(req.body.id);
  if (id > 0) {
    gudangDb().prepare('UPDATE material SET is_active = 0 WHERE id = ?').run(id);
    logAktivitas(resolveTahun(req.session.tahun), user, 'delete', 'master_material', String(id), 'Nonaktifkan material', req.ip || null);
    setFlash(req, 'success', 'Material berhasil dihapus.');
  }
  res.redirect('/gudang/admin/master/material/');
});

// ============================================================================
// 4. Master Rencana Kerja (Terstruktur · RKT Populasi x Dosis / Pembagi · Auto Kode Aktivitas · Excel)
// ============================================================================
gudangAdminRouter.get(['/master/rencana_kerja', '/master/rencana_kerja/', '/master/rencana_kerja/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'master');
  const ydb = gudangTahunDb(common.tahun);
  const gdb = gudangDb();
  const { materials, bareas, slocs, materialMap, bareaMap, slocMap } = getMasterLookups();

  const tahunTanamList = (
    gdb
      .prepare('SELECT DISTINCT tahun_tanam FROM blok WHERE COALESCE(is_active,1)=1 AND tahun_tanam IS NOT NULL ORDER BY tahun_tanam')
      .all() as Array<{ tahun_tanam: number }>
  ).map((r) => r.tahun_tanam);

  const rawPlans = ydb
    .prepare(
      `SELECT rk.*,
              (SELECT COUNT(*) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1) AS blok_count,
              (SELECT COALESCE(SUM(rkt),0) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1) AS total_rkt,
              (SELECT COALESCE(SUM(tabur),0) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1) AS total_tabur
       FROM rencana_kerja rk
       WHERE COALESCE(rk.is_active,1)=1
       ORDER BY rk.id`
    )
    .all() as any[];

  const ttStmt = ydb.prepare('SELECT id, tahun_tanam, dosis, kode_aktivitas FROM rencana_kerja_tahun_tanam WHERE rencana_id = ? ORDER BY id');

  const plans = rawPlans.map((p) => {
    const m = materialMap.get(Number(p.material_id));
    const ba = p.barea_id ? bareaMap.get(Number(p.barea_id)) : null;
    const ttRules = ttStmt.all(p.id) as Array<{ id: number; tahun_tanam: number | null; dosis: number; kode_aktivitas: string | null }>;
    return {
      ...p,
      material_nama: m ? `${m.kode} — ${m.nama}` : '-',
      barea_nama: ba ? `${ba.kode} — ${ba.nama}` : 'Semua BArea',
      tt_rules: ttRules,
    };
  });

  const selectedId = Number(req.query.id || 0);
  const editId = Number(req.query.edit || 0);
  const selectedPlan = selectedId > 0 ? plans.find((p) => Number(p.id) === selectedId) || null : null;
  const editPlan = editId > 0 ? plans.find((p) => Number(p.id) === editId) || null : null;

  let selectedBloks: any[] = [];
  if (selectedPlan) {
    const rawBloks = ydb
      .prepare(
        `SELECT rkb.*,
                COALESCE((SELECT SUM(r.qty_une) FROM realisasi r WHERE r.rkb_id = rkb.id), 0) AS realisasi_qty
         FROM rencana_kerja_blok rkb
         WHERE rkb.rencana_id = ? AND COALESCE(rkb.is_active,1)=1
         ORDER BY rkb.blok_kode COLLATE NOCASE
         LIMIT 600`
      )
      .all(selectedPlan.id) as any[];
    selectedBloks = rawBloks.map((b) => {
      const ba = bareaMap.get(Number(b.barea_id));
      const sl = slocMap.get(Number(b.sloc_id));
      return {
        ...b,
        barea_nama: ba ? `${ba.kode} — ${ba.nama}` : '-',
        sloc_kode: sl ? sl.kode : '-',
      };
    });
  }

  res.render('gudang/admin/rencana_kerja', {
    ...common,
    plans,
    materials,
    bareas,
    slocs,
    tahunTanamList,
    selectedPlan,
    selectedBloks,
    editPlan,
    dosisKodeTable: DOSIS_KODE_AKTIVITAS_TABLE,
  });
});

function extractRencanaFormulaParams(body: Record<string, any>) {
  const populasiJenis = body.populasi_jenis === 'statement' ? 'statement' : 'dabeo';
  // Clean divisor support: if user enables special material divisor (`use_divisor=1` or operator='/'), set operator='/'
  let operator = ['none', 'x', '-', '+', '/'].includes(String(body.operator || ''))
    ? String(body.operator)
    : 'none';
  let operatorNilai = Number(body.operator_nilai || 0);
  if (!Number.isFinite(operatorNilai) || operatorNilai < 0) operatorNilai = 0;
  if (operator === 'none' || operatorNilai === 0) {
    operator = 'none';
    operatorNilai = 0;
  }
  const persentaseRkt = body.persentase_rkt !== '' && body.persentase_rkt !== undefined ? Number(body.persentase_rkt) : 100;
  const pembulatan = body.pembulatan !== '' && body.pembulatan !== undefined ? Number(body.pembulatan) : 50;
  const slocMode = body.sloc_mode === 'barea' ? 'barea' : 'fixed';
  const bareaId = body.barea_id ? Number(body.barea_id) : null;
  const slocFixed = slocMode === 'fixed' ? String(body.sloc_fixed || 'RM20').trim() : null;
  const ttRules = parseTahunTanamRules(body);
  const firstRule = ttRules[0];
  const defaultDosis = firstRule ? firstRule.dosis : Number(body.dosis || 0);
  const kodeAktivitas = String(body.kode_aktivitas || '').trim() || firstRule?.kode_aktivitas || dosisToKodeAktivitas(defaultDosis) || null;

  return {
    populasiJenis,
    operator,
    operatorNilai,
    persentaseRkt,
    pembulatan,
    slocMode,
    bareaId,
    slocFixed,
    kodeAktivitas,
    defaultDosis,
    ttRules,
  };
}

gudangAdminRouter.post('/master/rencana_kerja/create.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const nama = String(req.body.nama || '').trim();
  if (!nama) {
    setFlash(req, 'error', 'Nama rencana kerja wajib diisi.');
    return res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}`);
  }

  const f = extractRencanaFormulaParams(req.body);
  if (f.ttRules.length === 0) {
    setFlash(req, 'error', 'Tambahkan minimal 1 aturan dosis Tahun Tanam yang valid (> 0).');
    return res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}`);
  }

  try {
    const ydb = gudangTahunDb(tahun);
    const info = ydb
      .prepare(
        `INSERT INTO rencana_kerja
          (nama, tanggal_rencana, doc_header, kode_aktivitas, material_id, pembulatan, populasi_jenis, dosis, operator, operator_nilai, persentase_rkt, sloc_mode, barea_id, sloc_fixed, created_by)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
      )
      .run(
        nama,
        String(req.body.tanggal_rencana || `${tahun}-01-01`),
        String(req.body.doc_header || '').trim() || null,
        f.kodeAktivitas,
        req.body.material_id ? Number(req.body.material_id) : null,
        f.pembulatan,
        f.populasiJenis,
        f.defaultDosis,
        f.operator,
        f.operatorNilai,
        f.persentaseRkt,
        f.slocMode,
        f.bareaId,
        f.slocFixed,
        user.id
      );
    const rencanaId = Number(info.lastInsertRowid);

    const insTt = ydb.prepare(
      'INSERT INTO rencana_kerja_tahun_tanam (rencana_id, tahun_tanam, dosis, kode_aktivitas) VALUES (?, ?, ?, ?)'
    );
    for (const r of f.ttRules) {
      insTt.run(rencanaId, r.tahun_tanam, r.dosis, r.kode_aktivitas);
    }

    const gen = generateRencanaBloks(tahun, rencanaId);
    logAktivitas(
      tahun,
      user,
      'create',
      'rencana_kerja',
      nama,
      `Buat rencana kerja (${f.ttRules.length} aturan tahun tanam, ${gen.totalGenerated} blok)`,
      req.ip || null
    );
    setFlash(
      req,
      'success',
      `Rencana kerja ${nama} berhasil dibuat (${f.ttRules.length} aturan tahun tanam, ${gen.totalGenerated} blok otomatis dihitung).`
    );
  } catch (err: any) {
    setFlash(req, 'error', `Gagal membuat rencana kerja: ${err.message}`);
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}`);
});

gudangAdminRouter.post('/master/rencana_kerja/update.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  const nama = String(req.body.nama || '').trim();
  if (!(id > 0) || !nama) {
    setFlash(req, 'error', 'Data rencana kerja tidak valid.');
    return res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}`);
  }

  const f = extractRencanaFormulaParams(req.body);
  const shouldRegen = String(req.body.regenerate_bloks || '1') === '1';

  try {
    const ydb = gudangTahunDb(tahun);
    ydb
      .prepare(
        `UPDATE rencana_kerja
         SET nama=?, tanggal_rencana=?, doc_header=?, kode_aktivitas=?, material_id=?, pembulatan=?, populasi_jenis=?, dosis=?, operator=?, operator_nilai=?, persentase_rkt=?, sloc_mode=?, barea_id=?, sloc_fixed=?, updated_at=datetime('now'), updated_by=?
         WHERE id=?`
      )
      .run(
        nama,
        String(req.body.tanggal_rencana || `${tahun}-01-01`),
        String(req.body.doc_header || '').trim() || null,
        f.kodeAktivitas,
        req.body.material_id ? Number(req.body.material_id) : null,
        f.pembulatan,
        f.populasiJenis,
        f.defaultDosis,
        f.operator,
        f.operatorNilai,
        f.persentaseRkt,
        f.slocMode,
        f.bareaId,
        f.slocFixed,
        user.id,
        id
      );

    ydb.prepare('DELETE FROM rencana_kerja_tahun_tanam WHERE rencana_id = ?').run(id);
    const insTt = ydb.prepare(
      'INSERT INTO rencana_kerja_tahun_tanam (rencana_id, tahun_tanam, dosis, kode_aktivitas) VALUES (?, ?, ?, ?)'
    );
    for (const r of f.ttRules) {
      insTt.run(id, r.tahun_tanam, r.dosis, r.kode_aktivitas);
    }

    let extra = '';
    if (shouldRegen) {
      const gen = generateRencanaBloks(tahun, id);
      extra = ` (${gen.totalGenerated} blok dihitung ulang)`;
    }
    logAktivitas(tahun, user, 'update', 'rencana_kerja', nama, `Perbarui rencana kerja #${id}${extra}`, req.ip || null);
    setFlash(req, 'success', `Rencana kerja ${nama} berhasil diperbarui${extra}.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal memperbarui rencana kerja: ${err.message}`);
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${id}`);
});

gudangAdminRouter.post('/master/rencana_kerja/regenerate.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  if (id > 0) {
    const gen = generateRencanaBloks(tahun, id);
    logAktivitas(tahun, user, 'update', 'rencana_kerja', String(id), `Hitung ulang RKT/Tabur (${gen.totalGenerated} blok)`, req.ip || null);
    setFlash(req, 'success', `Perhitungan ulang selesai: ${gen.insertedCount} blok baru, ${gen.updatedCount} blok diperbarui.`);
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${id}`);
});

gudangAdminRouter.post('/master/rencana_kerja/blok-update.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  const rkbId = Number(req.body.rkb_id || 0);
  if (rkbId > 0) {
    gudangTahunDb(tahun)
      .prepare('UPDATE rencana_kerja_blok SET dosis=?, rkt=?, tabur=?, wbs=? WHERE id=?')
      .run(
        Number(req.body.dosis || 0),
        Number(req.body.rkt || 0),
        Number(req.body.tabur || 0),
        String(req.body.wbs || '').trim() || null,
        rkbId
      );
    logAktivitas(tahun, user, 'update', 'rencana_kerja_blok', String(rkbId), 'Edit manual RKT/Tabur/WBS blok', req.ip || null);
    setFlash(req, 'success', 'Data blok pada rencana kerja berhasil diperbarui.');
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${rencanaId}`);
});

gudangAdminRouter.post('/master/rencana_kerja/blok-delete.php', (req, res) => {
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  const rkbId = Number(req.body.rkb_id || 0);
  if (rkbId > 0) {
    gudangTahunDb(tahun).prepare('UPDATE rencana_kerja_blok SET is_active = 0 WHERE id = ?').run(rkbId);
    setFlash(req, 'success', 'Blok dikeluarkan dari rencana kerja.');
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${rencanaId}`);
});

gudangAdminRouter.get(['/master/rencana_kerja/export.xlsx', '/master/rencana_kerja/export.csv'], async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const id = Number(req.query.id || 0);
  const ydb = gudangTahunDb(tahun);
  const { bareaMap, slocMap, materialMap } = getMasterLookups();
  const plan = ydb.prepare('SELECT * FROM rencana_kerja WHERE id = ?').get(id) as any;
  if (!plan) return res.status(404).send('Rencana kerja tidak ditemukan');

  const rows = ydb
    .prepare(
      `SELECT rkb.*, COALESCE((SELECT SUM(r.qty_une) FROM realisasi r WHERE r.rkb_id = rkb.id), 0) AS realisasi_qty
       FROM rencana_kerja_blok rkb
       WHERE rkb.rencana_id = ? AND COALESCE(rkb.is_active,1)=1
       ORDER BY rkb.blok_kode COLLATE NOCASE`
    )
    .all(id) as any[];

  const buf = await buildStyledWorkbookBuffer({
    sheetName: `Rencana ${plan.nama}`,
    title: `DETAIL BLOK RENCANA KERJA: ${plan.nama} (${tahun})`,
    columns: [
      { header: 'Rencana', key: 'rencana', width: 16 },
      { header: 'Blok', key: 'blok', width: 14 },
      { header: 'BArea', key: 'barea', width: 14 },
      { header: 'SLOC', key: 'sloc', width: 12 },
      { header: 'Tahun_Tanam', key: 'tahun_tanam', width: 13, align: 'center' },
      { header: 'Hektar', key: 'hektar', width: 11, numFmt: '#,##0.00', align: 'right' },
      { header: 'Populasi', key: 'populasi', width: 12, numFmt: '#,##0', align: 'right' },
      { header: 'Dosis', key: 'dosis', width: 10, numFmt: '#,##0.###', align: 'right' },
      { header: 'RKT', key: 'rkt', width: 13, numFmt: '#,##0.##', align: 'right' },
      { header: 'Tabur', key: 'tabur', width: 13, numFmt: '#,##0.##', align: 'right' },
      { header: 'Realisasi', key: 'realisasi', width: 13, numFmt: '#,##0.##', align: 'right' },
      { header: 'Material', key: 'material', width: 24 },
      { header: 'WBS', key: 'wbs', width: 26 },
      { header: 'Plant', key: 'plant', width: 12 },
      { header: 'GL_Acc', key: 'gl_acc', width: 12 },
    ],
    rows: rows.map((b) => {
      const ba = bareaMap.get(Number(b.barea_id));
      const sl = slocMap.get(Number(b.sloc_id));
      const m = materialMap.get(Number(b.material_id));
      return {
        rencana: plan.nama,
        blok: b.blok_kode,
        barea: ba ? ba.kode : '',
        sloc: sl ? sl.kode : '',
        tahun_tanam: b.tahun_tanam ?? '',
        hektar: b.hektar !== null ? Number(b.hektar) : '',
        populasi: b.populasi !== null ? Number(b.populasi) : '',
        dosis: b.dosis !== null ? Number(b.dosis) : '',
        rkt: b.rkt !== null ? Number(b.rkt) : '',
        tabur: b.tabur !== null ? Number(b.tabur) : '',
        realisasi: Number(b.realisasi_qty ?? 0),
        material: m ? `${m.kode} - ${m.nama}` : '',
        wbs: b.wbs ?? '',
        plant: b.plant ?? '',
        gl_acc: b.gl_acc ?? '',
      };
    }),
  });

  sendXlsx(res, `rencana-${plan.nama}-${tahun}-template.xlsx`, buf);
});

gudangAdminRouter.post('/master/rencana_kerja/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  if (!req.file?.buffer || !(rencanaId > 0)) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) untuk diimpor.');
    return res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${rencanaId}`);
  }
  try {
    const { rows } = await parseExcelUpload(req.file.buffer, ['blok', 'dosis', 'rkt', 'tabur', 'wbs', 'gl_acc']);
    const ydb = gudangTahunDb(tahun);
    const findRkb = ydb.prepare('SELECT id, dosis, rkt, tabur, wbs FROM rencana_kerja_blok WHERE rencana_id = ? AND UPPER(blok_kode) = UPPER(?) LIMIT 1');
    const updRkb = ydb.prepare('UPDATE rencana_kerja_blok SET dosis=?, rkt=?, tabur=?, wbs=? WHERE id=?');

    let updated = 0;
    let unchanged = 0;
    for (const row of rows) {
      const blok = String(row.blok ?? '').trim();
      if (!blok) continue;
      const cur = findRkb.get(rencanaId, blok) as any;
      if (!cur) continue;
      const nextDosis = parseNumericCell(row.dosis) ?? Number(cur.dosis ?? 0);
      const nextRkt = parseNumericCell(row.rkt) ?? Number(cur.rkt ?? 0);
      const nextTabur = parseNumericCell(row.tabur) ?? Number(cur.tabur ?? 0);
      const nextWbs = String(row.wbs ?? cur.wbs ?? '').trim() || null;

      if (
        Math.abs(nextDosis - Number(cur.dosis ?? 0)) > 1e-6 ||
        Math.abs(nextRkt - Number(cur.rkt ?? 0)) > 1e-6 ||
        Math.abs(nextTabur - Number(cur.tabur ?? 0)) > 1e-6 ||
        nextWbs !== (cur.wbs || null)
      ) {
        updRkb.run(nextDosis, nextRkt, nextTabur, nextWbs, cur.id);
        updated++;
      } else {
        unchanged++;
      }
    }
    logAktivitas(tahun, user, 'import', 'rencana_kerja_blok', String(rencanaId), `Import Excel Blok Rencana: ${updated} diubah, ${unchanged} tetap`, req.ip || null);
    setFlash(req, 'success', `Import detail blok selesai: ${updated} blok diperbarui, ${unchanged} tidak berubah.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel Rencana Kerja: ${err.message}`);
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}&id=${rencanaId}`);
});

gudangAdminRouter.post('/master/rencana_kerja/delete.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id);
  if (id > 0) {
    gudangTahunDb(tahun).prepare('UPDATE rencana_kerja SET is_active = 0 WHERE id = ?').run(id);
    logAktivitas(tahun, user, 'delete', 'rencana_kerja', String(id), 'Nonaktifkan rencana kerja', req.ip || null);
    setFlash(req, 'success', 'Rencana kerja berhasil dihapus.');
  }
  res.redirect(`/gudang/admin/master/rencana_kerja/?tahun=${tahun}`);
});

// ============================================================================
// 5. MERGED SPK & MIGO (13 exact columns · Click-to-Hide · Copy Excel TSV · Export/Import .xlsx)
// ============================================================================
function queryMergedSpkMigoRows(tahun: number, filters: {
  rencanaId: string;
  bareaId: string;
  from: string;
  to: string;
  status: string;
  q: string;
}) {
  const ydb = gudangTahunDb(tahun);
  const { bareaMap, materialMap, slocMap } = getMasterLookups();

  const where: string[] = ['1=1'];
  const args: any[] = [];
  if (filters.rencanaId && /^\d+$/.test(filters.rencanaId)) {
    where.push('rkb.rencana_id = ?');
    args.push(Number(filters.rencanaId));
  }
  if (filters.bareaId && /^\d+$/.test(filters.bareaId)) {
    where.push('rkb.barea_id = ?');
    args.push(Number(filters.bareaId));
  }
  if (filters.from) {
    where.push('r.tanggal >= ?');
    args.push(filters.from);
  }
  if (filters.to) {
    where.push('r.tanggal <= ?');
    args.push(filters.to);
  }
  if (filters.status === 'spk_empty') {
    where.push("COALESCE(TRIM(r.spk), '') = ''");
  } else if (filters.status === 'migo_empty') {
    where.push("COALESCE(TRIM(r.migo), '') = ''");
  } else if (filters.status === 'complete') {
    where.push("COALESCE(TRIM(r.spk), '') != '' AND COALESCE(TRIM(r.migo), '') != ''");
  } else if (filters.status === 'locked') {
    where.push('COALESCE(ml.is_locked, 0) = 1');
  }
  if (filters.q) {
    where.push("(rkb.blok_kode LIKE ? OR COALESCE(r.spk,'') LIKE ? OR COALESCE(r.migo,'') LIKE ? OR COALESCE(rkb.wbs,'') LIKE ?)");
    args.push(`%${filters.q}%`, `%${filters.q}%`, `%${filters.q}%`, `%${filters.q}%`);
  }

  const rawRows = ydb
    .prepare(
      `SELECT r.id, r.tanggal, r.qty_une, r.eun, r.spk, r.migo, r.material_id, r.keterangan, r.user_name,
              rkb.rencana_id, rkb.blok_kode, rkb.barea_id, rkb.sloc_id, rkb.cost_center, rkb.wbs, rkb.plant, rkb.gl_acc, rkb.tahun_tanam,
              rk.nama AS rencana_nama, rk.doc_header, rk.sloc_fixed, rk.sloc_mode,
              COALESCE(ml.is_locked, 0) AS is_locked
       FROM realisasi r
       JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
       LEFT JOIN migo_locks ml ON ml.realisasi_id = r.id
       WHERE ${where.join(' AND ')}
       ORDER BY r.tanggal DESC, r.id DESC
       LIMIT 500`
    )
    .all(...args) as any[];

  const rules = ydb.prepare('SELECT id, rencana_id, source_block, target_block FROM migo_block_rules ORDER BY rencana_id DESC, source_block').all() as Array<{
    id: number;
    rencana_id: number;
    source_block: string;
    target_block: string;
  }>;

  const resolveTargetBlock = (rencanaId: number, srcBlock: string): string => {
    const exact = rules.find((ru) => Number(ru.rencana_id) === Number(rencanaId) && ru.source_block.toUpperCase() === srcBlock.toUpperCase());
    if (exact) return exact.target_block;
    const globalRule = rules.find((ru) => Number(ru.rencana_id) === 0 && ru.source_block.toUpperCase() === srcBlock.toUpperCase());
    return globalRule ? globalRule.target_block : srcBlock;
  };

  const rows = rawRows.map((r) => {
    const b = bareaMap.get(Number(r.barea_id));
    const m = materialMap.get(Number(r.material_id));
    const s = slocMap.get(Number(r.sloc_id));
    const targetBlok = resolveTargetBlock(Number(r.rencana_id || 0), String(r.blok_kode || ''));
    const slocCode = r.sloc_mode === 'fixed' && r.sloc_fixed ? r.sloc_fixed : s?.kode || '';
    return {
      ...r,
      tanggal_fmt: fmtDateOnly(r.tanggal),
      barea_kode: b ? b.kode : '',
      barea_nama: b ? `${b.kode} — ${b.nama}` : '-',
      material_kode: m?.kode || '',
      material_nama: m?.nama || '-',
      satuan: r.eun || m?.satuan || 'KG',
      sloc_kode: slocCode,
      cost_center: r.cost_center || '',
      wbs: r.wbs || '',
      plant: r.plant || '',
      tahun_tanam: r.tahun_tanam ?? '',
      gl_acc: r.gl_acc || '',
      target_blok: targetBlok,
      is_redirected: targetBlok !== String(r.blok_kode || ''),
      is_locked: Number(r.is_locked) === 1,
    };
  });

  return { rows, rules };
}

// Redirect legacy /master/spk and /master/migo URLs cleanly to merged /master/spk_migo/
gudangAdminRouter.get(['/master/spk', '/master/spk/', '/master/spk/index.php', '/master/migo', '/master/migo/', '/master/migo/index.php'], (req, res) => {
  const qs = req.originalUrl.includes('?') ? req.originalUrl.slice(req.originalUrl.indexOf('?')) : '';
  res.redirect(`/gudang/admin/master/spk_migo/${qs}`);
});

gudangAdminRouter.get(['/master/spk_migo', '/master/spk_migo/', '/master/spk_migo/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'master');
  const ydb = gudangTahunDb(common.tahun);
  const { bareas } = getMasterLookups();
  const rencanaId = String(req.query.rencana_id || '').trim();
  const bareaId = String(req.query.barea_id || '').trim();
  const from = String(req.query.from || '').trim();
  const to = String(req.query.to || '').trim();
  const status = String(req.query.status || '').trim();
  const q = String(req.query.q || '').trim();

  const plans = ydb.prepare('SELECT id, nama FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id').all();
  const { rows, rules } = queryMergedSpkMigoRows(common.tahun, { rencanaId, bareaId, from, to, status, q });

  const totalQty = rows.reduce((acc, r) => acc + Number(r.qty_une || 0), 0);
  const spkFilledCount = rows.filter((r) => String(r.spk || '').trim() !== '').length;
  const migoFilledCount = rows.filter((r) => String(r.migo || '').trim() !== '').length;
  const lockedCount = rows.filter((r) => r.is_locked).length;

  res.render('gudang/admin/spk_migo', {
    ...common,
    pageTitle: 'SPK & MIGO (SAP)',
    plans,
    bareas,
    rencanaId,
    bareaId,
    from,
    to,
    status,
    q,
    rows,
    migoRules: rules,
    totalQty,
    spkFilledCount,
    migoFilledCount,
    lockedCount,
  });
});

gudangAdminRouter.get(['/master/spk_migo/export.xlsx', '/master/spk/export.csv', '/master/migo/export.csv'], async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const filters = {
    rencanaId: String(req.query.rencana_id || '').trim(),
    bareaId: String(req.query.barea_id || '').trim(),
    from: String(req.query.from || '').trim(),
    to: String(req.query.to || '').trim(),
    status: String(req.query.status || '').trim(),
    q: String(req.query.q || '').trim(),
  };
  const { rows } = queryMergedSpkMigoRows(tahun, filters);

  const buf = await buildStyledWorkbookBuffer({
    sheetName: `SPK MIGO ${tahun}`,
    title: `DATA SPK & MIGO (SAP) — TAHUN ${tahun}`,
    subtitle: `Diekspor pada ${fmtDateOnly(new Date().toISOString().slice(0, 10))} · Ubah kolom SPK / MIGO lalu impor kembali file ini untuk memperbarui data otomatis.`,
    columns: [
      { header: 'Tanggal realisasi', key: 'tanggal_realisasi', width: 16, align: 'center' },
      { header: 'Code material', key: 'code_material', width: 16 },
      { header: 'Qty Une', key: 'qty_une', width: 12, numFmt: '#,##0.##', align: 'right' },
      { header: 'Eun', key: 'eun', width: 8, align: 'center' },
      { header: 'Sloc', key: 'sloc', width: 10, align: 'center' },
      { header: 'Cost center', key: 'cost_center', width: 14 },
      { header: 'WBS Element', key: 'wbs_element', width: 26 },
      { header: 'Plant', key: 'plant', width: 12 },
      { header: 'Tahun Tanam', key: 'tahun_tanam', width: 13, align: 'center' },
      { header: 'Barea', key: 'barea', width: 12 },
      { header: 'Glacc', key: 'glacc', width: 12 },
      { header: 'SPK', key: 'spk', width: 18 },
      { header: 'MIGO', key: 'migo', width: 18 },
      { header: 'ID_Realisasi', key: 'id_realisasi', width: 13, align: 'center' },
    ],
    rows: rows.map((r) => ({
      tanggal_realisasi: r.tanggal_fmt,
      code_material: r.material_kode,
      qty_une: Number(r.qty_une ?? 0),
      eun: r.satuan,
      sloc: r.sloc_kode,
      cost_center: r.cost_center,
      wbs_element: r.wbs,
      plant: r.plant,
      tahun_tanam: r.tahun_tanam,
      barea: r.barea_kode,
      glacc: r.gl_acc,
      spk: r.spk || '',
      migo: r.migo || '',
      id_realisasi: Number(r.id),
    })),
  });

  sendXlsx(res, `spk-migo-${tahun}-template.xlsx`, buf);
});

gudangAdminRouter.post('/master/spk_migo/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) SPK & MIGO terlebih dahulu.');
    return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
  }
  try {
    const { rows } = await parseExcelUpload(req.file.buffer, [
      'id_realisasi', 'tanggal_realisasi', 'code_material', 'qty_une', 'wbs_element', 'spk', 'migo',
    ]);
    if (rows.length === 0) {
      setFlash(req, 'error', 'File Excel kosong atau format kolom tidak sesuai template SPK & MIGO.');
      return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
    }

    const ydb = gudangTahunDb(tahun);
    const getById = ydb.prepare(
      `SELECT r.id, r.spk, r.migo, COALESCE(ml.is_locked, 0) AS is_locked
       FROM realisasi r LEFT JOIN migo_locks ml ON ml.realisasi_id = r.id
       WHERE r.id = ?`
    );
    const findFallback = ydb.prepare(
      `SELECT r.id, r.spk, r.migo, COALESCE(ml.is_locked, 0) AS is_locked
       FROM realisasi r
       JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       LEFT JOIN migo_locks ml ON ml.realisasi_id = r.id
       WHERE r.tanggal = ? AND COALESCE(rkb.wbs, '') = ? AND ABS(COALESCE(r.qty_une, 0) - ?) < 0.001
       LIMIT 1`
    );
    const updSpkMigo = ydb.prepare('UPDATE realisasi SET spk = ?, migo = ? WHERE id = ?');

    let changed = 0;
    let unchanged = 0;
    let lockedSkipped = 0;
    let notFound = 0;

    for (const row of rows) {
      const hasSpkCol = Object.prototype.hasOwnProperty.call(row, 'spk');
      const hasMigoCol = Object.prototype.hasOwnProperty.call(row, 'migo');
      if (!hasSpkCol && !hasMigoCol) continue;

      const idNum = parseNumericCell(row.id_realisasi ?? row.id);
      let cur: any = idNum && idNum > 0 ? getById.get(idNum) : null;
      if (!cur) {
        const isoDate = parseFlexibleDateToIso(row.tanggal_realisasi ?? row.tanggal);
        const wbs = String(row.wbs_element ?? row.wbs ?? '').trim();
        const qty = parseNumericCell(row.qty_une);
        if (isoDate && qty !== null) {
          cur = findFallback.get(isoDate, wbs, qty);
        }
      }
      if (!cur) {
        notFound++;
        continue;
      }

      const curSpk = String(cur.spk ?? '').trim();
      const curMigo = String(cur.migo ?? '').trim();
      const nextSpk = hasSpkCol ? String(row.spk ?? '').trim() : curSpk;
      const incomingMigo = hasMigoCol ? String(row.migo ?? '').trim() : curMigo;
      const isLocked = Number(cur.is_locked) === 1;

      let nextMigo = incomingMigo;
      if (isLocked && incomingMigo !== curMigo) {
        nextMigo = curMigo;
        lockedSkipped++;
      }

      if (nextSpk !== curSpk || nextMigo !== curMigo) {
        updSpkMigo.run(nextSpk, nextMigo, cur.id);
        changed++;
      } else {
        unchanged++;
      }
    }

    logAktivitas(tahun, user, 'import', 'spk_migo', `${changed} updated`, `Import Excel SPK & MIGO: ${changed} berubah, ${unchanged} tetap, ${lockedSkipped} terkunci`, req.ip || null);
    setFlash(
      req,
      'success',
      `Import SPK & MIGO selesai: ${changed} baris terdeteksi berubah & disimpan, ${unchanged} tidak berubah${lockedSkipped ? `, ${lockedSkipped} MIGO terkunci dilewati` : ''}${notFound ? `, ${notFound} tidak ditemukan` : ''}.`
    );
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel SPK & MIGO: ${err.message}`);
  }
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

gudangAdminRouter.post('/master/spk_migo/update-row', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  const spk = String(req.body.spk || '').trim();
  const migo = String(req.body.migo || '').trim();

  if (id > 0) {
    const ydb = gudangTahunDb(tahun);
    const cur = ydb
      .prepare('SELECT r.spk, r.migo, COALESCE(ml.is_locked, 0) AS is_locked FROM realisasi r LEFT JOIN migo_locks ml ON ml.realisasi_id = r.id WHERE r.id = ?')
      .get(id) as any;
    if (cur) {
      const isLocked = Number(cur.is_locked) === 1;
      const finalMigo = isLocked ? String(cur.migo || '') : migo;
      ydb.prepare('UPDATE realisasi SET spk = ?, migo = ? WHERE id = ?').run(spk, finalMigo, id);
      logAktivitas(tahun, user, 'update', 'spk_migo', String(id), `SPK=${spk || '-'}, MIGO=${finalMigo || '-'}`, req.ip || null);
      if (isLocked && migo !== String(cur.migo || '')) {
        setFlash(req, 'success', 'SPK diperbarui. MIGO tidak diubah karena baris sedang terkunci (LOCKED).');
      } else {
        setFlash(req, 'success', 'Data SPK & MIGO berhasil disimpan.');
      }
    }
  }
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

gudangAdminRouter.post('/master/spk_migo/bulk-update', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rawIds = req.body.ids;
  const ids = (Array.isArray(rawIds) ? rawIds : rawIds ? [rawIds] : [])
    .map(Number)
    .filter((n) => Number.isInteger(n) && n > 0);
  const bulkSpk = String(req.body.bulk_spk ?? '').trim();
  const bulkMigo = String(req.body.bulk_migo ?? '').trim();
  const applySpk = String(req.body.apply_spk || '') === '1' || bulkSpk !== '';
  const applyMigo = String(req.body.apply_migo || '') === '1' || bulkMigo !== '';
  const lockAction = String(req.body.lock_action || '');

  if (ids.length === 0) {
    setFlash(req, 'error', 'Pilih minimal satu baris realisasi terlebih dahulu.');
    return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  if (lockAction === 'lock' || lockAction === 'unlock') {
    const val = lockAction === 'lock' ? 1 : 0;
    const upsert = ydb.prepare(
      `INSERT INTO migo_locks (realisasi_id, is_locked, updated_at) VALUES (?, ?, datetime('now'))
       ON CONFLICT(realisasi_id) DO UPDATE SET is_locked=excluded.is_locked, updated_at=datetime('now')`
    );
    for (const id of ids) upsert.run(id, val);
    logAktivitas(tahun, user, 'update', 'migo_lock', `${ids.length} rows`, `${lockAction.toUpperCase()} massal MIGO`, req.ip || null);
    setFlash(req, 'success', `${ids.length} baris berhasil di-${lockAction === 'lock' ? 'kunci' : 'buka kunci'}.`);
    return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
  }

  if (!applySpk && !applyMigo) {
    setFlash(req, 'error', 'Masukkan nilai SPK atau MIGO untuk diterapkan secara massal.');
    return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
  }

  const updSpk = ydb.prepare('UPDATE realisasi SET spk = ? WHERE id = ?');
  const updMigo = ydb.prepare('UPDATE realisasi SET migo = ? WHERE id = ?');
  const lockStmt = ydb.prepare('SELECT is_locked FROM migo_locks WHERE realisasi_id = ?');
  let updated = 0;
  let skippedMigo = 0;

  for (const id of ids) {
    const isLocked = Number((lockStmt.get(id) as any)?.is_locked || 0) === 1;
    let touched = false;
    if (applySpk) {
      updSpk.run(bulkSpk, id);
      touched = true;
    }
    if (applyMigo) {
      if (isLocked) {
        skippedMigo++;
      } else {
        updMigo.run(bulkMigo, id);
        touched = true;
      }
    }
    if (touched) updated++;
  }

  logAktivitas(tahun, user, 'update', 'spk_migo', `${updated} rows`, `Bulk SPK/MIGO update`, req.ip || null);
  setFlash(
    req,
    'success',
    `Pembaruan massal selesai: ${updated} baris diperbarui${skippedMigo > 0 ? `, ${skippedMigo} MIGO terkunci dilewati` : ''}.`
  );
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

gudangAdminRouter.post(['/master/spk_migo/toggle-lock', '/master/migo/toggle-lock'], (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  if (id > 0) {
    const ydb = gudangTahunDb(tahun);
    const cur = Number((ydb.prepare('SELECT is_locked FROM migo_locks WHERE realisasi_id = ?').get(id) as any)?.is_locked || 0);
    const next = cur === 1 ? 0 : 1;
    ydb
      .prepare(
        `INSERT INTO migo_locks (realisasi_id, is_locked, updated_at) VALUES (?, ?, datetime('now'))
         ON CONFLICT(realisasi_id) DO UPDATE SET is_locked=excluded.is_locked, updated_at=datetime('now')`
      )
      .run(id, next);
    logAktivitas(tahun, user, 'update', 'migo_lock', String(id), next ? 'Kunci MIGO' : 'Buka kunci MIGO', req.ip || null);
    setFlash(req, 'success', next ? 'Baris MIGO berhasil dikunci.' : 'Kunci baris MIGO berhasil dibuka.');
  }
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

gudangAdminRouter.post(['/master/spk_migo/rule-create', '/master/migo/rule-create'], (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  const sourceBlock = String(req.body.source_block || '').trim();
  const targetBlock = String(req.body.target_block || '').trim();
  if (!sourceBlock || !targetBlock) {
    setFlash(req, 'error', 'Blok asal dan blok tujuan MIGO wajib diisi.');
    return res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
  }
  try {
    gudangTahunDb(tahun)
      .prepare(
        `INSERT INTO migo_block_rules (rencana_id, source_block, target_block) VALUES (?, ?, ?)
         ON CONFLICT(rencana_id, source_block) DO UPDATE SET target_block=excluded.target_block`
      )
      .run(rencanaId, sourceBlock, targetBlock);
    logAktivitas(tahun, user, 'create', 'migo_block_rule', `${sourceBlock}->${targetBlock}`, `Aturan MIGO rencana #${rencanaId}`, req.ip || null);
    setFlash(req, 'success', `Aturan pengalihan blok MIGO ${sourceBlock} → ${targetBlock} disimpan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menyimpan aturan blok MIGO: ${err.message}`);
  }
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

gudangAdminRouter.post(['/master/spk_migo/rule-delete', '/master/migo/rule-delete'], (req, res) => {
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  if (id > 0) {
    gudangTahunDb(tahun).prepare('DELETE FROM migo_block_rules WHERE id = ?').run(id);
    setFlash(req, 'success', 'Aturan pengalihan blok MIGO berhasil dihapus.');
  }
  res.redirect(`/gudang/admin/master/spk_migo/?tahun=${tahun}`);
});

// ============================================================================
// 6. Stok & Persediaan
// ============================================================================
gudangAdminRouter.get(['/stok', '/stok/', '/stok/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'stok');
  const ydb = gudangTahunDb(common.tahun);
  const { slocs, materials, slocMap, materialMap } = getMasterLookups();
  const slocId = String(req.query.sloc_id || '').trim();
  const q = String(req.query.q || '').trim().toLowerCase();

  const raw = ydb
    .prepare(
      `SELECT material_id, sloc_id,
              COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE 0 END), 0) AS masuk,
              COALESCE(SUM(CASE WHEN jenis='keluar' THEN jumlah ELSE 0 END), 0) AS keluar,
              COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
       FROM material_stock_ledger
       GROUP BY material_id, sloc_id`
    )
    .all() as any[];

  const rows = raw
    .map((r) => {
      const m = materialMap.get(Number(r.material_id));
      const s = slocMap.get(Number(r.sloc_id));
      return {
        ...r,
        sloc_kode: s?.kode ?? `#${r.sloc_id}`,
        sloc_nama: s?.nama ?? '',
        material_kode: m?.kode ?? `#${r.material_id}`,
        material_nama: m?.nama ?? 'Material',
        material_jenis: m?.jenis ?? '',
        satuan: m?.satuan ?? '',
      };
    })
    .filter((r) => (!slocId || String(r.sloc_id) === slocId) && (!q || r.material_kode.toLowerCase().includes(q) || r.material_nama.toLowerCase().includes(q)))
    .sort((a, b) => a.sloc_kode.localeCompare(b.sloc_kode) || a.material_kode.localeCompare(b.material_kode));

  res.render('gudang/admin/stok', { ...common, rows, slocs, materials, slocId, q });
});

gudangAdminRouter.post('/stok/adjust', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const materialId = Number(req.body.material_id);
  const slocId = Number(req.body.sloc_id);
  const jenis = req.body.jenis === 'keluar' ? 'keluar' : 'masuk';
  const jumlah = Number(req.body.jumlah);
  const keterangan = String(req.body.keterangan || '').trim() || 'Penyesuaian stok admin';

  if (materialId > 0 && slocId > 0 && jumlah > 0) {
    gudangTahunDb(tahun)
      .prepare(
        `INSERT INTO material_stock_ledger (material_id, sloc_id, jenis, jumlah, user_id, user_name, actor_user_id, actor_user_name, keterangan)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
      )
      .run(materialId, slocId, jenis, jumlah, user.id, user.username, user.id, user.username, keterangan);
    logAktivitas(tahun, user, jenis, 'stok', `M${materialId}/S${slocId}`, `${jenis} ${jumlah} — ${keterangan}`, req.ip || null);
    setFlash(req, 'success', `Mutasi stok ${jenis} (${fmtQty(jumlah)}) berhasil dicatat.`);
  } else {
    setFlash(req, 'error', 'Data mutasi stok tidak valid.');
  }
  res.redirect(`/gudang/admin/stok/?tahun=${tahun}`);
});

// ============================================================================
// 7. Pengiriman & Penerimaan Material (Full Original Preserved)
// ============================================================================
gudangAdminRouter.get(['/transaksi', '/transaksi/', '/transaksi/index.php', '/transaksi/transfer.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'transaksi');
  const ydb = gudangTahunDb(common.tahun);
  const gdb = gudangDb();
  const { slocs, materials, slocMap, materialMap } = getMasterLookups();
  const gudangUsers = usersDb()
    .prepare('SELECT id, username, role FROM users WHERE is_active=1 ORDER BY username COLLATE NOCASE')
    .all();
  let suppliers: any[] = [];
  try {
    suppliers = gdb.prepare('SELECT id, nama FROM supplier WHERE COALESCE(is_active,1)=1 ORDER BY nama COLLATE NOCASE').all();
  } catch {
    suppliers = [];
  }
  const plans = ydb.prepare('SELECT id, nama FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id').all();

  const rawDocs = ydb.prepare('SELECT * FROM material_stock_document ORDER BY id DESC LIMIT 100').all() as any[];
  const docItemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ?');
  const documents = rawDocs.map((d) => {
    const items = docItemsStmt.all(d.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m ? m.nama : '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    return {
      ...d,
      sender_sloc_kode: d.sender_sloc_id ? slocMap.get(Number(d.sender_sloc_id))?.kode ?? `#${d.sender_sloc_id}` : '',
      receiver_sloc_kode: d.receiver_sloc_id ? slocMap.get(Number(d.receiver_sloc_id))?.kode ?? `#${d.receiver_sloc_id}` : '',
      items_summary: summary || '-',
      items_count: items.length,
    };
  });

  const rawTransfers = ydb
    .prepare('SELECT * FROM material_stock_transfer_request ORDER BY id DESC LIMIT 100')
    .all() as any[];
  const itemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?');
  const transfers = rawTransfers.map((t) => {
    const items = itemsStmt.all(t.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m ? m.nama : '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    return {
      ...t,
      sender_sloc_kode: slocMap.get(Number(t.sender_sloc_id))?.kode ?? `#${t.sender_sloc_id}`,
      receiver_sloc_kode: slocMap.get(Number(t.receiver_sloc_id))?.kode ?? `#${t.receiver_sloc_id}`,
      items_summary: summary || '-',
    };
  });

  const rawLedger = ydb.prepare('SELECT * FROM material_stock_ledger ORDER BY id DESC LIMIT 150').all() as any[];
  const ledger = rawLedger.map((l) => ({
    ...l,
    sloc_kode: slocMap.get(Number(l.sloc_id))?.kode ?? `#${l.sloc_id}`,
    material_nama: materialMap.get(Number(l.material_id))?.nama ?? `#${l.material_id}`,
    satuan: materialMap.get(Number(l.material_id))?.satuan ?? '',
  }));

  res.render('gudang/admin/transaksi', {
    ...common,
    documents,
    transfers,
    ledger,
    slocs,
    materials,
    gudangUsers,
    suppliers,
    plans,
  });
});

gudangAdminRouter.get('/transaksi/dokumen/:id', (req, res) => {
  const common = getCommonLocals(req, res, 'transaksi');
  const ydb = gudangTahunDb(common.tahun);
  const { slocMap, materialMap } = getMasterLookups();
  const id = Number(req.params.id || 0);
  const doc = ydb.prepare('SELECT * FROM material_stock_document WHERE id = ?').get(id) as any;
  if (!doc) {
    setFlash(req, 'error', 'Dokumen pengiriman/penerimaan tidak ditemukan.');
    return res.redirect(`/gudang/admin/transaksi/?tahun=${common.tahun}`);
  }
  const rawItems = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ?').all(id) as Array<{
    material_id: number;
    jumlah: number;
  }>;
  const items = rawItems.map((it) => {
    const m = materialMap.get(Number(it.material_id));
    return {
      material_kode: m?.kode || `#${it.material_id}`,
      material_nama: m?.nama || 'Material',
      satuan: m?.satuan || '',
      jumlah: Number(it.jumlah),
    };
  });
  const docDetail = {
    ...doc,
    sender_sloc_label: doc.sender_sloc_id ? `${slocMap.get(Number(doc.sender_sloc_id))?.kode || ''} — ${slocMap.get(Number(doc.sender_sloc_id))?.nama || ''}` : '-',
    receiver_sloc_label: doc.receiver_sloc_id ? `${slocMap.get(Number(doc.receiver_sloc_id))?.kode || ''} — ${slocMap.get(Number(doc.receiver_sloc_id))?.nama || ''}` : '-',
  };
  res.render('gudang/admin/dokumen_cetak', { ...common, doc: docDetail, items });
});

gudangAdminRouter.post('/transaksi/dokumen.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const transactionDate = String(req.body.transaction_date || new Date().toISOString().slice(0, 10));
  const senderType = ['vendor', 'account', 'other'].includes(String(req.body.sender_type)) ? String(req.body.sender_type) : 'vendor';
  const receiverType = ['account', 'vendor', 'other'].includes(String(req.body.receiver_type)) ? String(req.body.receiver_type) : 'account';
  const keterangan = String(req.body.keterangan || '').trim() || null;
  const rencanaId = Number(req.body.rencana_id || 0);
  const items = parseMultiMaterialItems(req.body);

  if (items.length === 0) {
    setFlash(req, 'error', 'Tambahkan minimal satu item material dengan jumlah lebih dari 0.');
    return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
  }

  let senderUserId: number | null = null;
  let senderName = String(req.body.sender_name || '').trim();
  let senderSlocId: number | null = null;

  if (senderType === 'account') {
    senderUserId = Number(req.body.sender_user_id || 0) || user.id;
    const u = usersDb().prepare('SELECT username FROM users WHERE id = ?').get(senderUserId) as any;
    senderName = u?.username || user.username;
    senderSlocId = Number(req.body.sender_sloc_id || 0) || null;
    if (!senderSlocId) {
      setFlash(req, 'error', 'SLOC pengirim wajib dipilih untuk pengirim akun internal.');
      return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
    }
  } else if (!senderName) {
    senderName = senderType === 'vendor' ? 'Vendor / Supplier' : 'Pihak Lain';
  }

  let receiverUserId: number | null = null;
  let receiverName = String(req.body.receiver_name || '').trim();
  let receiverSlocId: number | null = null;

  if (receiverType === 'account') {
    receiverUserId = Number(req.body.receiver_user_id || 0) || user.id;
    const u = usersDb().prepare('SELECT username FROM users WHERE id = ?').get(receiverUserId) as any;
    receiverName = u?.username || user.username;
    receiverSlocId = Number(req.body.receiver_sloc_id || 0) || null;
    if (!receiverSlocId) {
      setFlash(req, 'error', 'SLOC penerima wajib dipilih untuk penerima akun internal.');
      return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
    }
  } else if (!receiverName) {
    receiverName = receiverType === 'vendor' ? 'Vendor / Supplier' : 'Pihak Lain';
  }

  const docCode = `TRX-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;
  const ydb = gudangTahunDb(tahun);

  const info = ydb
    .prepare(
      `INSERT INTO material_stock_document
        (document_code, transaction_date, sender_type, sender_user_id, sender_name, sender_sloc_id, receiver_type, receiver_user_id, receiver_name, receiver_sloc_id, keterangan, actor_user_id, actor_user_name)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    )
    .run(
      docCode,
      transactionDate,
      senderType,
      senderUserId,
      senderName,
      senderSlocId,
      receiverType,
      receiverUserId,
      receiverName,
      receiverSlocId,
      keterangan,
      user.id,
      user.username
    );
  const docId = Number(info.lastInsertRowid);

  const insItem = ydb.prepare('INSERT INTO material_stock_document_item (document_id, material_id, jumlah) VALUES (?, ?, ?)');
  const insLedger = ydb.prepare(
    `INSERT INTO material_stock_ledger (material_id, sloc_id, jenis, jumlah, user_id, user_name, actor_user_id, actor_user_name, keterangan, transfer_code)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  );
  const insRencanaMasuk = ydb.prepare(
    `INSERT OR IGNORE INTO stok_rencana_masuk (transfer_code, rencana_id, material_id, sloc_id, jumlah, actor_user_id, actor_user_name)
     VALUES (?, ?, ?, ?, ?, ?, ?)`
  );

  for (let idx = 0; idx < items.length; idx++) {
    const it = items[idx];
    insItem.run(docId, it.material_id, it.jumlah);
    if (senderType === 'account' && senderSlocId) {
      insLedger.run(
        it.material_id,
        senderSlocId,
        'keluar',
        it.jumlah,
        senderUserId || user.id,
        senderName,
        user.id,
        user.username,
        keterangan ? `${docCode} — ${keterangan}` : `Pengiriman ${docCode} ke ${receiverName}`,
        docCode
      );
    }
    if (receiverType === 'account' && receiverSlocId) {
      insLedger.run(
        it.material_id,
        receiverSlocId,
        'masuk',
        it.jumlah,
        receiverUserId || user.id,
        receiverName,
        user.id,
        user.username,
        keterangan ? `${docCode} — ${keterangan}` : `Penerimaan ${docCode} dari ${senderName}`,
        docCode
      );
      if (rencanaId > 0) {
        insRencanaMasuk.run(`${docCode}-${idx + 1}`, rencanaId, it.material_id, receiverSlocId, it.jumlah, user.id, user.username);
      }
    }
  }

  logAktivitas(tahun, user, 'create', 'stock_document', docCode, `${senderName} → ${receiverName} (${items.length} item)`, req.ip || null);
  setFlash(req, 'success', `Dokumen pengiriman/penerimaan ${docCode} (${items.length} item) berhasil disimpan & stok diperbarui.`);
  res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
});

gudangAdminRouter.post('/transaksi/dokumen/delete', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  const ydb = gudangTahunDb(tahun);
  const doc = ydb.prepare('SELECT document_code FROM material_stock_document WHERE id = ?').get(id) as any;
  if (doc) {
    ydb.prepare('DELETE FROM material_stock_ledger WHERE transfer_code = ?').run(doc.document_code);
    ydb.prepare('DELETE FROM stok_rencana_masuk WHERE transfer_code LIKE ?').run(`${doc.document_code}%`);
    ydb.prepare('DELETE FROM material_stock_document_item WHERE document_id = ?').run(id);
    ydb.prepare('DELETE FROM material_stock_document WHERE id = ?').run(id);
    logAktivitas(tahun, user, 'delete', 'stock_document', doc.document_code, 'Batalkan dokumen & rollback stok', req.ip || null);
    setFlash(req, 'success', `Dokumen ${doc.document_code} dibatalkan dan mutasi stoknya dikembalikan.`);
  }
  res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
});

gudangAdminRouter.post('/transaksi/transfer.php', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const senderSlocId = Number(req.body.sender_sloc_id);
  const receiverUserId = Number(req.body.receiver_user_id);
  const receiverSlocId = Number(req.body.receiver_sloc_id);
  const transactionDate = String(req.body.transaction_date || new Date().toISOString().slice(0, 10));
  const keterangan = String(req.body.keterangan || '').trim() || null;
  const items = parseMultiMaterialItems(req.body);

  const receiver = usersDb().prepare('SELECT id, username FROM users WHERE id = ?').get(receiverUserId) as any;
  if (!receiver || !(senderSlocId > 0) || !(receiverSlocId > 0) || items.length === 0) {
    setFlash(req, 'error', 'Data permintaan transfer tidak lengkap atau item material kosong.');
    return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
  }

  const code = `REQ-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;
  const ydb = gudangTahunDb(tahun);
  const info = ydb
    .prepare(
      `INSERT INTO material_stock_transfer_request
        (request_code, transaction_date, sender_user_id, sender_user_name, sender_sloc_id, receiver_user_id, receiver_user_name, receiver_sloc_id, keterangan, status)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending')`
    )
    .run(code, transactionDate, user.id, user.username, senderSlocId, receiver.id, receiver.username, receiverSlocId, keterangan);

  const insItem = ydb.prepare('INSERT INTO material_stock_transfer_request_item (request_id, material_id, jumlah) VALUES (?, ?, ?)');
  for (const it of items) {
    insItem.run(info.lastInsertRowid, it.material_id, it.jumlah);
  }

  logAktivitas(tahun, user, 'create', 'transfer_request', code, `Transfer ${items.length} item ke ${receiver.username}`, req.ip || null);
  setFlash(req, 'success', `Permintaan transfer ${code} (${items.length} item) berhasil dikirim ke ${receiver.username}.`);
  res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
});

gudangAdminRouter.post('/transaksi/transfer-respond', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id);
  const action = req.body.action === 'accept' ? 'accept' : 'reject';
  const customMsg = String(req.body.response_message || '').trim();
  const ydb = gudangTahunDb(tahun);

  const reqRow = ydb.prepare('SELECT * FROM material_stock_transfer_request WHERE id = ?').get(id) as any;
  if (!reqRow || reqRow.status !== 'pending') {
    setFlash(req, 'error', 'Permintaan transfer tidak ditemukan atau sudah diproses.');
    return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
  }

  if (action === 'accept') {
    const items = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?').all(id) as Array<{
      material_id: number;
      jumlah: number;
    }>;
    const insertLedger = ydb.prepare(
      `INSERT INTO material_stock_ledger (material_id, sloc_id, jenis, jumlah, user_id, user_name, actor_user_id, actor_user_name, keterangan, transfer_code)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    const insertTransfer = ydb.prepare(
      `INSERT OR IGNORE INTO material_stock_transfer
        (transfer_code, material_id, jumlah, source_user_id, source_user_name, source_sloc_id, destination_user_id, destination_user_name, destination_sloc_id, keterangan, actor_user_id, actor_user_name)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (let idx = 0; idx < items.length; idx++) {
      const it = items[idx];
      insertLedger.run(it.material_id, reqRow.sender_sloc_id, 'keluar', it.jumlah, reqRow.sender_user_id, reqRow.sender_user_name, user.id, user.username, `Transfer ${reqRow.request_code}`, reqRow.request_code);
      insertLedger.run(it.material_id, reqRow.receiver_sloc_id, 'masuk', it.jumlah, reqRow.receiver_user_id, reqRow.receiver_user_name, user.id, user.username, `Transfer ${reqRow.request_code}`, reqRow.request_code);
      insertTransfer.run(
        items.length > 1 ? `${reqRow.request_code}-${idx + 1}` : reqRow.request_code,
        it.material_id,
        it.jumlah,
        reqRow.sender_user_id,
        reqRow.sender_user_name,
        reqRow.sender_sloc_id,
        reqRow.receiver_user_id,
        reqRow.receiver_user_name,
        reqRow.receiver_sloc_id,
        reqRow.keterangan || null,
        user.id,
        user.username
      );
    }
    const msg = customMsg || 'Permintaan disetujui.';
    ydb
      .prepare("UPDATE material_stock_transfer_request SET status='accepted', response_message=?, responded_at=datetime('now') WHERE id=?")
      .run(msg, id);
    logAktivitas(tahun, user, 'accept', 'transfer_request', reqRow.request_code, msg, req.ip || null);
    setFlash(req, 'success', `Transfer ${reqRow.request_code} disetujui dan stok kedua SLOC diperbarui.`);
  } else {
    const msg = customMsg || 'Permintaan ditolak.';
    ydb
      .prepare("UPDATE material_stock_transfer_request SET status='rejected', response_message=?, responded_at=datetime('now') WHERE id=?")
      .run(msg, id);
    logAktivitas(tahun, user, 'reject', 'transfer_request', reqRow.request_code, msg, req.ip || null);
    setFlash(req, 'success', `Transfer ${reqRow.request_code} ditolak.`);
  }
  res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
});

gudangAdminRouter.post('/transaksi/transfer-cancel', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  const ydb = gudangTahunDb(tahun);
  const reqRow = ydb.prepare("SELECT request_code FROM material_stock_transfer_request WHERE id = ? AND status = 'pending'").get(id) as any;
  if (reqRow) {
    ydb.prepare('DELETE FROM material_stock_transfer_request_item WHERE request_id = ?').run(id);
    ydb.prepare('DELETE FROM material_stock_transfer_request WHERE id = ?').run(id);
    logAktivitas(tahun, user, 'delete', 'transfer_request', reqRow.request_code, 'Batalkan permintaan transfer pending', req.ip || null);
    setFlash(req, 'success', `Permintaan transfer ${reqRow.request_code} berhasil dibatalkan.`);
  }
  res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
});

// ============================================================================
// 8. Analitik & Laporan (Multi-Year Range Search + Classic Tracking by Rencana Kerja + Excel)
// ============================================================================
function queryRealisasiReport(options: {
  tahun: number;
  scope: string;
  rencanaId: string;
  bareaId: string;
  from: string;
  to: string;
  q: string;
}) {
  const { bareaMap, materialMap } = getMasterLookups();
  const targetYears = options.scope === 'range' ? getSearchYears() : [options.tahun];

  const allRows: any[] = [];
  let totalCount = 0;
  let totalQty = 0;

  for (const yr of targetYears) {
    const ydb = gudangTahunDb(yr);
    const where: string[] = ['1=1'];
    const args: any[] = [];
    if (options.rencanaId && /^\d+$/.test(options.rencanaId) && options.scope !== 'range') {
      where.push('rkb.rencana_id = ?');
      args.push(Number(options.rencanaId));
    }
    if (options.bareaId && /^\d+$/.test(options.bareaId)) {
      where.push('rkb.barea_id = ?');
      args.push(Number(options.bareaId));
    }
    if (options.from) {
      where.push('r.tanggal >= ?');
      args.push(options.from);
    }
    if (options.to) {
      where.push('r.tanggal <= ?');
      args.push(options.to);
    }
    if (options.q) {
      where.push("(rkb.blok_kode LIKE ? OR COALESCE(rk.nama,'') LIKE ? OR COALESCE(r.spk,'') LIKE ? OR COALESCE(r.migo,'') LIKE ?)");
      args.push(`%${options.q}%`, `%${options.q}%`, `%${options.q}%`, `%${options.q}%`);
    }

    const whereSql = where.join(' AND ');
    const agg = ydb
      .prepare(
        `SELECT COUNT(*) AS c, COALESCE(SUM(r.qty_une),0) AS q
         FROM realisasi r
         JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
         WHERE ${whereSql}`
      )
      .get(...args) as any;
    totalCount += Number(agg?.c ?? 0);
    totalQty += Number(agg?.q ?? 0);

    const rawRows = ydb
      .prepare(
        `SELECT r.*, rkb.blok_kode, rkb.barea_id, rkb.rkt, rkb.tabur, rk.nama AS rencana_nama
         FROM realisasi r
         JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
         WHERE ${whereSql}
         ORDER BY r.tanggal DESC, r.id DESC
         LIMIT 350`
      )
      .all(...args) as any[];

    for (const r of rawRows) {
      const b = bareaMap.get(Number(r.barea_id));
      const m = materialMap.get(Number(r.material_id));
      allRows.push({
        ...r,
        db_tahun: yr,
        barea_kode: b ? b.kode : '',
        barea_nama: b ? `${b.kode} — ${b.nama}` : '-',
        material_kode: m ? m.kode : '',
        material_nama: m ? m.nama : '-',
      });
    }
  }

  allRows.sort((a, b) => String(b.tanggal).localeCompare(String(a.tanggal)) || Number(b.id) - Number(a.id));
  return { rows: allRows.slice(0, 400), totalCount, totalQty, targetYears };
}

gudangAdminRouter.get(['/laporan', '/laporan/', '/laporan/index.php', '/laporan/realisasi', '/laporan/realisasi/', '/laporan/realisasi/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const ydb = gudangTahunDb(common.tahun);
  const { bareas } = getMasterLookups();

  const plans = ydb.prepare('SELECT id, nama FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id').all();
  const rencanaId = String(req.query.rencana_id || '').trim();
  const bareaId = String(req.query.barea_id || '').trim();
  const from = String(req.query.from || '').trim();
  const to = String(req.query.to || '').trim();
  const q = String(req.query.q || '').trim();
  const scope = String(req.query.scope || 'single').trim() === 'range' ? 'range' : 'single';

  const { rows, totalCount, totalQty } = queryRealisasiReport({
    tahun: common.tahun,
    scope,
    rencanaId,
    bareaId,
    from,
    to,
    q,
  });

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'realisasi',
    pageTitle: 'Laporan Realisasi Pekerjaan',
    plans,
    bareas,
    rencanaId,
    bareaId,
    from,
    to,
    q,
    scope,
    totalCount,
    totalQty,
    rows,
  });
});

gudangAdminRouter.get('/laporan/realisasi/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const scope = String(req.query.scope || 'single') === 'range' ? 'range' : 'single';
  const { rows } = queryRealisasiReport({
    tahun,
    scope,
    rencanaId: String(req.query.rencana_id || '').trim(),
    bareaId: String(req.query.barea_id || '').trim(),
    from: String(req.query.from || '').trim(),
    to: String(req.query.to || '').trim(),
    q: String(req.query.q || '').trim(),
  });

  const buf = await buildStyledWorkbookBuffer({
    sheetName: `Realisasi ${tahun}`,
    title: `LAPORAN REALISASI PEKERJAAN (${scope === 'range' ? `${gudangRangeTahun().mulai}-${gudangRangeTahun().selesai}` : tahun})`,
    columns: [
      { header: 'Tanggal', key: 'tanggal', width: 15, align: 'center' },
      { header: 'Rencana_Kerja', key: 'rencana_kerja', width: 20 },
      { header: 'Blok', key: 'blok', width: 14 },
      { header: 'BArea', key: 'barea', width: 14 },
      { header: 'Material', key: 'material', width: 22 },
      { header: 'Qty_UNE', key: 'qty_une', width: 12, numFmt: '#,##0.##', align: 'right' },
      { header: 'SPK', key: 'spk', width: 16 },
      { header: 'MIGO', key: 'migo', width: 16 },
      { header: 'Keterangan', key: 'keterangan', width: 24 },
      { header: 'Pengguna', key: 'pengguna', width: 14 },
    ],
    rows: rows.map((r) => ({
      tanggal: fmtDateOnly(r.tanggal),
      rencana_kerja: r.rencana_nama || '',
      blok: r.blok_kode || '',
      barea: r.barea_kode || '',
      material: r.material_nama || '',
      qty_une: Number(r.qty_une ?? 0),
      spk: r.spk || '',
      migo: r.migo || '',
      keterangan: r.keterangan || '',
      pengguna: r.user_name || '',
    })),
  });

  sendXlsx(res, `realisasi-${tahun}-template.xlsx`, buf);
});

gudangAdminRouter.post('/laporan/realisasi/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) realisasi terlebih dahulu.');
    return res.redirect(`/gudang/admin/laporan/realisasi/?tahun=${tahun}`);
  }
  try {
    const { rows } = await parseExcelUpload(req.file.buffer, ['tanggal', 'rencana_kerja', 'blok', 'qty_une', 'spk', 'migo', 'keterangan']);
    const ydb = gudangTahunDb(tahun);
    const findRkb = ydb.prepare(
      `SELECT rkb.id, rkb.rencana_id, rkb.material_id
       FROM rencana_kerja_blok rkb
       JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
       WHERE UPPER(rk.nama) = UPPER(?) AND UPPER(rkb.blok_kode) = UPPER(?) AND COALESCE(rkb.is_active,1)=1
       LIMIT 1`
    );
    const insReal = ydb.prepare(
      `INSERT INTO realisasi (rkb_id, tanggal, material_id, qty_une, spk, migo, keterangan, user_id, user_name, rencana_id)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );

    let inserted = 0;
    let skipped = 0;
    for (const row of rows) {
      const isoDate = parseFlexibleDateToIso(row.tanggal);
      const rencanaNama = String(row.rencana_kerja ?? row.rencana ?? '').trim();
      const blok = String(row.blok ?? '').trim();
      const qty = parseNumericCell(row.qty_une ?? row.qty);
      if (!isoDate || !rencanaNama || !blok || !(qty && qty > 0)) {
        skipped++;
        continue;
      }
      const rkb = findRkb.get(rencanaNama, blok) as any;
      if (!rkb) {
        skipped++;
        continue;
      }
      insReal.run(
        rkb.id,
        isoDate,
        rkb.material_id,
        qty,
        String(row.spk ?? '').trim(),
        String(row.migo ?? '').trim(),
        String(row.keterangan ?? '').trim() || null,
        user.id,
        user.username,
        rkb.rencana_id
      );
      inserted++;
    }
    logAktivitas(tahun, user, 'import', 'realisasi', `${inserted} rows`, `Import Excel Realisasi: ${inserted} masuk, ${skipped} dilewati`, req.ip || null);
    setFlash(req, 'success', `Import Realisasi selesai: ${inserted} baris ditambahkan${skipped ? `, ${skipped} dilewati (rencana/blok tidak cocok)` : ''}.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel Realisasi: ${err.message}`);
  }
  res.redirect(`/gudang/admin/laporan/realisasi/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/realisasi/delete', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id);
  if (id > 0) {
    gudangTahunDb(tahun).prepare('DELETE FROM realisasi WHERE id = ?').run(id);
    logAktivitas(tahun, user, 'delete', 'realisasi', String(id), 'Hapus catatan realisasi', req.ip || null);
    setFlash(req, 'success', 'Catatan realisasi berhasil dihapus.');
  }
  res.redirect(`/gudang/admin/laporan/realisasi/?tahun=${tahun}`);
});

// Classic Tracking Aktivitas — per Nama Rencana Kerja + Editable Monthly RKT + Excel Export/Import
function computeTrackingMonthIndex(isoDate: string, tahun: number, period: string): number {
  const m = String(isoDate || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return -1;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (period === '26-25') {
    // Cutoff 26 previous month to 25 current month
    let effYear = y;
    let effMonth = mo;
    if (d >= 26) {
      effMonth += 1;
      if (effMonth > 12) {
        effMonth = 1;
        effYear += 1;
      }
    }
    return effYear === tahun ? effMonth - 1 : -1;
  }
  return y === tahun ? mo - 1 : -1;
}

function getTrackingRencanaData(tahun: number) {
  const ydb = gudangTahunDb(tahun);
  const { materialMap } = getMasterLookups();
  const trackingPeriod = konfigurasiGet('gudang_tracking_period', '26-25') || '26-25';
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

  const allPlans = ydb
    .prepare('SELECT id, nama, doc_header, material_id FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id')
    .all() as Array<{ id: number; nama: string; doc_header: string | null; material_id: number | null }>;

  // Auto-seed tracking_rencana_kerja from active plans if empty
  let trackedIds = (
    ydb.prepare('SELECT rencana_id FROM tracking_rencana_kerja ORDER BY rencana_id').all() as Array<{ rencana_id: number }>
  ).map((r) => Number(r.rencana_id));

  if (trackedIds.length === 0 && allPlans.length > 0) {
    const ins = ydb.prepare('INSERT OR IGNORE INTO tracking_rencana_kerja (rencana_id) VALUES (?)');
    for (const p of allPlans) ins.run(p.id);
    trackedIds = allPlans.map((p) => Number(p.id));
  }

  const rktStmt = ydb.prepare('SELECT bulan, qty FROM tracking_rencana_kerja_rkt WHERE rencana_id = ? AND tahun = ?');
  const realStmt = ydb.prepare(
    `SELECT r.tanggal, r.qty_une
     FROM realisasi r
     JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
     WHERE rkb.rencana_id = ? AND r.qty_une IS NOT NULL`
  );
  const planTotalRktStmt = ydb.prepare(
    'SELECT COALESCE(SUM(rkt), 0) AS total_rkt FROM rencana_kerja_blok WHERE rencana_id = ? AND COALESCE(is_active,1)=1'
  );

  const planById = new Map<number, { id: number; nama: string; doc_header: string | null; material_id: number | null }>();
  for (const p of allPlans) planById.set(Number(p.id), p);

  const trackingItems = trackedIds
    .map((rid) => {
      const plan = planById.get(rid);
      if (!plan) return null;
      const mat = plan.material_id ? materialMap.get(Number(plan.material_id)) : undefined;
      const rktMonths = Array(12).fill(0);
      const realMonths = Array(12).fill(0);

      for (const r of rktStmt.all(rid, tahun) as Array<{ bulan: number; qty: number }>) {
        if (r.bulan >= 1 && r.bulan <= 12) rktMonths[r.bulan - 1] = Number(r.qty);
      }
      for (const r of realStmt.all(rid) as Array<{ tanggal: string; qty_une: number }>) {
        const idx = computeTrackingMonthIndex(r.tanggal, tahun, trackingPeriod);
        if (idx >= 0 && idx < 12) realMonths[idx] += Number(r.qty_une || 0);
      }

      const masterRktTotal = Number((planTotalRktStmt.get(rid) as any)?.total_rkt ?? 0);
      return {
        rencana_id: rid,
        rencana_nama: plan.nama,
        doc_header: plan.doc_header || '-',
        material_label: mat ? `${mat.kode} — ${mat.nama}` : '-',
        satuan: mat?.satuan || 'KG',
        master_rkt_total: masterRktTotal,
        rktMonths,
        realMonths,
        rktTotal: rktMonths.reduce((a, b) => a + b, 0),
        realTotal: realMonths.reduce((a, b) => a + b, 0),
      };
    })
    .filter(Boolean) as any[];

  const untrackedPlans = allPlans.filter((p) => !trackedIds.includes(Number(p.id)));
  return { trackingPeriod, months, trackingItems, allPlans, untrackedPlans };
}

gudangAdminRouter.get(['/laporan/tracking', '/laporan/tracking/', '/laporan/tracking/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const td = getTrackingRencanaData(common.tahun);

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'tracking',
    pageTitle: 'Tracking Aktivitas (Rencana Kerja)',
    ...td,
  });
});

gudangAdminRouter.post('/laporan/tracking/add-plan', (req, res) => {
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  if (rencanaId > 0) {
    gudangTahunDb(tahun).prepare('INSERT OR IGNORE INTO tracking_rencana_kerja (rencana_id) VALUES (?)').run(rencanaId);
    setFlash(req, 'success', 'Rencana kerja berhasil ditambahkan ke matriks tracking.');
  }
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/tracking/remove-plan', (req, res) => {
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  if (rencanaId > 0) {
    gudangTahunDb(tahun).prepare('DELETE FROM tracking_rencana_kerja WHERE rencana_id = ?').run(rencanaId);
    setFlash(req, 'success', 'Rencana kerja dikeluarkan dari daftar tracking.');
  }
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/tracking/save-rkt', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const rencanaId = Number(req.body.rencana_id || 0);
  if (!(rencanaId > 0)) {
    setFlash(req, 'error', 'Rencana kerja tidak valid.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  const upsert = ydb.prepare(
    `INSERT INTO tracking_rencana_kerja_rkt (rencana_id, tahun, bulan, qty, updated_at, updated_by)
     VALUES (?, ?, ?, ?, datetime('now'), ?)
     ON CONFLICT(rencana_id, tahun, bulan) DO UPDATE SET qty = excluded.qty, updated_at = datetime('now'), updated_by = excluded.updated_by`
  );

  for (let m = 1; m <= 12; m++) {
    const raw = req.body[`m_${m}`];
    const val = Number(raw);
    const qty = Number.isFinite(val) && val >= 0 ? val : 0;
    upsert.run(rencanaId, tahun, m, qty, user.username);
  }

  logAktivitas(tahun, user, 'update', 'tracking_rkt', String(rencanaId), `Simpan RKT bulanan tracking rencana #${rencanaId}`, req.ip || null);
  setFlash(req, 'success', 'Jumlah RKT bulanan berhasil disimpan.');
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.get('/laporan/tracking/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const { trackingItems, months } = getTrackingRencanaData(tahun);

  const cols: any[] = [
    { header: 'Nama_Rencana_Kerja', key: 'rencana_nama', width: 22 },
    { header: 'Metrik', key: 'metrik', width: 12 },
  ];
  months.forEach((m, idx) => {
    cols.push({ header: m, key: `m_${idx + 1}`, width: 11, numFmt: '#,##0.##', align: 'right' });
  });
  cols.push({ header: 'Total', key: 'total', width: 14, numFmt: '#,##0.##', align: 'right' });

  const excelRows: Array<Record<string, unknown>> = [];
  for (const tf of trackingItems) {
    const rktRow: Record<string, unknown> = { rencana_nama: tf.rencana_nama, metrik: 'RKT', total: tf.rktTotal };
    const realRow: Record<string, unknown> = { rencana_nama: tf.rencana_nama, metrik: 'Realisasi', total: tf.realTotal };
    for (let i = 0; i < 12; i++) {
      rktRow[`m_${i + 1}`] = tf.rktMonths[i];
      realRow[`m_${i + 1}`] = tf.realMonths[i];
    }
    excelRows.push(rktRow, realRow);
  }

  const buf = await buildStyledWorkbookBuffer({
    sheetName: `Tracking ${tahun}`,
    title: `TRACKING RENCANA KERJA BULANAN — TAHUN ${tahun}`,
    subtitle: `Diekspor pada ${fmtDateOnly(new Date().toISOString().slice(0, 10))} · Edit angka pada baris Metrik = "RKT" lalu impor kembali untuk memperbarui target RKT bulanan.`,
    columns: cols,
    rows: excelRows,
  });

  sendXlsx(res, `tracking-rencana-kerja-${tahun}-template.xlsx`, buf);
});

gudangAdminRouter.post('/laporan/tracking/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) Tracking terlebih dahulu.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }
  try {
    const monthKeys = ['jan', 'feb', 'mar', 'apr', 'mei', 'jun', 'jul', 'agu', 'sep', 'okt', 'nov', 'des'];
    const { rows } = await parseExcelUpload(req.file.buffer, ['nama_rencana_kerja', 'metrik', ...monthKeys]);
    const ydb = gudangTahunDb(tahun);
    const plans = ydb.prepare('SELECT id, nama FROM rencana_kerja WHERE COALESCE(is_active,1)=1').all() as Array<{ id: number; nama: string }>;
    const planByName = new Map<string, number>();
    for (const p of plans) planByName.set(p.nama.trim().toUpperCase(), Number(p.id));

    const insTrack = ydb.prepare('INSERT OR IGNORE INTO tracking_rencana_kerja (rencana_id) VALUES (?)');
    const upsert = ydb.prepare(
      `INSERT INTO tracking_rencana_kerja_rkt (rencana_id, tahun, bulan, qty, updated_at, updated_by)
       VALUES (?, ?, ?, ?, datetime('now'), ?)
       ON CONFLICT(rencana_id, tahun, bulan) DO UPDATE SET qty = excluded.qty, updated_at = datetime('now'), updated_by = excluded.updated_by`
    );

    let updatedPlans = 0;
    for (const row of rows) {
      const metrik = String(row.metrik ?? 'RKT').trim().toUpperCase();
      if (metrik && metrik !== 'RKT') continue;
      const planName = String(row.nama_rencana_kerja ?? row.rencana_kerja ?? '').trim().toUpperCase();
      const rid = planByName.get(planName);
      if (!rid) continue;
      insTrack.run(rid);
      for (let i = 0; i < 12; i++) {
        const val = parseNumericCell(row[monthKeys[i]] ?? row[`m_${i + 1}`]);
        if (val !== null && val >= 0) {
          upsert.run(rid, tahun, i + 1, val, user.username);
        }
      }
      updatedPlans++;
    }
    logAktivitas(tahun, user, 'import', 'tracking_rkt', `${updatedPlans} rencana`, 'Import Excel RKT Tracking', req.ip || null);
    setFlash(req, 'success', `Import Tracking RKT selesai: ${updatedPlans} rencana kerja diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor Excel Tracking: ${err.message}`);
  }
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.get(['/laporan/penggunaan_material', '/laporan/penggunaan_material/', '/laporan/penggunaan_material/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const ydb = gudangTahunDb(common.tahun);
  const { materialMap } = getMasterLookups();

  const planByMat = ydb
    .prepare('SELECT material_id, COALESCE(SUM(rkt),0) AS rkt, COALESCE(SUM(tabur),0) AS tabur FROM rencana_kerja_blok WHERE COALESCE(is_active,1)=1 GROUP BY material_id')
    .all() as Array<{ material_id: number; rkt: number; tabur: number }>;
  const realByMat = ydb
    .prepare('SELECT material_id, COALESCE(SUM(qty_une),0) AS real_qty FROM realisasi GROUP BY material_id')
    .all() as Array<{ material_id: number; real_qty: number }>;

  const map = new Map<number, { rkt: number; tabur: number; real: number }>();
  for (const r of planByMat) {
    map.set(Number(r.material_id), { rkt: Number(r.rkt), tabur: Number(r.tabur), real: 0 });
  }
  for (const r of realByMat) {
    const prev = map.get(Number(r.material_id)) ?? { rkt: 0, tabur: 0, real: 0 };
    prev.real = Number(r.real_qty);
    map.set(Number(r.material_id), prev);
  }

  const rows = Array.from(map.entries()).map(([mid, v]) => {
    const m = materialMap.get(mid);
    return {
      material_kode: m?.kode ?? `#${mid}`,
      material_nama: m?.nama ?? 'Material',
      jenis: m?.jenis ?? '',
      satuan: m?.satuan ?? '',
      total_rkt: v.rkt,
      total_tabur: v.tabur,
      total_real: v.real,
    };
  });

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'penggunaan_material',
    pageTitle: 'Laporan Penggunaan Material',
    rows,
  });
});

gudangAdminRouter.get(['/laporan/stok', '/laporan/stok/', '/laporan/stok/index.php', '/laporan/stok/rencana.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const ydb = gudangTahunDb(common.tahun);
  const { materialMap } = getMasterLookups();

  const stockByMat = new Map<number, number>();
  for (const r of ydb.prepare("SELECT material_id, COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END),0) AS saldo FROM material_stock_ledger GROUP BY material_id").all() as Array<{ material_id: number; saldo: number }>) {
    stockByMat.set(Number(r.material_id), Number(r.saldo));
  }

  const plans = ydb
    .prepare(
      `SELECT rk.id, rk.nama, rk.material_id,
              COALESCE((SELECT SUM(rkt) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1), 0) AS total_rkt,
              COALESCE((SELECT SUM(tabur) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1), 0) AS total_tabur,
              COALESCE((SELECT SUM(r.qty_une) FROM realisasi r JOIN rencana_kerja_blok b ON b.id = r.rkb_id WHERE b.rencana_id = rk.id), 0) AS total_real
       FROM rencana_kerja rk
       WHERE COALESCE(rk.is_active,1)=1
       ORDER BY rk.id`
    )
    .all() as any[];

  const rows = plans.map((p) => {
    const m = materialMap.get(Number(p.material_id));
    return {
      rencana_nama: p.nama,
      material_nama: m ? `${m.kode} — ${m.nama}` : '-',
      satuan: m?.satuan ?? '',
      total_rkt: Number(p.total_rkt),
      total_tabur: Number(p.total_tabur),
      total_real: Number(p.total_real),
      stok_saldo: stockByMat.get(Number(p.material_id)) ?? 0,
    };
  });

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'stok_rencana',
    pageTitle: 'Laporan Stok Rencana',
    rows,
  });
});

gudangAdminRouter.get(['/laporan/transaksi', '/laporan/transaksi/', '/laporan/transaksi/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const ydb = gudangTahunDb(common.tahun);
  const { slocMap, materialMap } = getMasterLookups();

  const rows = (ydb.prepare('SELECT * FROM material_stock_ledger ORDER BY id DESC LIMIT 300').all() as any[]).map((r) => ({
    ...r,
    sloc_kode: slocMap.get(Number(r.sloc_id))?.kode ?? `#${r.sloc_id}`,
    material_nama: materialMap.get(Number(r.material_id))?.nama ?? `#${r.material_id}`,
  }));

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'transaksi',
    pageTitle: 'Laporan Pergerakan Barang',
    rows,
  });
});

// ============================================================================
// 9. Administrasi / Control (User · Basis Data [Tambah + Digunakan + Rentang] · Backup · Arsip · Konfigurasi [Format Tanggal Global])
// ============================================================================
gudangAdminRouter.get(['/control/user', '/control/user/', '/control/user/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'control');
  const { bareas, bareaMap } = getMasterLookups();
  const rawUsers = usersDb()
    .prepare("SELECT id, username, role, is_active, last_login FROM users ORDER BY CASE role WHEN 'admin' THEN 0 ELSE 1 END, username COLLATE NOCASE")
    .all() as any[];
  const bareaLinks = gudangDb().prepare('SELECT user_id, barea_id FROM gudang_user_barea').all() as Array<{ user_id: number; barea_id: number }>;

  const gudangUsers = rawUsers.map((u) => {
    const barea_items = bareaLinks
      .filter((l) => Number(l.user_id) === Number(u.id))
      .map((l) => {
        const b = bareaMap.get(Number(l.barea_id));
        return { id: Number(l.barea_id), label: b ? `${b.kode} — ${b.nama}` : `#${l.barea_id}` };
      });
    return { ...u, barea_items };
  });

  res.render('gudang/admin/control', { ...common, section: 'user', pageTitle: 'Kelola Pengguna', gudangUsers, bareas });
});

gudangAdminRouter.post('/control/user/create', (req, res) => {
  const adminUser = res.locals.user as AppUser;
  const username = String(req.body.username || '').trim();
  const password = String(req.body.password || '');
  const role = req.body.role === 'admin' ? 'admin' : 'user';
  const bareaId = Number(req.body.barea_id || 0);

  if (!username || username.length < 3 || password.length < 4) {
    setFlash(req, 'error', 'Username minimal 3 karakter dan password minimal 4 karakter.');
    return res.redirect('/gudang/admin/control/user/');
  }

  try {
    const info = usersDb()
      .prepare("INSERT INTO users (username, password_hash, role, department, is_active, created_by) VALUES (?, ?, ?, 'gudang', 1, ?)")
      .run(username, hashPassword(password), role, adminUser.id);
    const newId = Number(info.lastInsertRowid);
    if (bareaId > 0) {
      gudangDb().prepare('INSERT OR IGNORE INTO gudang_user_barea (user_id, barea_id) VALUES (?, ?)').run(newId, bareaId);
    }
    logAktivitas(resolveTahun(req.session.tahun), adminUser, 'create', 'user', username, `Tambah ${role} baru`, req.ip || null);
    setFlash(req, 'success', `User ${username} (${role}) berhasil ditambahkan.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menambahkan user: ${err.message}`);
  }
  res.redirect('/gudang/admin/control/user/');
});

gudangAdminRouter.post('/control/user/update', (req, res) => {
  const adminUser = res.locals.user as AppUser;
  const userId = Number(req.body.user_id || 0);
  const username = String(req.body.username || '').trim();
  const password = String(req.body.password || '');
  const role = userId === adminUser.id ? 'admin' : (req.body.role === 'admin' ? 'admin' : 'user');
  const isActive = userId === adminUser.id ? 1 : (String(req.body.is_active) === '0' ? 0 : 1);

  if (!(userId > 0) || !username || username.length < 3) {
    setFlash(req, 'error', 'Data user tidak valid.');
    return res.redirect('/gudang/admin/control/user/');
  }
  if (password && password.length < 4) {
    setFlash(req, 'error', 'Password baru minimal 4 karakter.');
    return res.redirect('/gudang/admin/control/user/');
  }

  try {
    if (password) {
      usersDb()
        .prepare('UPDATE users SET username = ?, password_hash = ?, role = ?, is_active = ? WHERE id = ?')
        .run(username, hashPassword(password), role, isActive, userId);
    } else {
      usersDb()
        .prepare('UPDATE users SET username = ?, role = ?, is_active = ? WHERE id = ?')
        .run(username, role, isActive, userId);
    }
    logAktivitas(resolveTahun(req.session.tahun), adminUser, 'update', 'user', username, `Perbarui user #${userId}`, req.ip || null);
    setFlash(req, 'success', `User ${username} berhasil diperbarui.`);
  } catch (err: any) {
    setFlash(req, 'error', `Gagal memperbarui user: ${err.message}`);
  }
  res.redirect('/gudang/admin/control/user/');
});

gudangAdminRouter.post('/control/user/delete', (req, res) => {
  const adminUser = res.locals.user as AppUser;
  const userId = Number(req.body.user_id || 0);
  if (!(userId > 0) || userId === adminUser.id) {
    setFlash(req, 'error', 'Tidak dapat menghapus akun Anda sendiri.');
    return res.redirect('/gudang/admin/control/user/');
  }
  try {
    gudangDb().prepare('DELETE FROM gudang_user_barea WHERE user_id = ?').run(userId);
    usersDb().prepare('DELETE FROM users WHERE id = ?').run(userId);
    logAktivitas(resolveTahun(req.session.tahun), adminUser, 'delete', 'user', String(userId), 'Hapus akun user', req.ip || null);
    setFlash(req, 'success', 'User berhasil dihapus.');
  } catch (err: any) {
    setFlash(req, 'error', `Gagal menghapus user: ${err.message}`);
  }
  res.redirect('/gudang/admin/control/user/');
});

gudangAdminRouter.post('/control/user/assign-barea', (req, res) => {
  const userId = Number(req.body.user_id);
  const bareaId = Number(req.body.barea_id);
  if (userId > 0 && bareaId > 0) {
    gudangDb().prepare('INSERT OR IGNORE INTO gudang_user_barea (user_id, barea_id) VALUES (?, ?)').run(userId, bareaId);
    setFlash(req, 'success', 'Penugasan BArea berhasil ditambahkan.');
  }
  res.redirect('/gudang/admin/control/user/');
});

gudangAdminRouter.post('/control/user/remove-barea', (req, res) => {
  const userId = Number(req.body.user_id);
  const bareaId = Number(req.body.barea_id);
  if (userId > 0 && bareaId > 0) {
    gudangDb().prepare('DELETE FROM gudang_user_barea WHERE user_id = ? AND barea_id = ?').run(userId, bareaId);
    setFlash(req, 'success', 'BArea berhasil dilepas dari user.');
  }
  res.redirect('/gudang/admin/control/user/');
});

gudangAdminRouter.get(['/control/database', '/control/database/', '/control/database/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'control');
  const range = gudangRangeTahun();
  const existingDbYears = listExistingDbYears();
  const activeDbYear = getActiveDbYear();
  const dbFiles: Array<{ name: string; relPath: string; sizeKb: string; mtime: string }> = [];

  const scan = (dir: string) => {
    if (!fs.existsSync(dir)) return;
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) scan(full);
      else if (entry.name.endsWith('.sqlite')) {
        const st = fs.statSync(full);
        dbFiles.push({
          name: entry.name,
          relPath: path.relative(process.cwd(), full),
          sizeKb: (st.size / 1024).toFixed(1),
          mtime: st.mtime.toISOString().slice(0, 19).replace('T', ' '),
        });
      }
    }
  };
  scan(DATA_DIR);

  res.render('gudang/admin/control', {
    ...common,
    section: 'database',
    pageTitle: 'Basis Data',
    range,
    existingDbYears,
    activeDbYear,
    dbFiles,
  });
});

gudangAdminRouter.post('/control/database/create', (req, res) => {
  const user = res.locals.user as AppUser;
  const newYear = Number(req.body.new_year);
  if (!Number.isInteger(newYear) || newYear < 2020 || newYear > 2099) {
    setFlash(req, 'error', 'Tahun database harus antara 2020 hingga 2099.');
    return res.redirect('/gudang/admin/control/database/');
  }

  try {
    const result = createYearDatabase(newYear);
    const curRange = gudangRangeTahun();
    if (newYear < curRange.mulai) konfigurasiSet('gudang_range_mulai', String(newYear), user.id);
    if (newYear > curRange.selesai) konfigurasiSet('gudang_range_selesai', String(newYear), user.id);
    if (String(req.body.set_as_active || '') === '1') {
      setActiveDbYear(newYear, user.id);
      req.session.tahun = newYear;
    }
    logAktivitas(resolveTahun(req.session.tahun), user, 'create', 'database', `gudang-${newYear}.sqlite`, 'Tambah database tahun baru', req.ip || null);
    setFlash(
      req,
      'success',
      result.created
        ? `Database baru gudang-${newYear}.sqlite berhasil dibuat dengan skema lengkap.`
        : `Database gudang-${newYear}.sqlite sudah tersedia dan skemanya telah diverifikasi.`
    );
  } catch (err: any) {
    setFlash(req, 'error', `Gagal membuat database tahun ${newYear}: ${err.message}`);
  }
  res.redirect('/gudang/admin/control/database/');
});

gudangAdminRouter.post(['/control/database/settings', '/control/database/range.php'], (req, res) => {
  const user = res.locals.user as AppUser;
  const activeYear = Number(req.body.active_year || getActiveDbYear());
  const mulai = Number(req.body.mulai);
  const selesai = Number(req.body.selesai);

  if (!Number.isInteger(activeYear) || activeYear < 2020 || activeYear > 2099) {
    setFlash(req, 'error', 'Database yang digunakan tidak valid.');
    return res.redirect('/gudang/admin/control/database/');
  }
  if (!Number.isInteger(mulai) || !Number.isInteger(selesai) || mulai < 2020 || selesai < mulai || selesai > 2099) {
    setFlash(req, 'error', 'Rentang tahun pencarian tidak valid (Tahun Mulai <= Tahun Selesai).');
    return res.redirect('/gudang/admin/control/database/');
  }

  createYearDatabase(activeYear);
  setActiveDbYear(activeYear, user.id);
  konfigurasiSet('gudang_range_mulai', String(mulai), user.id);
  konfigurasiSet('gudang_range_selesai', String(selesai), user.id);
  req.session.tahun = activeYear;

  logAktivitas(activeYear, user, 'update', 'database_config', `active=${activeYear}`, `Digunakan: ${activeYear}, Rentang Data: ${mulai}-${selesai}`, req.ip || null);
  setFlash(req, 'success', `Pengaturan Basis Data disimpan · Digunakan (Tulis): ${activeYear}, Rentang Data (Cari): ${mulai}–${selesai}.`);
  res.redirect('/gudang/admin/control/database/');
});

gudangAdminRouter.get(['/control/backup', '/control/backup/', '/control/backup/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'control');
  const backups: Array<{ name: string; sizeKb: string; mtime: string }> = [];
  if (fs.existsSync(BACKUP_DIR)) {
    for (const name of fs.readdirSync(BACKUP_DIR).sort().reverse()) {
      if (!name.endsWith('.sqlite')) continue;
      const st = fs.statSync(path.join(BACKUP_DIR, name));
      backups.push({
        name,
        sizeKb: (st.size / 1024).toFixed(1),
        mtime: st.mtime.toISOString().slice(0, 19).replace('T', ' '),
      });
    }
  }
  res.render('gudang/admin/control', { ...common, section: 'backup', pageTitle: 'Cadangan Data', backups });
});

gudangAdminRouter.post('/control/backup/create', (req, res) => {
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const srcFile = path.join(DATA_DIR, 'gudang', String(tahun), `gudang-${tahun}.sqlite`);
  if (fs.existsSync(srcFile)) {
    if (!fs.existsSync(BACKUP_DIR)) fs.mkdirSync(BACKUP_DIR, { recursive: true });
    const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
    const dst = path.join(BACKUP_DIR, `gudang-${tahun}-BACKUP-${stamp}.sqlite`);
    fs.copyFileSync(srcFile, dst);
    setFlash(req, 'success', `Backup berhasil dibuat di data/backups/: ${path.basename(dst)}`);
  } else {
    setFlash(req, 'error', 'Database tahun tidak ditemukan.');
  }
  res.redirect('/gudang/admin/control/backup/');
});

gudangAdminRouter.get(['/control/arsip', '/control/arsip/', '/control/arsip/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'control');
  const archiveRows = availableYears().map((y) => {
    const db = gudangTahunDb(y);
    const plans = Number((db.prepare('SELECT COUNT(*) AS c FROM rencana_kerja WHERE COALESCE(is_active,1)=1').get() as any)?.c ?? 0);
    const realisasi = Number((db.prepare('SELECT COUNT(*) AS c FROM realisasi').get() as any)?.c ?? 0);
    return { tahun: y, plans, realisasi };
  });
  res.render('gudang/admin/control', { ...common, section: 'arsip', pageTitle: 'Arsip Tahun', archiveRows });
});

gudangAdminRouter.get(['/control/konfigurasi', '/control/konfigurasi/', '/control/konfigurasi/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'control');
  const datePattern = getDateFormatPattern();
  const configs = {
    gudang_tracking_period: konfigurasiGet('gudang_tracking_period', '26-25') || '26-25',
    gudang_realisasi_compare_mode: konfigurasiGet('gudang_realisasi_compare_mode', 'both') || 'both',
    gudang_date_format: datePattern,
    gudang_date_sample: fmtDateOnly('2026-12-19', datePattern),
  };
  res.render('gudang/admin/control', { ...common, section: 'konfigurasi', pageTitle: 'Konfigurasi Sistem', configs });
});

gudangAdminRouter.post('/control/konfigurasi/save', (req, res) => {
  const user = res.locals.user as AppUser;
  const period = req.body.gudang_tracking_period === 'calendar' ? 'calendar' : '26-25';
  const compare = ['rkt', 'tabur', 'both'].includes(req.body.gudang_realisasi_compare_mode)
    ? req.body.gudang_realisasi_compare_mode
    : 'both';
  const rawDateInput = String(req.body.gudang_date_format || '').trim();
  const normalizedFormat = normalizeDateFormatInput(rawDateInput);

  konfigurasiSet('gudang_tracking_period', period, user.id);
  konfigurasiSet('gudang_realisasi_compare_mode', compare, user.id);
  konfigurasiSet('gudang_date_format', normalizedFormat, user.id);

  const preview = fmtDateOnly('2026-12-19', normalizedFormat);
  logAktivitas(resolveTahun(req.session.tahun), user, 'update', 'konfigurasi', normalizedFormat, `Format tanggal global: ${normalizedFormat} (${preview})`, req.ip || null);
  setFlash(req, 'success', `Konfigurasi disimpan. Format tanggal global aktif: ${normalizedFormat} (contoh: ${preview}).`);
  res.redirect('/gudang/admin/control/konfigurasi/');
});

// ============================================================================
// 10. Riwayat Aktivitas
// ============================================================================
gudangAdminRouter.get(['/aktivitas', '/aktivitas/', '/aktivitas/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'aktivitas');
  const q = String(req.query.q || '').trim();
  const ydb = gudangTahunDb(common.tahun);
  const rows = q
    ? ydb
        .prepare("SELECT * FROM aktivitas WHERE user_name LIKE ? OR modul LIKE ? OR aksi LIKE ? OR COALESCE(detail,'') LIKE ? ORDER BY id DESC LIMIT 200")
        .all(`%${q}%`, `%${q}%`, `%${q}%`, `%${q}%`)
    : ydb.prepare('SELECT * FROM aktivitas ORDER BY id DESC LIMIT 200').all();

  res.render('gudang/admin/aktivitas', { ...common, rows, q });
});
