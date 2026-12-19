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
  buildStokPersediaanWorkbookBuffer,
  buildStyledWorkbookBuffer,
  buildTrackingMatrixWorkbookBuffer,
  parseExcelUpload,
  parseMultiMaterialItems,
  parseNumericCell,
  parseSapStockUpload,
  parseTrackingRktUpload,
  type StokReportColumnUser,
  type StokReportRowData,
} from '../excelHelper.ts';
import {
  DEFAULT_PAGE_SIZE,
  buildPagination,
  buildQueryBaseUrl,
  paginateArray,
} from '../pagination.ts';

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
function queryMasterBlokPage(
  filters: { q: string; bareaId: string; slocId: string; tahunTanam: string },
  offset: number,
  limit: number
) {
  const { bareaMap, slocMap } = getMasterLookups();
  const gdb = gudangDb();
  const where: string[] = ['COALESCE(is_active,1)=1'];
  const args: any[] = [];
  if (filters.q) {
    where.push("(blok LIKE ? OR COALESCE(wbs_plant,'') LIKE ? OR COALESCE(plant,'') LIKE ? OR COALESCE(keterangan,'') LIKE ?)");
    args.push(`%${filters.q}%`, `%${filters.q}%`, `%${filters.q}%`, `%${filters.q}%`);
  }
  if (filters.bareaId && /^\d+$/.test(filters.bareaId)) {
    where.push('barea_id = ?');
    args.push(Number(filters.bareaId));
  }
  if (filters.slocId && /^\d+$/.test(filters.slocId)) {
    where.push('sloc_id = ?');
    args.push(Number(filters.slocId));
  }
  if (filters.tahunTanam && /^\d{4}$/.test(filters.tahunTanam)) {
    where.push('tahun_tanam = ?');
    args.push(Number(filters.tahunTanam));
  }

  const whereSql = where.join(' AND ');
  const totalCount = Number((gdb.prepare(`SELECT COUNT(*) AS c FROM blok WHERE ${whereSql}`).get(...args) as any)?.c ?? 0);
  const safeLimit = Math.min(200, Math.max(1, limit));
  const safeOffset = Math.max(0, offset);
  const rawRows = gdb
    .prepare(`SELECT * FROM blok WHERE ${whereSql} ORDER BY blok COLLATE NOCASE LIMIT ? OFFSET ?`)
    .all(...args, safeLimit, safeOffset) as any[];

  const rows = rawRows.map((r) => {
    const b = bareaMap.get(Number(r.barea_id));
    const s = slocMap.get(Number(r.sloc_id));
    return { ...r, barea_nama: b ? `${b.kode} — ${b.nama}` : '-', sloc_kode: s ? s.kode : '-' };
  });

  return { rows, totalCount };
}

gudangAdminRouter.get(['/master/blok', '/master/blok/', '/master/blok/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'master');
  const { bareas, slocs } = getMasterLookups();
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

  const requestedPage = Math.max(1, Math.floor(Number(req.query.page) || 1));
  const baseUrl = buildQueryBaseUrl('/gudang/admin/master/blok/', {
    q,
    barea_id: bareaId,
    sloc_id: slocId,
    tahun_tanam: tahunTanam,
  });
  let pageData = queryMasterBlokPage(
    { q, bareaId, slocId, tahunTanam },
    (requestedPage - 1) * DEFAULT_PAGE_SIZE,
    DEFAULT_PAGE_SIZE
  );
  const pagination = buildPagination(pageData.totalCount, requestedPage, baseUrl);
  if (pagination.page !== requestedPage) {
    pageData = queryMasterBlokPage({ q, bareaId, slocId, tahunTanam }, pagination.offset, pagination.pageSize);
  }

  res.render('gudang/admin/blok', {
    ...common,
    rows: pageData.rows,
    totalCount: pageData.totalCount,
    pagination,
    bareas,
    slocs,
    tahunTanamList,
    q,
    bareaId,
    slocId,
    tahunTanam,
  });
});

gudangAdminRouter.get('/master/blok/chunk', (req, res) => {
  const q = String(req.query.q || '').trim();
  const bareaId = String(req.query.barea_id || '').trim();
  const slocId = String(req.query.sloc_id || '').trim();
  const tahunTanam = String(req.query.tahun_tanam || '').trim();
  const offset = Math.max(0, Number(req.query.offset || 0));
  const limit = Math.min(200, Math.max(1, Number(req.query.limit || 50)));
  const { rows, totalCount } = queryMasterBlokPage({ q, bareaId, slocId, tahunTanam }, offset, limit);
  res.json({ rows, totalCount, offset, limit });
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

  const allRows = gdb
    .prepare(
      `SELECT m.*, COALESCE(s.singkatan, '') AS satuan_singkatan
       FROM material m
       LEFT JOIN satuan s ON s.id = m.satuan_id
       WHERE ${where.join(' AND ')}
       ORDER BY m.kode COLLATE NOCASE`
    )
    .all(...args);

  const baseUrl = buildQueryBaseUrl('/gudang/admin/master/material/', { q, jenis });
  const { rows, pagination } = paginateArray(allRows, req.query.page, baseUrl);

  res.render('gudang/admin/material', {
    ...common,
    rows,
    totalCount: allRows.length,
    pagination,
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
  let totalSelectedBloks = 0;
  let blokPagination: ReturnType<typeof buildPagination> | null = null;
  if (selectedPlan) {
    totalSelectedBloks = Number(
      (
        ydb
          .prepare('SELECT COUNT(*) AS c FROM rencana_kerja_blok WHERE rencana_id = ? AND COALESCE(is_active,1)=1')
          .get(selectedPlan.id) as any
      )?.c ?? 0
    );
    const blokBaseUrl = buildQueryBaseUrl('/gudang/admin/master/rencana_kerja/', {
      tahun: common.tahun,
      id: selectedPlan.id,
    });
    blokPagination = buildPagination(totalSelectedBloks, req.query.blok_page, blokBaseUrl, 'blok_page');
    const rawBloks = ydb
      .prepare(
        `SELECT rkb.*,
                COALESCE((SELECT SUM(r.qty_une) FROM realisasi r WHERE r.rkb_id = rkb.id), 0) AS realisasi_qty
         FROM rencana_kerja_blok rkb
         WHERE rkb.rencana_id = ? AND COALESCE(rkb.is_active,1)=1
         ORDER BY rkb.blok_kode COLLATE NOCASE
         LIMIT ? OFFSET ?`
      )
      .all(selectedPlan.id, blokPagination.pageSize, blokPagination.offset) as any[];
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
    totalSelectedBloks,
    blokPagination,
    editPlan,
    dosisKodeTable: DOSIS_KODE_AKTIVITAS_TABLE,
  });
});

gudangAdminRouter.get('/master/rencana_kerja/bloks-chunk', (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const rencanaId = Number(req.query.id || 0);
  const offset = Math.max(0, Number(req.query.offset || 0));
  const limit = Math.min(200, Math.max(1, Number(req.query.limit || 50)));
  if (!(rencanaId > 0)) return res.json({ rows: [], totalCount: 0, offset, limit });
  const ydb = gudangTahunDb(tahun);
  const { bareaMap, slocMap } = getMasterLookups();
  const totalCount = Number(
    (ydb.prepare('SELECT COUNT(*) AS c FROM rencana_kerja_blok WHERE rencana_id = ? AND COALESCE(is_active,1)=1').get(rencanaId) as any)?.c ?? 0
  );
  const rawBloks = ydb
    .prepare(
      `SELECT rkb.*,
              COALESCE((SELECT SUM(r.qty_une) FROM realisasi r WHERE r.rkb_id = rkb.id), 0) AS realisasi_qty
       FROM rencana_kerja_blok rkb
       WHERE rkb.rencana_id = ? AND COALESCE(rkb.is_active,1)=1
       ORDER BY rkb.blok_kode COLLATE NOCASE
       LIMIT ? OFFSET ?`
    )
    .all(rencanaId, limit, offset) as any[];
  const rows = rawBloks.map((b) => {
    const ba = bareaMap.get(Number(b.barea_id));
    const sl = slocMap.get(Number(b.sloc_id));
    return {
      ...b,
      barea_nama: ba ? `${ba.kode} — ${ba.nama}` : '-',
      sloc_kode: sl ? sl.kode : '-',
    };
  });
  res.json({ rows, totalCount, offset, limit });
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
function queryMergedSpkMigoRows(
  tahun: number,
  filters: {
    rencanaId: string;
    bareaId: string;
    from: string;
    to: string;
    status: string;
    q: string;
  },
  pagination?: { offset: number; limit: number }
) {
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

  const whereSql = where.join(' AND ');
  const agg = ydb
    .prepare(
      `SELECT COUNT(*) AS total_count,
              COALESCE(SUM(r.qty_une), 0) AS total_qty,
              COALESCE(SUM(CASE WHEN COALESCE(TRIM(r.spk), '') != '' THEN 1 ELSE 0 END), 0) AS spk_filled,
              COALESCE(SUM(CASE WHEN COALESCE(TRIM(r.migo), '') != '' THEN 1 ELSE 0 END), 0) AS migo_filled,
              COALESCE(SUM(CASE WHEN COALESCE(ml.is_locked, 0) = 1 THEN 1 ELSE 0 END), 0) AS locked_count
       FROM realisasi r
       JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
       LEFT JOIN migo_locks ml ON ml.realisasi_id = r.id
       WHERE ${whereSql}`
    )
    .get(...args) as any;

  const limitSql = pagination ? 'LIMIT ? OFFSET ?' : '';
  const queryArgs = pagination ? [...args, Math.min(200, Math.max(1, pagination.limit)), Math.max(0, pagination.offset)] : args;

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
       WHERE ${whereSql}
       ORDER BY r.tanggal DESC, r.id DESC
       ${limitSql}`
    )
    .all(...queryArgs) as any[];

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

  return {
    rows,
    rules,
    totalCount: Number(agg?.total_count ?? rows.length),
    totalQty: Number(agg?.total_qty ?? 0),
    spkFilledCount: Number(agg?.spk_filled ?? 0),
    migoFilledCount: Number(agg?.migo_filled ?? 0),
    lockedCount: Number(agg?.locked_count ?? 0),
  };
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
  const requestedPage = Math.max(1, Math.floor(Number(req.query.page) || 1));
  const filters = { rencanaId, bareaId, from, to, status, q };
  let result = queryMergedSpkMigoRows(common.tahun, filters, {
    offset: (requestedPage - 1) * DEFAULT_PAGE_SIZE,
    limit: DEFAULT_PAGE_SIZE,
  });
  const baseUrl = buildQueryBaseUrl('/gudang/admin/master/spk_migo/', {
    tahun: common.tahun,
    rencana_id: rencanaId,
    barea_id: bareaId,
    from,
    to,
    status,
    q,
  });
  const pagination = buildPagination(result.totalCount, requestedPage, baseUrl);
  if (pagination.page !== requestedPage) {
    result = queryMergedSpkMigoRows(common.tahun, filters, {
      offset: pagination.offset,
      limit: pagination.pageSize,
    });
  }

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
    rows: result.rows,
    totalCount: result.totalCount,
    pagination,
    migoRules: result.rules,
    totalQty: result.totalQty,
    spkFilledCount: result.spkFilledCount,
    migoFilledCount: result.migoFilledCount,
    lockedCount: result.lockedCount,
  });
});

gudangAdminRouter.get('/master/spk_migo/chunk', (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const filters = {
    rencanaId: String(req.query.rencana_id || '').trim(),
    bareaId: String(req.query.barea_id || '').trim(),
    from: String(req.query.from || '').trim(),
    to: String(req.query.to || '').trim(),
    status: String(req.query.status || '').trim(),
    q: String(req.query.q || '').trim(),
  };
  const offset = Math.max(0, Number(req.query.offset || 0));
  const limit = Math.min(200, Math.max(1, Number(req.query.limit || 50)));
  const { rows, totalCount } = queryMergedSpkMigoRows(tahun, filters, { offset, limit });
  res.json({ rows, totalCount, offset, limit });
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
// 6. Stok & Persediaan (Format Laporan Bulanan Excel + Import STOK SAP)
// ============================================================================
function formatUserColumnLabel(username: string): string {
  const u = username.trim().toLowerCase();
  const divM = u.match(/^div(?:isi)?[_\s-]*(\d+)$/);
  if (divM) return divM[1];
  const plsM = u.match(/^(?:pls|plasma)[_\s-]*(\d+)$/);
  if (plsM) return `P${plsM[1]}`;
  return username.toUpperCase();
}

function userColumnSortKey(label: string): [number, number, string] {
  if (/^\d+$/.test(label)) return [0, Number(label), label];
  const pm = label.match(/^P(\d+)$/i);
  if (pm) return [1, Number(pm[1]), label];
  return [2, 0, label];
}

function buildStokPersediaanReport(
  tahun: number,
  filters: { jenis: string; q: string; month: string }
) {
  const ydb = gudangTahunDb(tahun);
  const gdb = gudangDb();
  const { slocs, materials } = getMasterLookups();

  // Map SLOCs by code
  const mainCampSloc = slocs.find((s) => s.kode.toUpperCase() === 'RM20') || null;
  const asikieSloc = slocs.find((s) => s.kode.toUpperCase() === 'RM10') || null;
  const mainCampSlocId = mainCampSloc ? Number(mainCampSloc.id) : 0;
  const asikieSlocId = asikieSloc ? Number(asikieSloc.id) : 0;

  // Map every active non-admin user to their SLOC(s) via gudang_user_barea -> barea_sloc
  const allUsers = usersDb()
    .prepare('SELECT id, username, role FROM users WHERE is_active = 1 ORDER BY id')
    .all() as Array<{ id: number; username: string; role: string }>;

  const userBareaRows = gdb
    .prepare('SELECT user_id, barea_id FROM gudang_user_barea')
    .all() as Array<{ user_id: number; barea_id: number }>;
  const bareaSlocRows = gdb
    .prepare('SELECT barea_id, sloc_id FROM barea_sloc WHERE COALESCE(is_active,1)=1')
    .all() as Array<{ barea_id: number; sloc_id: number }>;

  const bareaToSlocs = new Map<number, number[]>();
  for (const r of bareaSlocRows) {
    const arr = bareaToSlocs.get(Number(r.barea_id)) || [];
    arr.push(Number(r.sloc_id));
    bareaToSlocs.set(Number(r.barea_id), arr);
  }
  const slocById = new Map<number, { id: number; kode: string; nama: string }>();
  for (const s of slocs) slocById.set(Number(s.id), s);

  const userColumnsRaw: Array<StokReportColumnUser & { user_id: number; sloc_ids: number[] }> = [];
  for (const u of allUsers) {
    if (u.role === 'admin') continue;
    const bIds = userBareaRows.filter((ub) => Number(ub.user_id) === Number(u.id)).map((ub) => Number(ub.barea_id));
    const sIdsSet = new Set<number>();
    for (const bid of bIds) {
      for (const sid of bareaToSlocs.get(bid) || []) {
        if (sid !== mainCampSlocId && sid !== asikieSlocId) {
          sIdsSet.add(sid);
        }
      }
    }
    const sIds = Array.from(sIdsSet);
    if (sIds.length === 0) continue; // Skip users bound strictly to Asikie (RM10) or Main Camp (RM20)
    const primarySloc = slocById.get(sIds[0]);
    userColumnsRaw.push({
      user_id: Number(u.id),
      username: u.username,
      label: formatUserColumnLabel(u.username),
      sloc_kode: primarySloc?.kode || '',
      sloc_ids: sIds,
    });
  }

  userColumnsRaw.sort((a, b) => {
    const ka = userColumnSortKey(a.label);
    const kb = userColumnSortKey(b.label);
    return ka[0] - kb[0] || ka[1] - kb[1] || ka[2].localeCompare(kb[2]);
  });

  // Ledger saldo by (material_id, sloc_id)
  const ledgerRows = ydb
    .prepare(
      `SELECT material_id, sloc_id,
              COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
       FROM material_stock_ledger
       GROUP BY material_id, sloc_id`
    )
    .all() as Array<{ material_id: number; sloc_id: number; saldo: number }>;

  const saldoMap = new Map<string, number>();
  for (const r of ledgerRows) {
    saldoMap.set(`${Number(r.material_id)}:${Number(r.sloc_id)}`, Number(r.saldo || 0));
  }

  // Realisasi total & SKPB Belum (un-MIGO'd realisasi) per material_id
  const realWhere = ['r.qty_une IS NOT NULL'];
  const realArgs: any[] = [];
  if (filters.month && /^\d{4}-\d{2}$/.test(filters.month)) {
    realWhere.push('r.tanggal LIKE ?');
    realArgs.push(`${filters.month}%`);
  }
  const realRows = ydb
    .prepare(
      `SELECT r.material_id,
              COALESCE(SUM(r.qty_une), 0) AS total_real,
              COALESCE(SUM(CASE WHEN COALESCE(TRIM(r.migo), '') = '' THEN r.qty_une ELSE 0 END), 0) AS skpb_belum
       FROM realisasi r
       WHERE ${realWhere.join(' AND ')}
       GROUP BY r.material_id`
    )
    .all(...realArgs) as Array<{ material_id: number; total_real: number; skpb_belum: number }>;

  const realByMat = new Map<number, { total_real: number; skpb_belum: number }>();
  for (const r of realRows) {
    realByMat.set(Number(r.material_id), {
      total_real: Number(r.total_real || 0),
      skpb_belum: Number(r.skpb_belum || 0),
    });
  }

  // Manual & SAP inputs from laporan_stok_input
  const manualRows = ydb
    .prepare('SELECT material_id, sap_awal, stok_in, dipinjam, pinjam, COALESCE(keterangan, \'\') AS keterangan FROM laporan_stok_input')
    .all() as Array<{ material_id: number; sap_awal: number; stok_in: number; dipinjam: number; pinjam: number; keterangan: string }>;
  const manualByMat = new Map<number, { sap_awal: number; stok_in: number; dipinjam: number; pinjam: number; keterangan: string }>();
  for (const r of manualRows) {
    manualByMat.set(Number(r.material_id), {
      sap_awal: Number(r.sap_awal || 0),
      stok_in: Number(r.stok_in || 0),
      dipinjam: Number(r.dipinjam || 0),
      pinjam: Number(r.pinjam || 0),
      keterangan: String(r.keterangan || ''),
    });
  }

  const qLower = filters.q.toLowerCase();
  const jenisUpper = filters.jenis.toUpperCase();

  const rawRows: Array<StokReportRowData & { material_id: number; jenis: string }> = [];
  const colHasStock = userColumnsRaw.map(() => false);
  const rawTotUserVals = userColumnsRaw.map(() => 0);
  const totals = {
    userVals: [] as number[],
    total_gudang: 0,
    main_camp: 0,
    actual: 0,
    realisasi: 0,
    grand_total: 0,
    sap_awal: 0,
    sap_akhir: 0,
    skpb_belum: 0,
    asikie: 0,
    dipinjam: 0,
    pinjam: 0,
    stok_in: 0,
    selisih: 0,
  };

  let rowNo = 0;
  for (const m of materials) {
    const mid = Number(m.id);
    if (jenisUpper && (m.jenis || '').toUpperCase() !== jenisUpper) continue;
    if (qLower && !m.kode.toLowerCase().includes(qLower) && !m.nama.toLowerCase().includes(qLower)) continue;

    const userVals = userColumnsRaw.map((uc) =>
      uc.sloc_ids.reduce((acc, sid) => acc + (saldoMap.get(`${mid}:${sid}`) || 0), 0)
    );
    const hasAnyUserVal = userVals.some((v) => Math.abs(v) > 0.0001);
    const totalGudang = userVals.reduce((a, b) => a + b, 0);
    const mainCamp = mainCampSlocId ? saldoMap.get(`${mid}:${mainCampSlocId}`) || 0 : 0;
    const actual = totalGudang + mainCamp;
    const realInfo = realByMat.get(mid) || { total_real: 0, skpb_belum: 0 };
    const asikie = asikieSlocId ? saldoMap.get(`${mid}:${asikieSlocId}`) || 0 : 0;
    const man = manualByMat.get(mid) || { sap_awal: 0, stok_in: 0, dipinjam: 0, pinjam: 0, keterangan: '' };

    const grandTotal = actual + asikie + man.dipinjam - man.pinjam + man.stok_in;
    const sapAwal = man.sap_awal;
    const sapAkhir = sapAwal;
    const selisih = grandTotal - sapAkhir;

    // Hide materials that have ZERO stock & zero SAP/physical activity
    const hasStock =
      hasAnyUserVal ||
      Math.abs(totalGudang) > 0.0001 ||
      Math.abs(mainCamp) > 0.0001 ||
      Math.abs(realInfo.total_real) > 0.0001 ||
      Math.abs(sapAwal) > 0.0001 ||
      Math.abs(asikie) > 0.0001 ||
      Math.abs(man.dipinjam) > 0.0001 ||
      Math.abs(man.pinjam) > 0.0001 ||
      Math.abs(man.stok_in) > 0.0001;

    if (!hasStock) continue;

    rowNo++;
    userVals.forEach((v, i) => {
      if (Math.abs(v) > 0.0001) colHasStock[i] = true;
      rawTotUserVals[i] += v;
    });

    rawRows.push({
      no: rowNo,
      material_id: mid,
      kode: m.kode,
      nama: m.nama,
      jenis: m.jenis || '',
      satuan: (m.satuan || '').toUpperCase(),
      userVals,
      total_gudang: totalGudang,
      main_camp: mainCamp,
      actual,
      realisasi: realInfo.total_real,
      grand_total: grandTotal,
      sap_awal: sapAwal,
      sap_akhir: sapAkhir,
      skpb_belum: realInfo.skpb_belum,
      asikie,
      dipinjam: man.dipinjam,
      pinjam: man.pinjam,
      stok_in: man.stok_in,
      selisih,
      keterangan: man.keterangan,
    });

    totals.total_gudang += totalGudang;
    totals.main_camp += mainCamp;
    totals.actual += actual;
    totals.realisasi += realInfo.total_real;
    totals.grand_total += grandTotal;
    totals.sap_awal += sapAwal;
    totals.sap_akhir += sapAkhir;
    totals.skpb_belum += realInfo.skpb_belum;
    totals.asikie += asikie;
    totals.dipinjam += man.dipinjam;
    totals.pinjam += man.pinjam;
    totals.stok_in += man.stok_in;
    totals.selisih += selisih;
  }

  // Filter out empty SLOC columns (only show user SLOCs that hold non-zero stock)
  const activeColIndices: number[] = [];
  for (let i = 0; i < userColumnsRaw.length; i++) {
    if (colHasStock[i]) activeColIndices.push(i);
  }
  const userColumns = activeColIndices.map((i) => userColumnsRaw[i]);
  totals.userVals = activeColIndices.map((i) => rawTotUserVals[i]);
  const rows = rawRows.map((r) => ({
    ...r,
    userVals: activeColIndices.map((i) => r.userVals[i]),
  }));

  return {
    userColumns,
    mainCampSloc,
    asikieSloc,
    rows,
    totals,
  };
}

gudangAdminRouter.get(['/stok', '/stok/', '/stok/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'stok');
  const { slocs, materials } = getMasterLookups();
  const jenis = String(req.query.jenis || '').trim();
  const q = String(req.query.q || '').trim();
  const month = String(req.query.month || '').trim();
  const jenisList = getMaterialJenisList();

  const fullReport = buildStokPersediaanReport(common.tahun, { jenis, q, month });
  const baseUrl = buildQueryBaseUrl('/gudang/admin/stok/', {
    tahun: common.tahun,
    jenis,
    q,
    month,
  });
  const { rows: pagedRows, pagination } = paginateArray(fullReport.rows, req.query.page, baseUrl);
  const report = {
    ...fullReport,
    rows: pagedRows,
    totalMaterialCount: fullReport.rows.length,
  };

  res.render('gudang/admin/stok', {
    ...common,
    report,
    pagination,
    slocs,
    materials,
    jenisList,
    jenis,
    q,
    month,
  });
});

gudangAdminRouter.post('/stok/save-report', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const ydb = gudangTahunDb(tahun);
  const rawIds = req.body.material_id;
  const ids = (Array.isArray(rawIds) ? rawIds : rawIds !== undefined ? [rawIds] : [])
    .map(Number)
    .filter((n) => Number.isInteger(n) && n > 0);

  const upsert = ydb.prepare(
    `INSERT INTO laporan_stok_input (material_id, sap_awal, dipinjam, pinjam, stok_in, keterangan, updated_at, updated_by)
     VALUES (?, ?, ?, ?, ?, ?, datetime('now'), ?)
     ON CONFLICT(material_id) DO UPDATE SET
       sap_awal = excluded.sap_awal,
       dipinjam = excluded.dipinjam,
       pinjam = excluded.pinjam,
       stok_in = excluded.stok_in,
       keterangan = excluded.keterangan,
       updated_at = datetime('now'),
       updated_by = excluded.updated_by`
  );

  let saved = 0;
  for (const mid of ids) {
    const sapAwal = Number(req.body[`sap_awal_${mid}`] || 0) || 0;
    const dipinjam = Number(req.body[`dipinjam_${mid}`] || 0) || 0;
    const pinjam = Number(req.body[`pinjam_${mid}`] || 0) || 0;
    const stokIn = Number(req.body[`stok_in_${mid}`] || 0) || 0;
    const ket = String(req.body[`ket_${mid}`] || '').trim();
    upsert.run(mid, sapAwal, dipinjam, pinjam, stokIn, ket, user.username);
    saved++;
  }

  logAktivitas(tahun, user, 'update', 'laporan_stok', `${saved} material`, 'Simpan penyesuaian & stok SAP laporan bulanan', req.ip || null);
  setFlash(req, 'success', `Data laporan Stok & Persediaan (${saved} material) berhasil disimpan.`);
  const backQs = String(req.body.return_qs || '');
  res.redirect(`/gudang/admin/stok/${backQs ? '?' + backQs : '?tahun=' + tahun}`);
});

gudangAdminRouter.post('/stok/import-sap', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file STOK SAP (.xlsx atau .csv) terlebih dahulu.');
    return res.redirect(`/gudang/admin/stok/?tahun=${tahun}`);
  }
  try {
    const { totalsByKode, matchedRows } = await parseSapStockUpload(req.file.buffer, req.file.originalname || 'sap.xlsx');
    const { materials } = getMasterLookups();
    const matByKode = new Map<string, number>();
    const matByStrippedKode = new Map<string, number>();
    for (const m of materials) {
      const k = m.kode.trim().toUpperCase();
      matByKode.set(k, Number(m.id));
      matByStrippedKode.set(k.replace(/^0+/, ''), Number(m.id));
    }

    // Re-accumulate by matched material_id in case leading-zero variants map to the same material
    const sumByMatId = new Map<number, number>();
    let unmatched = 0;
    for (const [kode, qty] of totalsByKode.entries()) {
      const mid = matByKode.get(kode) ?? matByStrippedKode.get(kode.replace(/^0+/, ''));
      if (!mid) {
        unmatched++;
        continue;
      }
      sumByMatId.set(mid, (sumByMatId.get(mid) || 0) + qty);
    }

    const ydb = gudangTahunDb(tahun);
    const upsertSap = ydb.prepare(
      `INSERT INTO laporan_stok_input (material_id, sap_awal, updated_at, updated_by)
       VALUES (?, ?, datetime('now'), ?)
       ON CONFLICT(material_id) DO UPDATE SET
         sap_awal = excluded.sap_awal,
         updated_at = datetime('now'),
         updated_by = excluded.updated_by`
    );

    let updated = 0;
    for (const [mid, totalQty] of sumByMatId.entries()) {
      upsertSap.run(mid, totalQty, user.username);
      updated++;
    }

    logAktivitas(tahun, user, 'import', 'stok_sap', `${updated} material`, `Import STOK SAP akumulasi ke kolom AWAL (${matchedRows} baris terbaca -> ${updated} material)`, req.ip || null);
    setFlash(
      req,
      'success',
      `Import STOK SAP selesai: ${matchedRows} baris diakumulasi menjadi ${updated} kode material di kolom STOK SAP AWAL${unmatched ? ` (${unmatched} kode tidak terdaftar di Master Material)` : ''}.`
    );
  } catch (err: any) {
    setFlash(req, 'error', `Gagal mengimpor file STOK SAP: ${err.message}`);
  }
  res.redirect(`/gudang/admin/stok/?tahun=${tahun}`);
});

gudangAdminRouter.get('/stok/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const jenis = String(req.query.jenis || '').trim();
  const q = String(req.query.q || '').trim();
  const month = String(req.query.month || '').trim();

  const report = buildStokPersediaanReport(tahun, { jenis, q, month });
  const buf = await buildStokPersediaanWorkbookBuffer({
    tahun,
    userColumns: report.userColumns,
    rows: report.rows,
    totals: report.totals,
  });
  sendXlsx(res, `laporan-stok-persediaan-${tahun}.xlsx`, buf);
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
    .all() as Array<{ id: number; username: string; role: string }>;
  let suppliers: any[] = [];
  try {
    suppliers = gdb.prepare('SELECT id, nama FROM supplier WHERE COALESCE(is_active,1)=1 ORDER BY nama COLLATE NOCASE').all();
  } catch {
    suppliers = [];
  }

  // Enrich plans with RKT, Tabur, Material, and Stok Diterima for Vendor allocation dropdown
  const plans = (
    ydb
      .prepare(
        `SELECT rk.id, rk.nama, rk.material_id,
                COALESCE((SELECT SUM(rkt) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1), 0) AS total_rkt,
                COALESCE((SELECT SUM(tabur) FROM rencana_kerja_blok b WHERE b.rencana_id = rk.id AND COALESCE(b.is_active,1)=1), 0) AS total_tabur,
                COALESCE((SELECT SUM(jumlah) FROM stok_rencana_masuk s WHERE s.rencana_id = rk.id), 0) AS stok_diterima
         FROM rencana_kerja rk
         WHERE COALESCE(rk.is_active,1)=1
         ORDER BY rk.id`
      )
      .all() as any[]
  ).map((p) => {
    const m = materialMap.get(Number(p.material_id));
    return {
      ...p,
      material_kode: m?.kode || '',
      material_nama: m?.nama || '',
      satuan: m?.satuan || '',
    };
  });

  // Positive stock availability by SLOC -> Material (only saldo > 0)
  const stockRows = ydb
    .prepare(
      `SELECT sloc_id, material_id,
              COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
       FROM material_stock_ledger
       GROUP BY sloc_id, material_id
       HAVING saldo > 0.000001`
    )
    .all() as Array<{ sloc_id: number; material_id: number; saldo: number }>;

  const slocMaterialStock: Record<string, Record<string, number>> = {};
  for (const r of stockRows) {
    const sKey = String(r.sloc_id);
    if (!slocMaterialStock[sKey]) slocMaterialStock[sKey] = {};
    slocMaterialStock[sKey][String(r.material_id)] = Number(r.saldo);
  }

  // User -> SLOC mapping for filtering sender accounts & SLOCs that hold stock
  const userBareaRows = gdb.prepare('SELECT user_id, barea_id FROM gudang_user_barea').all() as Array<{ user_id: number; barea_id: number }>;
  const bareaSlocRows = gdb.prepare('SELECT barea_id, sloc_id FROM barea_sloc WHERE COALESCE(is_active,1)=1').all() as Array<{ barea_id: number; sloc_id: number }>;
  const bareaToSlocs = new Map<number, number[]>();
  for (const bs of bareaSlocRows) {
    const arr = bareaToSlocs.get(Number(bs.barea_id)) || [];
    arr.push(Number(bs.sloc_id));
    bareaToSlocs.set(Number(bs.barea_id), arr);
  }
  const rm20Sloc = slocs.find((s) => s.kode.toUpperCase() === 'RM20');
  const userSlocsMap: Record<string, number[]> = {};
  const userDefaultSlocMap: Record<string, number> = {};
  for (const u of gudangUsers) {
    const sSet = new Set<number>();
    if (u.role === 'admin' && rm20Sloc) sSet.add(Number(rm20Sloc.id));
    for (const ub of userBareaRows) {
      if (Number(ub.user_id) === Number(u.id)) {
        for (const sid of bareaToSlocs.get(Number(ub.barea_id)) || []) sSet.add(sid);
      }
    }
    const list = Array.from(sSet);
    userSlocsMap[String(u.id)] = list;
    if (u.role === 'admin' && rm20Sloc) {
      userDefaultSlocMap[String(u.id)] = Number(rm20Sloc.id);
    } else if (list.length > 0) {
      userDefaultSlocMap[String(u.id)] = list[0];
    }
  }

  // Unified Transaction History (Documents + Transfer Requests + Standalone Ledger Entries)
  const rawDocs = ydb.prepare('SELECT * FROM material_stock_document ORDER BY id DESC').all() as any[];
  const docItemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ?');
  const knownCodes = new Set<string>();
  const unifiedHistory: any[] = [];

  for (const d of rawDocs) {
    if (d.document_code) knownCodes.add(String(d.document_code));
    const items = docItemsStmt.all(d.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m ? m.nama : '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    const senderSlocKode = d.sender_sloc_id ? slocMap.get(Number(d.sender_sloc_id))?.kode ?? `#${d.sender_sloc_id}` : '';
    const receiverSlocKode = d.receiver_sloc_id ? slocMap.get(Number(d.receiver_sloc_id))?.kode ?? `#${d.receiver_sloc_id}` : '';
    unifiedHistory.push({
      kind: 'document',
      id: Number(d.id),
      code: d.document_code,
      type_label: d.sender_type === 'vendor' ? 'Penerimaan Vendor' : 'Pengiriman / Penerimaan',
      tanggal: d.transaction_date || String(d.created_at || '').slice(0, 10),
      sort_ts: String(d.created_at || d.transaction_date || ''),
      is_pending: 0,
      sender_label: d.sender_name || '-',
      sender_sub: d.sender_type === 'account' ? (senderSlocKode || 'Akun') : d.sender_type,
      receiver_label: d.receiver_name || '-',
      receiver_sub: d.receiver_type === 'account' ? (receiverSlocKode || 'Akun') : d.receiver_type,
      items_summary: summary || '-',
      status_label: 'Selesai',
      status_class: 'status-ok',
      keterangan: d.keterangan || '',
    });
  }

  const rawTransfers = ydb.prepare('SELECT * FROM material_stock_transfer_request ORDER BY id DESC').all() as any[];
  const itemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?');
  for (const t of rawTransfers) {
    if (t.request_code) knownCodes.add(String(t.request_code));
    const items = itemsStmt.all(t.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m ? m.nama : '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    const statusLabel = t.status === 'accepted' ? 'Disetujui' : t.status === 'rejected' ? 'Ditolak' : 'Menunggu';
    const statusClass = t.status === 'accepted' ? 'status-ok' : t.status === 'rejected' ? 'status-err' : 'status-warn';
    unifiedHistory.push({
      kind: 'transfer',
      id: Number(t.id),
      code: t.request_code,
      type_label: 'Transfer SLOC',
      tanggal: t.transaction_date || String(t.created_at || '').slice(0, 10),
      sort_ts: String(t.created_at || t.transaction_date || ''),
      is_pending: t.status === 'pending' ? 1 : 0,
      sender_label: t.sender_user_name || '-',
      sender_sub: slocMap.get(Number(t.sender_sloc_id))?.kode ?? `#${t.sender_sloc_id}`,
      receiver_label: t.receiver_user_name || '-',
      receiver_sub: slocMap.get(Number(t.receiver_sloc_id))?.kode ?? `#${t.receiver_sloc_id}`,
      items_summary: summary || '-',
      status: t.status,
      status_label: statusLabel,
      status_class: statusClass,
      response_message: t.response_message || '',
      keterangan: t.keterangan || '',
    });
  }

  const rawLedger = ydb.prepare('SELECT * FROM material_stock_ledger ORDER BY id DESC').all() as any[];
  for (const l of rawLedger) {
    const tc = l.transfer_code ? String(l.transfer_code) : '';
    if (tc && knownCodes.has(tc)) continue; // Already represented in unified history via document or transfer
    const mat = materialMap.get(Number(l.material_id));
    const slocKode = slocMap.get(Number(l.sloc_id))?.kode ?? `#${l.sloc_id}`;
    const actor = l.actor_user_name || l.user_name || '-';
    const isMasuk = l.jenis === 'masuk';
    unifiedHistory.push({
      kind: 'ledger',
      id: Number(l.id),
      code: tc || `MUT-${l.id}`,
      type_label: isMasuk ? 'Stok Masuk' : 'Stok Keluar',
      tanggal: String(l.created_at || ''),
      sort_ts: String(l.created_at || ''),
      is_pending: 0,
      sender_label: isMasuk ? '-' : actor,
      sender_sub: isMasuk ? '' : slocKode,
      receiver_label: isMasuk ? actor : '-',
      receiver_sub: isMasuk ? slocKode : '',
      items_summary: `${mat?.nama ?? '#' + l.material_id} (${fmtQty(l.jumlah)} ${mat?.satuan || ''})`.trim(),
      status_label: isMasuk ? 'Masuk' : 'Keluar',
      status_class: isMasuk ? 'status-ok' : 'status-err',
      keterangan: l.keterangan || '',
    });
  }

  unifiedHistory.sort((a, b) => {
    if (b.is_pending !== a.is_pending) return b.is_pending - a.is_pending;
    return String(b.sort_ts).localeCompare(String(a.sort_ts)) || b.id - a.id;
  });

  const baseUrl = buildQueryBaseUrl('/gudang/admin/transaksi/', { tahun: common.tahun });
  const { rows: historyRows, pagination } = paginateArray(unifiedHistory, req.query.page, baseUrl);

  res.render('gudang/admin/transaksi', {
    ...common,
    historyRows,
    pagination,
    slocs,
    materials,
    gudangUsers,
    suppliers,
    plans,
    slocMaterialStock,
    userSlocsMap,
    userDefaultSlocMap,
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

  const ydb = gudangTahunDb(tahun);
  const { materialMap, slocMap } = getMasterLookups();

  // Validate sender stock when sending from internal account SLOC
  if (senderType === 'account' && senderSlocId) {
    const balStmt = ydb.prepare(
      "SELECT COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo FROM material_stock_ledger WHERE sloc_id = ? AND material_id = ?"
    );
    for (const it of items) {
      const saldo = Number((balStmt.get(senderSlocId, it.material_id) as any)?.saldo ?? 0);
      if (it.jumlah > saldo + 0.000001) {
        const m = materialMap.get(it.material_id);
        const s = slocMap.get(senderSlocId);
        setFlash(
          req,
          'error',
          `Stok ${m?.nama || '#' + it.material_id} di SLOC ${s?.kode || senderSlocId} tidak mencukupi (tersedia ${fmtQty(saldo)}, diminta ${fmtQty(it.jumlah)}).`
        );
        return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
      }
    }
  }

  const docCode = `TRX-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;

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

  const catatStokRencana = senderType === 'vendor' && String(req.body.catat_stok_rencana || '') === '1' && rencanaId > 0;
  const customRencanaJumlah = Number(req.body.rencana_jumlah || 0);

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
    }
  }

  // Record Vendor shipment into Stok Rencana (tracking-only receipt log)
  if (catatStokRencana) {
    const targetPlan = ydb.prepare('SELECT id, material_id FROM rencana_kerja WHERE id = ?').get(rencanaId) as any;
    const planMatId = Number(targetPlan?.material_id || items[0].material_id);
    const matchingQty = items
      .filter((it) => it.material_id === planMatId)
      .reduce((acc, it) => acc + it.jumlah, 0);
    const totalAllQty = items.reduce((acc, it) => acc + it.jumlah, 0);
    const allocQty = Number.isFinite(customRencanaJumlah) && customRencanaJumlah > 0
      ? customRencanaJumlah
      : (matchingQty > 0 ? matchingQty : totalAllQty);
    if (allocQty > 0) {
      insRencanaMasuk.run(
        `${docCode}-PLAN`,
        rencanaId,
        planMatId,
        receiverSlocId || 0,
        allocQty,
        user.id,
        user.username
      );
    }
  }

  logAktivitas(tahun, user, 'create', 'stock_document', docCode, `${senderName} → ${receiverName} (${items.length} item)`, req.ip || null);
  setFlash(
    req,
    'success',
    `Dokumen pengiriman/penerimaan ${docCode} (${items.length} item) berhasil disimpan & stok diperbarui${catatStokRencana ? ' (tercatat pada Laporan Stok Rencana)' : ''}.`
  );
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
  const senderUserId = Number(req.body.sender_user_id || 0) || user.id;
  const senderSlocId = Number(req.body.sender_sloc_id);
  const receiverUserId = Number(req.body.receiver_user_id);
  const receiverSlocId = Number(req.body.receiver_sloc_id);
  const transactionDate = String(req.body.transaction_date || new Date().toISOString().slice(0, 10));
  const keterangan = String(req.body.keterangan || '').trim() || null;
  const items = parseMultiMaterialItems(req.body);

  const senderUser = usersDb().prepare('SELECT id, username FROM users WHERE id = ?').get(senderUserId) as any;
  const senderId = senderUser?.id || user.id;
  const senderName = senderUser?.username || user.username;
  const receiver = usersDb().prepare('SELECT id, username FROM users WHERE id = ?').get(receiverUserId) as any;
  if (!receiver || !(senderSlocId > 0) || !(receiverSlocId > 0) || items.length === 0) {
    setFlash(req, 'error', 'Data permintaan transfer tidak lengkap atau item material kosong.');
    return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  const { materialMap, slocMap } = getMasterLookups();
  const balStmt = ydb.prepare(
    "SELECT COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo FROM material_stock_ledger WHERE sloc_id = ? AND material_id = ?"
  );
  for (const it of items) {
    const saldo = Number((balStmt.get(senderSlocId, it.material_id) as any)?.saldo ?? 0);
    if (it.jumlah > saldo + 0.000001) {
      const m = materialMap.get(it.material_id);
      const s = slocMap.get(senderSlocId);
      setFlash(
        req,
        'error',
        `Stok ${m?.nama || '#' + it.material_id} di SLOC pengirim ${s?.kode || senderSlocId} tidak mencukupi (tersedia ${fmtQty(saldo)}).`
      );
      return res.redirect(`/gudang/admin/transaksi/?tahun=${tahun}`);
    }
  }

  const code = `REQ-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;
  const info = ydb
    .prepare(
      `INSERT INTO material_stock_transfer_request
        (request_code, transaction_date, sender_user_id, sender_user_name, sender_sloc_id, receiver_user_id, receiver_user_name, receiver_sloc_id, keterangan, status)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending')`
    )
    .run(code, transactionDate, senderId, senderName, senderSlocId, receiver.id, receiver.username, receiverSlocId, keterangan);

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
function queryRealisasiReport(
  options: {
    tahun: number;
    scope: string;
    rencanaId: string;
    bareaId: string;
    from: string;
    to: string;
    q: string;
  },
  pagination?: { offset: number; limit: number }
) {
  const { bareaMap, materialMap } = getMasterLookups();
  const targetYears = options.scope === 'range' ? getSearchYears() : [options.tahun];

  const allRows: any[] = [];
  let totalCount = 0;
  let totalQty = 0;

  // Fast SQL pagination when single year & paginated
  if (targetYears.length === 1 && pagination) {
    const yr = targetYears[0];
    const ydb = gudangTahunDb(yr);
    const where: string[] = ['1=1'];
    const args: any[] = [];
    if (options.rencanaId && /^\d+$/.test(options.rencanaId)) {
      where.push('COALESCE(rkb.rencana_id, r.rencana_id) = ?');
      args.push(Number(options.rencanaId));
    }
    if (options.bareaId && /^\d+$/.test(options.bareaId)) {
      where.push('rkb.barea_id = ?');
      args.push(Number(options.bareaId));
    }
    if (options.from) { where.push('r.tanggal >= ?'); args.push(options.from); }
    if (options.to) { where.push('r.tanggal <= ?'); args.push(options.to); }
    if (options.q) {
      where.push("(COALESCE(rkb.blok_kode,'') LIKE ? OR COALESCE(rk.nama,'') LIKE ? OR COALESCE(r.spk,'') LIKE ? OR COALESCE(r.migo,'') LIKE ?)");
      args.push(`%${options.q}%`, `%${options.q}%`, `%${options.q}%`, `%${options.q}%`);
    }
    const whereSql = where.join(' AND ');
    const agg = ydb
      .prepare(
        `SELECT COUNT(*) AS c, COALESCE(SUM(r.qty_une),0) AS q
         FROM realisasi r
         LEFT JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = COALESCE(rkb.rencana_id, r.rencana_id)
         WHERE ${whereSql}`
      )
      .get(...args) as any;
    totalCount = Number(agg?.c ?? 0);
    totalQty = Number(agg?.q ?? 0);

    const safeLimit = Math.min(200, Math.max(1, pagination.limit));
    const safeOffset = Math.max(0, pagination.offset);
    const rawRows = ydb
      .prepare(
        `SELECT r.*, rkb.blok_kode, rkb.barea_id, rkb.rkt, rkb.tabur, rk.nama AS rencana_nama
         FROM realisasi r
         LEFT JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = COALESCE(rkb.rencana_id, r.rencana_id)
         WHERE ${whereSql}
         ORDER BY r.tanggal DESC, r.id DESC
         LIMIT ? OFFSET ?`
      )
      .all(...args, safeLimit, safeOffset) as any[];

    const rows = rawRows.map((r) => {
      const b = bareaMap.get(Number(r.barea_id));
      const m = materialMap.get(Number(r.material_id));
      return {
        ...r,
        tanggal_fmt: fmtDate(r.tanggal),
        db_tahun: yr,
        barea_kode: b ? b.kode : '',
        barea_nama: b ? `${b.kode} — ${b.nama}` : '-',
        material_kode: m ? m.kode : '',
        material_nama: m ? m.nama : '-',
      };
    });
    return { rows, totalCount, totalQty, targetYears };
  }

  for (const yr of targetYears) {
    const ydb = gudangTahunDb(yr);
    const where: string[] = ['1=1'];
    const args: any[] = [];
    if (options.rencanaId && /^\d+$/.test(options.rencanaId) && options.scope !== 'range') {
      where.push('COALESCE(rkb.rencana_id, r.rencana_id) = ?');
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
      where.push("(COALESCE(rkb.blok_kode,'') LIKE ? OR COALESCE(rk.nama,'') LIKE ? OR COALESCE(r.spk,'') LIKE ? OR COALESCE(r.migo,'') LIKE ?)");
      args.push(`%${options.q}%`, `%${options.q}%`, `%${options.q}%`, `%${options.q}%`);
    }

    const whereSql = where.join(' AND ');
    const agg = ydb
      .prepare(
        `SELECT COUNT(*) AS c, COALESCE(SUM(r.qty_une),0) AS q
         FROM realisasi r
         LEFT JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = COALESCE(rkb.rencana_id, r.rencana_id)
         WHERE ${whereSql}`
      )
      .get(...args) as any;
    totalCount += Number(agg?.c ?? 0);
    totalQty += Number(agg?.q ?? 0);

    const rawRows = ydb
      .prepare(
        `SELECT r.*, rkb.blok_kode, rkb.barea_id, rkb.rkt, rkb.tabur, rk.nama AS rencana_nama
         FROM realisasi r
         LEFT JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = COALESCE(rkb.rencana_id, r.rencana_id)
         WHERE ${whereSql}
         ORDER BY r.tanggal DESC, r.id DESC`
      )
      .all(...args) as any[];

    for (const r of rawRows) {
      const b = bareaMap.get(Number(r.barea_id));
      const m = materialMap.get(Number(r.material_id));
      allRows.push({
        ...r,
        tanggal_fmt: fmtDate(r.tanggal),
        db_tahun: yr,
        barea_kode: b ? b.kode : '',
        barea_nama: b ? `${b.kode} — ${b.nama}` : '-',
        material_kode: m ? m.kode : '',
        material_nama: m ? m.nama : '-',
      });
    }
  }

  allRows.sort((a, b) => String(b.tanggal).localeCompare(String(a.tanggal)) || Number(b.id) - Number(a.id));
  const sliced = pagination ? allRows.slice(Math.max(0, pagination.offset), Math.max(0, pagination.offset) + Math.min(200, Math.max(1, pagination.limit))) : allRows;
  return { rows: sliced, totalCount, totalQty, targetYears };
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

  const requestedPage = Math.max(1, Math.floor(Number(req.query.page) || 1));
  const opts = { tahun: common.tahun, scope, rencanaId, bareaId, from, to, q };
  let reportRes = queryRealisasiReport(opts, {
    offset: (requestedPage - 1) * DEFAULT_PAGE_SIZE,
    limit: DEFAULT_PAGE_SIZE,
  });
  const baseUrl = buildQueryBaseUrl('/gudang/admin/laporan/realisasi/', {
    tahun: common.tahun,
    scope,
    rencana_id: rencanaId,
    barea_id: bareaId,
    from,
    to,
    q,
  });
  const pagination = buildPagination(reportRes.totalCount, requestedPage, baseUrl);
  if (pagination.page !== requestedPage) {
    reportRes = queryRealisasiReport(opts, {
      offset: pagination.offset,
      limit: pagination.pageSize,
    });
  }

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
    totalCount: reportRes.totalCount,
    totalQty: reportRes.totalQty,
    rows: reportRes.rows,
    pagination,
  });
});

gudangAdminRouter.get('/laporan/realisasi/chunk', (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const scope = String(req.query.scope || 'single') === 'range' ? 'range' : 'single';
  const offset = Math.max(0, Number(req.query.offset || 0));
  const limit = Math.min(200, Math.max(1, Number(req.query.limit || 50)));
  const { rows, totalCount } = queryRealisasiReport(
    {
      tahun,
      scope,
      rencanaId: String(req.query.rencana_id || '').trim(),
      bareaId: String(req.query.barea_id || '').trim(),
      from: String(req.query.from || '').trim(),
      to: String(req.query.to || '').trim(),
      q: String(req.query.q || '').trim(),
    },
    { offset, limit }
  );
  res.json({ rows, totalCount, offset, limit });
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

// Tracking Aktivitas — Custom Named Tracking Tables + Multi-Rencana Kerja Monthly Riil + Editable RKT + Excel Export/Import
function computeTrackingMonthIndex(rawDate: string, tahun: number, period: string): number {
  const isoDate = parseFlexibleDateToIso(rawDate) || String(rawDate || '');
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return -1;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (period === '26-25') {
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

function deriveDefaultTrackingName(
  form: { id: number; material_id: number | null; nama?: string | null },
  materialMap: Map<number, any>,
  linkedPlanNames: string[]
): string {
  const existing = String(form.nama || '').trim();
  if (existing) return existing;
  if (form.material_id) {
    const mat = materialMap.get(Number(form.material_id));
    if (mat?.nama) return String(mat.nama).trim();
  }
  if (linkedPlanNames.length > 0) return linkedPlanNames.join(' + ');
  return `Tracking #${form.id}`;
}

function getTrackingRencanaData(tahun: number) {
  const ydb = gudangTahunDb(tahun);
  const { materialMap } = getMasterLookups();
  const trackingPeriod = konfigurasiGet('gudang_tracking_period', '26-25') || '26-25';
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  const rawPlans = ydb
    .prepare('SELECT id, nama, doc_header, material_id FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id')
    .all() as Array<{ id: number; nama: string; doc_header: string | null; material_id: number | null }>;

  const allPlans = rawPlans.map((p) => {
    const mat = p.material_id ? materialMap.get(Number(p.material_id)) : undefined;
    return {
      ...p,
      id: Number(p.id),
      material_label: mat ? `${mat.kode} — ${mat.nama}` : '-',
      satuan: mat?.satuan || '',
    };
  });
  const planById = new Map<number, (typeof allPlans)[number]>();
  for (const p of allPlans) planById.set(p.id, p);

  // Load realisasi for ALL rencana_kerja in one query (supports both rkb.rencana_id and r.rencana_id)
  const allRealRows = ydb
    .prepare(
      `SELECT COALESCE(rkb.rencana_id, r.rencana_id) AS rencana_id, r.tanggal, r.qty_une
       FROM realisasi r
       LEFT JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       WHERE r.qty_une IS NOT NULL AND COALESCE(rkb.rencana_id, r.rencana_id) IS NOT NULL`
    )
    .all() as Array<{ rencana_id: number; tanggal: string; qty_une: number }>;

  const realMonthsByPlan = new Map<number, number[]>();
  for (const r of allRealRows) {
    const rid = Number(r.rencana_id);
    const qty = Number(r.qty_une || 0);
    const idx = computeTrackingMonthIndex(r.tanggal, tahun, trackingPeriod);
    if (idx >= 0 && idx < 12) {
      const arr = realMonthsByPlan.get(rid) || Array(12).fill(0);
      arr[idx] += qty;
      realMonthsByPlan.set(rid, arr);
    }
  }

  const planMonthlyRealMap: Record<string, number[]> = {};
  for (const p of allPlans) {
    planMonthlyRealMap[String(p.id)] = realMonthsByPlan.get(p.id) || Array(12).fill(0);
  }

  // Load all custom tracking forms from tracking_forms
  const forms = ydb
    .prepare('SELECT id, material_id, nama, created_at FROM tracking_forms ORDER BY id')
    .all() as Array<{ id: number; material_id: number | null; nama: string | null; created_at: string }>;

  const rktStmt = ydb.prepare('SELECT bulan, qty FROM tracking_form_rkt WHERE form_id = ? AND tahun = ?');
  const linkStmt = ydb.prepare(
    'SELECT bulan, rencana_id FROM tracking_form_rencana_bulanan WHERE form_id = ? AND tahun = ? ORDER BY bulan, rencana_id'
  );
  const updateNameStmt = ydb.prepare('UPDATE tracking_forms SET nama = ? WHERE id = ?');

  const trackingItems = forms.map((form) => {
    const formId = Number(form.id);
    const rktMonths = Array(12).fill(0);
    const savedRkt = rktStmt.all(formId, tahun) as Array<{ bulan: number; qty: number }>;
    for (const r of savedRkt) {
      if (r.bulan >= 1 && r.bulan <= 12) rktMonths[r.bulan - 1] = Number(r.qty || 0);
    }

    const monthPlanIds: number[][] = Array.from({ length: 12 }, () => []);
    const links = linkStmt.all(formId, tahun) as Array<{ bulan: number; rencana_id: number }>;
    const allLinkedPlanNamesSet = new Set<string>();
    for (const lk of links) {
      const b = Number(lk.bulan);
      const rid = Number(lk.rencana_id);
      if (b >= 1 && b <= 12 && planById.has(rid)) {
        if (!monthPlanIds[b - 1].includes(rid)) monthPlanIds[b - 1].push(rid);
        allLinkedPlanNamesSet.add(planById.get(rid)!.nama);
      }
    }

    const resolvedName = deriveDefaultTrackingName(form, materialMap, Array.from(allLinkedPlanNamesSet));
    if (!form.nama || !String(form.nama).trim()) {
      try { updateNameStmt.run(resolvedName, formId); } catch {}
    }

    // Sum realisasi across ALL manually selected rencana kerja per month (by date)
    const realMonths: number[] = Array(12).fill(0);
    const monthPlanNames: string[][] = Array.from({ length: 12 }, () => []);
    for (let m = 0; m < 12; m++) {
      let sum = 0;
      for (const rid of monthPlanIds[m]) {
        const plan = planById.get(rid);
        if (plan) monthPlanNames[m].push(plan.nama);
        const planArr = realMonthsByPlan.get(rid);
        if (planArr) sum += planArr[m] || 0;
      }
      realMonths[m] = sum;
    }

    const rktTotal = rktMonths.reduce((a, b) => a + b, 0);
    const realTotal = realMonths.reduce((a, b) => a + b, 0);

    const accRkt: number[] = [];
    const accReal: number[] = [];
    const selisih: number[] = [];
    const accSelisih: number[] = [];
    const pctMonths: Array<number | null> = [];
    let runRkt = 0;
    let runReal = 0;
    for (let i = 0; i < 12; i++) {
      runRkt += rktMonths[i];
      runReal += realMonths[i];
      accRkt.push(runRkt);
      accReal.push(runReal);
      selisih.push(realMonths[i] - rktMonths[i]);
      accSelisih.push(runReal - runRkt);
      pctMonths.push(runRkt > 0.0001 ? (runReal / runRkt) * 100 : null);
    }
    const totalAccSelisih = realTotal - rktTotal;
    const totalPct = rktTotal > 0.0001 ? (realTotal / rktTotal) * 100 : null;

    const mat = form.material_id ? materialMap.get(Number(form.material_id)) : undefined;

    return {
      form_id: formId,
      nama: resolvedName,
      rencana_nama: resolvedName,
      material_label: mat ? `${mat.kode} — ${mat.nama}` : '',
      satuan: mat?.satuan || 'KG',
      monthPlanIds,
      monthPlanNames,
      rktMonths,
      accRkt,
      realMonths,
      accReal,
      selisih,
      accSelisih,
      pctMonths,
      rktTotal,
      realTotal,
      totalAccSelisih,
      totalPct,
    };
  });

  return { trackingPeriod, months, trackingItems, allPlans, planMonthlyRealMap };
}

gudangAdminRouter.get(['/laporan/tracking', '/laporan/tracking/', '/laporan/tracking/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const td = getTrackingRencanaData(common.tahun);

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'tracking',
    pageTitle: 'Tracking Aktivitas',
    ...td,
  });
});

gudangAdminRouter.post('/laporan/tracking/create-form', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const nama = String(req.body.nama || '').trim();
  if (!nama) {
    setFlash(req, 'error', 'Nama tracking wajib diisi.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }

  const rawIds = req.body.rencana_ids;
  const planIds = (Array.isArray(rawIds) ? rawIds : rawIds !== undefined ? [rawIds] : [])
    .map(Number)
    .filter((n) => Number.isInteger(n) && n > 0);

  const ydb = gudangTahunDb(tahun);
  let matId = 0;
  if (planIds.length > 0) {
    const p = ydb.prepare('SELECT material_id FROM rencana_kerja WHERE id = ?').get(planIds[0]) as any;
    matId = Number(p?.material_id || 0);
  }

  const info = ydb.prepare('INSERT INTO tracking_forms (material_id, nama) VALUES (?, ?)').run(matId, nama);
  const formId = Number(info.lastInsertRowid);

  if (formId > 0 && planIds.length > 0) {
    const insLink = ydb.prepare(
      'INSERT OR IGNORE INTO tracking_form_rencana_bulanan (form_id, tahun, bulan, rencana_id) VALUES (?, ?, ?, ?)'
    );
    for (let m = 1; m <= 12; m++) {
      for (const rid of planIds) {
        insLink.run(formId, tahun, m, rid);
      }
    }
  }

  logAktivitas(tahun, user, 'create', 'tracking_form', String(formId), `Tambah tracking "${nama}"`, req.ip || null);
  setFlash(req, 'success', `Tracking "${nama}" berhasil ditambahkan.`);
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/tracking/delete-form', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const formId = Number(req.body.form_id || 0);
  if (formId > 0) {
    const ydb = gudangTahunDb(tahun);
    const existing = ydb.prepare('SELECT nama FROM tracking_forms WHERE id = ?').get(formId) as any;
    ydb.prepare('DELETE FROM tracking_form_rencana_bulanan WHERE form_id = ?').run(formId);
    ydb.prepare('DELETE FROM tracking_form_rkt WHERE form_id = ?').run(formId);
    ydb.prepare('DELETE FROM tracking_forms WHERE id = ?').run(formId);
    logAktivitas(tahun, user, 'delete', 'tracking_form', String(formId), `Hapus tracking "${existing?.nama || '#' + formId}"`, req.ip || null);
    setFlash(req, 'success', `Tracking "${existing?.nama || '#' + formId}" berhasil dihapus.`);
  }
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/tracking/save-month-plans', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const formId = Number(req.body.form_id || 0);
  const bulan = Number(req.body.bulan || 0);
  const applyScope = String(req.body.apply_scope || 'month');

  if (!(formId > 0) || (applyScope !== 'all' && (bulan < 1 || bulan > 12))) {
    setFlash(req, 'error', 'Parameter pemilihan rencana kerja tidak valid.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }

  const rawIds = req.body.rencana_ids;
  const planIds = Array.from(
    new Set(
      (Array.isArray(rawIds) ? rawIds : rawIds !== undefined ? [rawIds] : [])
        .map(Number)
        .filter((n) => Number.isInteger(n) && n > 0)
    )
  );

  const ydb = gudangTahunDb(tahun);
  const delMonth = ydb.prepare('DELETE FROM tracking_form_rencana_bulanan WHERE form_id = ? AND tahun = ? AND bulan = ?');
  const insLink = ydb.prepare(
    'INSERT OR IGNORE INTO tracking_form_rencana_bulanan (form_id, tahun, bulan, rencana_id) VALUES (?, ?, ?, ?)'
  );

  const targetMonths = applyScope === 'all' ? [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] : [bulan];
  for (const m of targetMonths) {
    delMonth.run(formId, tahun, m);
    for (const rid of planIds) {
      insLink.run(formId, tahun, m, rid);
    }
  }

  logAktivitas(
    tahun,
    user,
    'update',
    'tracking_riil_plans',
    String(formId),
    `Set ${planIds.length} rencana kerja untuk tracking #${formId} (${applyScope === 'all' ? 'Jan-Des' : 'Bulan ' + bulan})`,
    req.ip || null
  );
  setFlash(
    req,
    'success',
    applyScope === 'all'
      ? `Pilihan ${planIds.length} rencana kerja diterapkan untuk semua bulan (Jan–Des).`
      : `Pilihan ${planIds.length} rencana kerja untuk bulan terpilih berhasil disimpan.`
  );
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.post('/laporan/tracking/save-rkt', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const formId = Number(req.body.form_id || 0);
  if (!(formId > 0)) {
    setFlash(req, 'error', 'Tracking tidak valid.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  const upsert = ydb.prepare(
    `INSERT INTO tracking_form_rkt (form_id, tahun, bulan, qty, updated_at, updated_by)
     VALUES (?, ?, ?, ?, datetime('now'), ?)
     ON CONFLICT(form_id, tahun, bulan) DO UPDATE SET qty = excluded.qty, updated_at = datetime('now'), updated_by = excluded.updated_by`
  );

  for (let m = 1; m <= 12; m++) {
    const raw = req.body[`m_${m}`];
    const val = Number(raw);
    const qty = Number.isFinite(val) && val >= 0 ? val : 0;
    upsert.run(formId, tahun, m, qty, user.username);
  }

  logAktivitas(tahun, user, 'update', 'tracking_rkt', String(formId), `Simpan RKT bulanan tracking #${formId}`, req.ip || null);
  setFlash(req, 'success', 'Target RKT bulanan berhasil disimpan.');
  res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
});

gudangAdminRouter.get('/laporan/tracking/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const { trackingPeriod, trackingItems, months } = getTrackingRencanaData(tahun);

  const buf = await buildTrackingMatrixWorkbookBuffer({
    tahun,
    trackingPeriod,
    months,
    items: trackingItems,
  });

  sendXlsx(res, `tracking-aktivitas-${tahun}.xlsx`, buf);
});

gudangAdminRouter.post('/laporan/tracking/import.xlsx', uploadExcel.single('file'), async (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  if (!req.file?.buffer) {
    setFlash(req, 'error', 'Pilih file Excel (.xlsx) Tracking terlebih dahulu.');
    return res.redirect(`/gudang/admin/laporan/tracking/?tahun=${tahun}`);
  }
  try {
    const parsedEntries = await parseTrackingRktUpload(req.file.buffer);
    const ydb = gudangTahunDb(tahun);
    const { trackingItems } = getTrackingRencanaData(tahun);
    const formByName = new Map<string, number>();
    for (const tf of trackingItems) {
      formByName.set(tf.nama.trim().toUpperCase(), Number(tf.form_id));
    }

    const insertForm = ydb.prepare('INSERT INTO tracking_forms (material_id, nama) VALUES (0, ?)');
    const upsert = ydb.prepare(
      `INSERT INTO tracking_form_rkt (form_id, tahun, bulan, qty, updated_at, updated_by)
       VALUES (?, ?, ?, ?, datetime('now'), ?)
       ON CONFLICT(form_id, tahun, bulan) DO UPDATE SET qty = excluded.qty, updated_at = datetime('now'), updated_by = excluded.updated_by`
    );

    let updatedForms = 0;
    for (const entry of parsedEntries) {
      const cleanName = entry.planName.trim();
      if (!cleanName) continue;
      let fid = formByName.get(cleanName.toUpperCase());
      if (!fid) {
        const info = insertForm.run(cleanName);
        fid = Number(info.lastInsertRowid);
        formByName.set(cleanName.toUpperCase(), fid);
      }
      for (let i = 0; i < 12; i++) {
        const val = entry.months[i];
        if (val !== null && val >= 0) {
          upsert.run(fid, tahun, i + 1, val, user.username);
        }
      }
      updatedForms++;
    }
    logAktivitas(tahun, user, 'import', 'tracking_rkt', `${updatedForms} tracking`, 'Import Excel RKT Tracking', req.ip || null);
    setFlash(req, 'success', `Import Tracking RKT selesai: ${updatedForms} tabel tracking diperbarui.`);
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

  const allRows = Array.from(map.entries()).map(([mid, v]) => {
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

  const baseUrl = buildQueryBaseUrl('/gudang/admin/laporan/penggunaan_material/', { tahun: common.tahun });
  const { rows, pagination } = paginateArray(allRows, req.query.page, baseUrl);

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'penggunaan_material',
    pageTitle: 'Laporan Penggunaan Material',
    rows,
    totalCount: allRows.length,
    pagination,
  });
});

function queryStokRencanaRows(tahun: number) {
  const ydb = gudangTahunDb(tahun);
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
              COALESCE((SELECT SUM(r.qty_une) FROM realisasi r LEFT JOIN rencana_kerja_blok b ON b.id = r.rkb_id WHERE COALESCE(b.rencana_id, r.rencana_id) = rk.id), 0) AS total_real,
              COALESCE((SELECT SUM(srm.jumlah) FROM stok_rencana_masuk srm WHERE srm.rencana_id = rk.id), 0) AS stok_diterima
       FROM rencana_kerja rk
       WHERE COALESCE(rk.is_active,1)=1
       ORDER BY rk.id`
    )
    .all() as any[];

  return plans.map((p) => {
    const m = materialMap.get(Number(p.material_id));
    const totalRkt = Number(p.total_rkt || 0);
    const totalTabur = Number(p.total_tabur || 0);
    const totalReal = Number(p.total_real || 0);
    const stokDiterima = Number(p.stok_diterima || 0);
    const baseTarget = totalTabur > 0 ? totalTabur : totalRkt;
    const pctDiterima = baseTarget > 0 ? (stokDiterima / baseTarget) * 100 : 0;
    return {
      rencana_id: Number(p.id),
      rencana_nama: p.nama,
      material_nama: m ? `${m.kode} — ${m.nama}` : '-',
      satuan: m?.satuan ?? '',
      total_rkt: totalRkt,
      total_tabur: totalTabur,
      total_real: totalReal,
      stok_diterima: stokDiterima,
      pct_diterima: pctDiterima,
      sisa_pengiriman: Math.max(0, baseTarget - stokDiterima),
      stok_saldo: stockByMat.get(Number(p.material_id)) ?? 0,
    };
  });
}

gudangAdminRouter.get(['/laporan/stok', '/laporan/stok/', '/laporan/stok/index.php', '/laporan/stok/rencana.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const allRows = queryStokRencanaRows(common.tahun);
  const baseUrl = buildQueryBaseUrl('/gudang/admin/laporan/stok/rencana.php', { tahun: common.tahun });
  const { rows, pagination } = paginateArray(allRows, req.query.page, baseUrl);

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'stok_rencana',
    pageTitle: 'Laporan Stok Rencana',
    rows,
    totalCount: allRows.length,
    pagination,
  });
});

gudangAdminRouter.get('/laporan/stok/rencana/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const rows = queryStokRencanaRows(tahun);
  const buf = await buildStyledWorkbookBuffer({
    sheetName: `Stok Rencana ${tahun}`,
    title: `LAPORAN STOK RENCANA & PENERIMAAN VENDOR (${tahun})`,
    columns: [
      { header: 'Rencana_Kerja', key: 'rencana_nama', width: 20 },
      { header: 'Material', key: 'material_nama', width: 28 },
      { header: 'RKT', key: 'total_rkt', width: 16, numFmt: '#,##0.00', align: 'right' },
      { header: 'Total_Tabur', key: 'total_tabur', width: 16, numFmt: '#,##0.00', align: 'right' },
      { header: 'Stok_Diterima', key: 'stok_diterima', width: 16, numFmt: '#,##0.00', align: 'right' },
      { header: 'Persen_Diterima', key: 'pct_diterima', width: 14, numFmt: '0.0"%"', align: 'right' },
      { header: 'Sisa_Pengiriman', key: 'sisa_pengiriman', width: 16, numFmt: '#,##0.00', align: 'right' },
      { header: 'Sudah_Terealisasi', key: 'total_real', width: 16, numFmt: '#,##0.00', align: 'right' },
      { header: 'Saldo_Stok_Gudang', key: 'stok_saldo', width: 16, numFmt: '#,##0.00', align: 'right' },
    ],
    rows,
  });
  sendXlsx(res, `laporan-stok-rencana-${tahun}.xlsx`, buf);
});

function queryLaporanPergerakanRows(
  tahun: number,
  filters: {
    tanggal_awal: string;
    tanggal_akhir: string;
    pengirim: string;
    material_id: string;
    penerima: string;
  }
) {
  const ydb = gudangTahunDb(tahun);
  const { slocMap, materialMap, materials } = getMasterLookups();

  const coveredCodes = new Set<string>();
  const allMovements: Array<{
    sort_ts: string;
    sort_id: number;
    tanggal_iso: string;
    tanggal_fmt: string;
    kode_dokumen: string;
    jenis_transaksi: string;
    pengirim: string;
    penerima: string;
    material_id: number;
    material_kode: string;
    material_nama: string;
    satuan: string;
    jumlah: number;
    status: string;
    status_class: string;
    keterangan: string;
  }> = [];

  const normIso = (raw: unknown): string => {
    const s = String(raw || '').trim();
    const iso = parseFlexibleDateToIso(s);
    if (iso) return iso;
    const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
    return m ? m[1] : s.slice(0, 10);
  };

  // 1. Direct Pengiriman & Penerimaan Documents (item-level, 1 row per material per document)
  const rawDocs = ydb.prepare('SELECT * FROM material_stock_document ORDER BY id DESC').all() as any[];
  const docItemStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ? ORDER BY id');
  for (const d of rawDocs) {
    if (d.document_code) coveredCodes.add(String(d.document_code));
    const items = docItemStmt.all(d.id) as Array<{ material_id: number; jumlah: number }>;
    const tIso = normIso(d.transaction_date || d.created_at);
    const sSloc = d.sender_sloc_id ? slocMap.get(Number(d.sender_sloc_id))?.kode || `#${d.sender_sloc_id}` : '';
    const rSloc = d.receiver_sloc_id ? slocMap.get(Number(d.receiver_sloc_id))?.kode || `#${d.receiver_sloc_id}` : '';
    const pengirim = d.sender_type === 'vendor'
      ? `${d.sender_name || 'Vendor'} (Vendor)`
      : `${d.sender_name || '-'}${sSloc ? ` (${sSloc})` : ''}`;
    const penerima = d.receiver_type === 'vendor'
      ? `${d.receiver_name || 'Vendor'} (Vendor)`
      : `${d.receiver_name || '-'}${rSloc ? ` (${rSloc})` : ''}`;
    const jenisTransaksi = d.sender_type === 'vendor'
      ? 'Penerimaan Vendor'
      : d.receiver_type === 'vendor'
        ? 'Pengembalian Vendor'
        : 'Pengiriman / Mutasi';

    for (const it of items) {
      const mat = materialMap.get(Number(it.material_id));
      allMovements.push({
        sort_ts: String(d.created_at || tIso),
        sort_id: Number(d.id) * 1000 + Number(it.material_id),
        tanggal_iso: tIso,
        tanggal_fmt: fmtDateOnly(tIso),
        kode_dokumen: String(d.document_code || `DOC-${d.id}`),
        jenis_transaksi: jenisTransaksi,
        pengirim,
        penerima,
        material_id: Number(it.material_id),
        material_kode: mat?.kode || `#${it.material_id}`,
        material_nama: mat?.nama || 'Material',
        satuan: (mat?.satuan || '').toUpperCase(),
        jumlah: Number(it.jumlah || 0),
        status: 'Selesai',
        status_class: 'status-ok',
        keterangan: String(d.keterangan || ''),
      });
    }
  }

  // 2. Transfer Antar SLOC Requests (item-level, 1 row per material per transfer)
  const rawTransfers = ydb.prepare('SELECT * FROM material_stock_transfer_request ORDER BY id DESC').all() as any[];
  const trItemStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ? ORDER BY id');
  for (const t of rawTransfers) {
    if (t.request_code) coveredCodes.add(String(t.request_code));
    const items = trItemStmt.all(t.id) as Array<{ material_id: number; jumlah: number }>;
    const tIso = normIso(t.transaction_date || t.created_at);
    const sSloc = slocMap.get(Number(t.sender_sloc_id))?.kode || `#${t.sender_sloc_id}`;
    const rSloc = slocMap.get(Number(t.receiver_sloc_id))?.kode || `#${t.receiver_sloc_id}`;
    const pengirim = `${t.sender_user_name || '-'} (${sSloc})`;
    const penerima = `${t.receiver_user_name || '-'} (${rSloc})`;
    const statusLabel = t.status === 'accepted' ? 'Disetujui' : t.status === 'rejected' ? 'Ditolak' : 'Menunggu';
    const statusClass = t.status === 'accepted' ? 'status-ok' : t.status === 'rejected' ? 'status-err' : 'status-warn';

    for (const it of items) {
      const mat = materialMap.get(Number(it.material_id));
      allMovements.push({
        sort_ts: String(t.created_at || tIso),
        sort_id: Number(t.id) * 1000 + Number(it.material_id),
        tanggal_iso: tIso,
        tanggal_fmt: fmtDateOnly(tIso),
        kode_dokumen: String(t.request_code || `TRF-${t.id}`),
        jenis_transaksi: 'Transfer Antar SLOC',
        pengirim,
        penerima,
        material_id: Number(it.material_id),
        material_kode: mat?.kode || `#${it.material_id}`,
        material_nama: mat?.nama || 'Material',
        satuan: (mat?.satuan || '').toUpperCase(),
        jumlah: Number(it.jumlah || 0),
        status: statusLabel,
        status_class: statusClass,
        keterangan: String(t.keterangan || ''),
      });
    }
  }

  // 3. Standalone material_stock_ledger rows NOT already covered by Document or Transfer (deduplicate paired keluar+masuk!)
  const rawLedger = ydb.prepare('SELECT * FROM material_stock_ledger ORDER BY id DESC').all() as any[];
  const unpairedByCodeMat = new Map<string, { keluar?: any; masuk?: any }>();
  const singleLedgerRows: any[] = [];

  for (const l of rawLedger) {
    const tc = String(l.transfer_code || '').trim();
    if (tc && coveredCodes.has(tc)) continue; // Already represented — zero duplicates!
    if (tc) {
      const pairKey = `${tc}::${Number(l.material_id)}`;
      const entry = unpairedByCodeMat.get(pairKey) || {};
      if (l.jenis === 'keluar' && !entry.keluar) {
        entry.keluar = l;
        unpairedByCodeMat.set(pairKey, entry);
      } else if (l.jenis === 'masuk' && !entry.masuk) {
        entry.masuk = l;
        unpairedByCodeMat.set(pairKey, entry);
      } else {
        singleLedgerRows.push(l);
      }
    } else {
      singleLedgerRows.push(l);
    }
  }

  for (const [pairKey, pair] of unpairedByCodeMat.entries()) {
    const base = pair.keluar || pair.masuk;
    if (!base) continue;
    const mat = materialMap.get(Number(base.material_id));
    const tIso = normIso(base.created_at);
    const kSloc = pair.keluar ? slocMap.get(Number(pair.keluar.sloc_id))?.kode || `#${pair.keluar.sloc_id}` : '';
    const mSloc = pair.masuk ? slocMap.get(Number(pair.masuk.sloc_id))?.kode || `#${pair.masuk.sloc_id}` : '';
    const kActor = pair.keluar ? (pair.keluar.actor_user_name || pair.keluar.user_name || 'Gudang') : '';
    const mActor = pair.masuk ? (pair.masuk.actor_user_name || pair.masuk.user_name || 'Gudang') : '';
    const tc = pairKey.split('::')[0];

    allMovements.push({
      sort_ts: String(base.created_at || tIso),
      sort_id: Number(base.id),
      tanggal_iso: tIso,
      tanggal_fmt: fmtDateOnly(tIso),
      kode_dokumen: tc,
      jenis_transaksi: pair.keluar && pair.masuk ? 'Mutasi Antar SLOC' : (pair.masuk ? 'Stok Masuk' : 'Stok Keluar'),
      pengirim: pair.keluar ? `${kActor} (${kSloc})` : 'Penyesuaian / Masuk',
      penerima: pair.masuk ? `${mActor} (${mSloc})` : 'Pengeluaran / Realisasi',
      material_id: Number(base.material_id),
      material_kode: mat?.kode || `#${base.material_id}`,
      material_nama: mat?.nama || 'Material',
      satuan: (mat?.satuan || '').toUpperCase(),
      jumlah: Number(base.jumlah || 0),
      status: pair.keluar && pair.masuk ? 'Selesai' : (pair.masuk ? 'Masuk' : 'Keluar'),
      status_class: pair.keluar && !pair.masuk ? 'status-err' : 'status-ok',
      keterangan: String(base.keterangan || ''),
    });
  }

  for (const l of singleLedgerRows) {
    const mat = materialMap.get(Number(l.material_id));
    const tIso = normIso(l.created_at);
    const slocKode = slocMap.get(Number(l.sloc_id))?.kode || `#${l.sloc_id}`;
    const actor = l.actor_user_name || l.user_name || 'Gudang';
    const isMasuk = l.jenis === 'masuk';

    allMovements.push({
      sort_ts: String(l.created_at || tIso),
      sort_id: Number(l.id),
      tanggal_iso: tIso,
      tanggal_fmt: fmtDateOnly(tIso),
      kode_dokumen: String(l.transfer_code || `MUT-${l.id}`),
      jenis_transaksi: isMasuk ? 'Stok Masuk' : 'Stok Keluar',
      pengirim: isMasuk ? 'Penyesuaian / Masuk' : `${actor} (${slocKode})`,
      penerima: isMasuk ? `${actor} (${slocKode})` : 'Pengeluaran / Realisasi',
      material_id: Number(l.material_id),
      material_kode: mat?.kode || `#${l.material_id}`,
      material_nama: mat?.nama || 'Material',
      satuan: (mat?.satuan || '').toUpperCase(),
      jumlah: Number(l.jumlah || 0),
      status: isMasuk ? 'Masuk' : 'Keluar',
      status_class: isMasuk ? 'status-ok' : 'status-err',
      keterangan: String(l.keterangan || ''),
    });
  }

  // Sort newest first
  allMovements.sort((a, b) =>
    b.tanggal_iso.localeCompare(a.tanggal_iso) ||
    b.sort_ts.localeCompare(a.sort_ts) ||
    b.sort_id - a.sort_id
  );

  // Collect filter dropdown options from ALL movements in the year
  const pengirimSet = new Set<string>();
  const penerimaSet = new Set<string>();
  const usedMatIds = new Set<number>();
  for (const m of allMovements) {
    if (m.pengirim) pengirimSet.add(m.pengirim);
    if (m.penerima) penerimaSet.add(m.penerima);
    usedMatIds.add(m.material_id);
  }
  const pengirimOptions = Array.from(pengirimSet).sort((a, b) => a.localeCompare(b));
  const penerimaOptions = Array.from(penerimaSet).sort((a, b) => a.localeCompare(b));
  const materialOptions = materials.filter((m) => usedMatIds.size === 0 || usedMatIds.has(Number(m.id)));

  // Apply active filters
  const fStart = filters.tanggal_awal.trim();
  const fEnd = filters.tanggal_akhir.trim();
  const fPengirim = filters.pengirim.trim().toLowerCase();
  const fPenerima = filters.penerima.trim().toLowerCase();
  const fMatId = Number(filters.material_id || 0);

  const filtered = allMovements.filter((r) => {
    if (fStart && r.tanggal_iso < fStart) return false;
    if (fEnd && r.tanggal_iso > fEnd) return false;
    if (fPengirim && r.pengirim.toLowerCase() !== fPengirim) return false;
    if (fPenerima && r.penerima.toLowerCase() !== fPenerima) return false;
    if (fMatId > 0 && r.material_id !== fMatId) return false;
    return true;
  });

  const totalQty = filtered.reduce((acc, r) => acc + r.jumlah, 0);

  return {
    rows: filtered,
    totalCount: filtered.length,
    totalQty,
    pengirimOptions,
    penerimaOptions,
    materialOptions,
  };
}

gudangAdminRouter.get(['/laporan/transaksi', '/laporan/transaksi/', '/laporan/transaksi/index.php'], (req, res) => {
  const common = getCommonLocals(req, res, 'laporan');
  const tanggal_awal = String(req.query.tanggal_awal || '').trim();
  const tanggal_akhir = String(req.query.tanggal_akhir || '').trim();
  const pengirim = String(req.query.pengirim || '').trim();
  const material_id = String(req.query.material_id || '').trim();
  const penerima = String(req.query.penerima || '').trim();

  const data = queryLaporanPergerakanRows(common.tahun, {
    tanggal_awal,
    tanggal_akhir,
    pengirim,
    material_id,
    penerima,
  });

  const baseUrl = buildQueryBaseUrl('/gudang/admin/laporan/transaksi/', {
    tahun: common.tahun,
    tanggal_awal,
    tanggal_akhir,
    pengirim,
    material_id,
    penerima,
  });
  const { rows, pagination } = paginateArray(data.rows, req.query.page, baseUrl);

  res.render('gudang/admin/laporan', {
    ...common,
    section: 'transaksi',
    pageTitle: 'Laporan Pergerakan Barang',
    rows,
    totalCount: data.totalCount,
    totalQty: data.totalQty,
    pengirimOptions: data.pengirimOptions,
    penerimaOptions: data.penerimaOptions,
    materialOptions: data.materialOptions,
    tanggal_awal,
    tanggal_akhir,
    pengirim,
    material_id,
    penerima,
    pagination,
  });
});

gudangAdminRouter.get('/laporan/transaksi/export.xlsx', async (req, res) => {
  const tahun = resolveTahun(req.query.tahun || req.session.tahun);
  const tanggal_awal = String(req.query.tanggal_awal || '').trim();
  const tanggal_akhir = String(req.query.tanggal_akhir || '').trim();
  const pengirim = String(req.query.pengirim || '').trim();
  const material_id = String(req.query.material_id || '').trim();
  const penerima = String(req.query.penerima || '').trim();

  const data = queryLaporanPergerakanRows(tahun, {
    tanggal_awal,
    tanggal_akhir,
    pengirim,
    material_id,
    penerima,
  });

  const filterParts: string[] = [];
  if (tanggal_awal || tanggal_akhir) filterParts.push(`Periode: ${tanggal_awal || 'awal'} s/d ${tanggal_akhir || 'akhir'}`);
  if (pengirim) filterParts.push(`Pengirim: ${pengirim}`);
  if (penerima) filterParts.push(`Penerima: ${penerima}`);
  if (material_id) {
    const m = getMasterLookups().materialMap.get(Number(material_id));
    if (m) filterParts.push(`Material: ${m.kode} — ${m.nama}`);
  }

  const buf = await buildStyledWorkbookBuffer({
    sheetName: `Pergerakan ${tahun}`,
    title: `LAPORAN PERGERAKAN BARANG — TAHUN ${tahun}`,
    subtitle: `Diekspor pada ${fmtDateOnly(new Date().toISOString().slice(0, 10))} · Total ${data.totalCount} transaksi (${fmtQty(data.totalQty)})${filterParts.length ? ' · ' + filterParts.join(' | ') : ''}`,
    columns: [
      { header: 'Tanggal', key: 'tanggal_fmt', width: 14, align: 'center' },
      { header: 'No_Dokumen', key: 'kode_dokumen', width: 20 },
      { header: 'Jenis_Transaksi', key: 'jenis_transaksi', width: 20 },
      { header: 'Pengirim', key: 'pengirim', width: 24 },
      { header: 'Penerima', key: 'penerima', width: 24 },
      { header: 'Kode_Material', key: 'material_kode', width: 16 },
      { header: 'Nama_Material', key: 'material_nama', width: 26 },
      { header: 'Jumlah', key: 'jumlah', width: 14, numFmt: '#,##0.00', align: 'right' },
      { header: 'Satuan', key: 'satuan', width: 9, align: 'center' },
      { header: 'Status', key: 'status', width: 12, align: 'center' },
      { header: 'Keterangan', key: 'keterangan', width: 28 },
    ],
    rows: data.rows,
  });

  sendXlsx(res, `laporan-pergerakan-barang-${tahun}.xlsx`, buf);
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
  const baseUrl = buildQueryBaseUrl('/gudang/admin/aktivitas/', { tahun: common.tahun, q });

  let totalCount = 0;
  let rows: any[] = [];
  if (q) {
    const pat = `%${q}%`;
    totalCount = Number(
      (
        ydb
          .prepare("SELECT COUNT(*) AS c FROM aktivitas WHERE user_name LIKE ? OR modul LIKE ? OR aksi LIKE ? OR COALESCE(detail,'') LIKE ?")
          .get(pat, pat, pat, pat) as any
      )?.c ?? 0
    );
    const pagination = buildPagination(totalCount, req.query.page, baseUrl);
    rows = ydb
      .prepare("SELECT * FROM aktivitas WHERE user_name LIKE ? OR modul LIKE ? OR aksi LIKE ? OR COALESCE(detail,'') LIKE ? ORDER BY id DESC LIMIT ? OFFSET ?")
      .all(pat, pat, pat, pat, pagination.pageSize, pagination.offset);
    return res.render('gudang/admin/aktivitas', { ...common, rows, q, pagination });
  }

  totalCount = Number((ydb.prepare('SELECT COUNT(*) AS c FROM aktivitas').get() as any)?.c ?? 0);
  const pagination = buildPagination(totalCount, req.query.page, baseUrl);
  rows = ydb.prepare('SELECT * FROM aktivitas ORDER BY id DESC LIMIT ? OFFSET ?').all(pagination.pageSize, pagination.offset);

  res.render('gudang/admin/aktivitas', { ...common, rows, q, pagination });
});
