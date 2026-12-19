import { DatabaseSync } from 'node:sqlite';
import fs from 'node:fs';
import path from 'node:path';

export const ROOT_DIR = process.cwd();
export const DATA_DIR = path.join(ROOT_DIR, 'data');
export const BACKUP_DIR = path.join(DATA_DIR, 'backups');

const dbCache = new Map<string, DatabaseSync>();
let materialJenisInitialized = false;

function openSqlite(filePath: string): DatabaseSync {
  const cached = dbCache.get(filePath);
  if (cached) return cached;
  const dir = path.dirname(filePath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
  const db = new DatabaseSync(filePath);
  try {
    db.exec('PRAGMA busy_timeout = 5000');
    db.exec('PRAGMA foreign_keys = ON');
  } catch {
    // ignore pragma errors
  }
  dbCache.set(filePath, db);
  return db;
}

export function usersDb(): DatabaseSync {
  const db = openSqlite(path.join(DATA_DIR, 'users', 'users.sqlite'));
  db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT NOT NULL UNIQUE COLLATE NOCASE,
      password_hash TEXT NOT NULL,
      role TEXT NOT NULL CHECK(role IN ('admin','user')),
      department TEXT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      created_by INTEGER NULL,
      last_login TEXT NULL,
      theme TEXT NOT NULL DEFAULT 'system'
    );
    CREATE TABLE IF NOT EXISTS login_rate_limits (
      bucket TEXT PRIMARY KEY,
      failures INTEGER NOT NULL DEFAULT 0,
      window_started INTEGER NOT NULL,
      locked_until INTEGER NOT NULL DEFAULT 0
    );
  `);
  return db;
}

export function masterDb(): DatabaseSync {
  const db = openSqlite(path.join(DATA_DIR, 'master', 'master.sqlite'));
  db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT NOT NULL UNIQUE COLLATE NOCASE,
      password_hash TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'master',
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      last_login TEXT NULL,
      theme TEXT NOT NULL DEFAULT 'system'
    );
    CREATE TABLE IF NOT EXISTS konfigurasi (
      kunci TEXT PRIMARY KEY,
      nilai TEXT NOT NULL,
      updated_at TEXT NOT NULL DEFAULT (datetime('now')),
      updated_by INTEGER NULL
    );
  `);
  return db;
}

export function gudangDb(): DatabaseSync {
  const db = openSqlite(path.join(DATA_DIR, 'gudang', 'gudang.sqlite'));
  if (!materialJenisInitialized) {
    materialJenisInitialized = true;
    ensureMaterialJenisTable(db);
  }
  return db;
}

function ensureMaterialJenisTable(db: DatabaseSync): void {
  try {
    db.exec(`
      CREATE TABLE IF NOT EXISTS material_jenis (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL UNIQUE COLLATE NOCASE,
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL DEFAULT (datetime('now'))
      );
    `);
    const existingCount = Number((db.prepare('SELECT COUNT(*) AS c FROM material_jenis').get() as any)?.c ?? 0);
    if (existingCount === 0) {
      const distinctRows = db
        .prepare("SELECT DISTINCT TRIM(jenis) AS nama FROM material WHERE jenis IS NOT NULL AND TRIM(jenis) != '' ORDER BY nama")
        .all() as Array<{ nama: string }>;
      const ins = db.prepare('INSERT OR IGNORE INTO material_jenis (nama, is_active) VALUES (?, 1)');
      for (const r of distinctRows) {
        if (r.nama) ins.run(r.nama);
      }
    }
  } catch {
    // ignore if material table does not exist yet
  }
}

export function getMaterialJenisList(): Array<{ id: number; nama: string }> {
  const db = gudangDb();
  ensureMaterialJenisTable(db);
  return db
    .prepare('SELECT id, nama FROM material_jenis WHERE COALESCE(is_active,1)=1 ORDER BY nama COLLATE NOCASE')
    .all() as Array<{ id: number; nama: string }>;
}

export function getOrCreateAutoSecret(kunci: string, generator: () => string): string {
  const existing = konfigurasiGet(kunci, null);
  if (existing && existing.length >= 16) return existing;
  const generated = generator();
  konfigurasiSet(kunci, generated, null);
  return generated;
}

export function ensureDefaultAdmin(hashFn: (pw: string) => string): void {
  const udb = usersDb();
  const alreadySeeded = konfigurasiGet('default_admin_seeded', '0');
  const activeAdmins = Number(
    (udb.prepare("SELECT COUNT(*) AS c FROM users WHERE role = 'admin' AND is_active = 1").get() as any)?.c ?? 0
  );
  if (alreadySeeded === '1' && activeAdmins > 0) return;

  const existing = udb.prepare('SELECT id FROM users WHERE username = ?').get('admin') as { id?: number } | undefined;
  let adminId: number;
  if (existing && existing.id) {
    adminId = Number(existing.id);
    udb
      .prepare("UPDATE users SET password_hash = ?, role = 'admin', department = 'gudang', is_active = 1 WHERE id = ?")
      .run(hashFn('admin123'), adminId);
  } else {
    const info = udb
      .prepare(
        `INSERT INTO users (username, password_hash, role, department, is_active, theme)
         VALUES ('admin', ?, 'admin', 'gudang', 1, 'system')`
      )
      .run(hashFn('admin123'));
    adminId = Number(info.lastInsertRowid);
  }

  try {
    const logistik = gudangDb().prepare("SELECT id FROM barea WHERE kode = 'LOGISTIK' LIMIT 1").get() as { id?: number } | undefined;
    if (logistik?.id) {
      gudangDb()
        .prepare('INSERT OR IGNORE INTO gudang_user_barea (user_id, barea_id) VALUES (?, ?)')
        .run(adminId, Number(logistik.id));
    }
  } catch {
    // ignore if barea table doesn't have LOGISTIK
  }

  konfigurasiSet('default_admin_seeded', '1', adminId);
}

export function konfigurasiGet(kunci: string, defaultVal: string | null = null): string | null {
  try {
    const row = masterDb().prepare('SELECT nilai FROM konfigurasi WHERE kunci = ?').get(kunci) as { nilai?: string } | undefined;
    return row && row.nilai !== undefined ? String(row.nilai) : defaultVal;
  } catch {
    return defaultVal;
  }
}

export function konfigurasiSet(kunci: string, nilai: string, userId: number | null = null): void {
  masterDb()
    .prepare(
      `INSERT INTO konfigurasi (kunci, nilai, updated_at, updated_by)
       VALUES (?, ?, datetime('now'), ?)
       ON CONFLICT(kunci) DO UPDATE SET nilai = excluded.nilai, updated_at = datetime('now'), updated_by = excluded.updated_by`
    )
    .run(kunci, nilai, userId);
}

// ============================================================================
// Global Date Format System
// Accepts sample dates like "2026.12.19", "19/12/2026" OR patterns like "YYYY.MM.DD"
// ============================================================================
export function normalizeDateFormatInput(raw: string): string {
  const s = String(raw || '').trim();
  if (!s) return 'YYYY-MM-DD';

  // Sample date: YYYY<sep>MM<sep>DD (e.g. 2026.12.19, 2026-12-19, 2026/12/19)
  const ymd = s.match(/^(\d{4})([.\-\/\s])(\d{1,2})\2(\d{1,2})$/);
  if (ymd) {
    const sep = ymd[2];
    const p2 = Number(ymd[3]);
    const p3 = Number(ymd[4]);
    if (p2 > 12 && p3 <= 12) return `YYYY${sep}DD${sep}MM`;
    return `YYYY${sep}MM${sep}DD`;
  }

  // Sample date: DD<sep>MM<sep>YYYY or MM<sep>DD<sep>YYYY (e.g. 19.12.2026, 19/12/2026)
  const dmy = s.match(/^(\d{1,2})([.\-\/\s])(\d{1,2})\2(\d{4})$/);
  if (dmy) {
    const sep = dmy[2];
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[3]);
    if (p2 > 12 && p1 <= 12) return `MM${sep}DD${sep}YYYY`;
    return `DD${sep}MM${sep}YYYY`;
  }

  // Explicit token pattern (YYYY, MM, DD)
  const upper = s.toUpperCase();
  if (upper.includes('YYYY') && upper.includes('MM') && upper.includes('DD')) {
    return upper;
  }

  return 'YYYY-MM-DD';
}

export function getDateFormatPattern(): string {
  const saved = konfigurasiGet('gudang_date_format', 'YYYY-MM-DD');
  return saved && saved.trim() ? saved.trim() : 'YYYY-MM-DD';
}

export function fmtDate(val: unknown, patternOverride?: string): string {
  if (val === null || val === undefined) return '-';
  const raw = String(val).trim();
  if (!raw) return '-';

  const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}:\d{2}(?::\d{2})?))?/);
  if (!m) return raw;

  const [, yyyy, mm, dd, timePart] = m;
  const pattern = patternOverride || getDateFormatPattern();
  const formattedDate = pattern.replace(/YYYY/g, yyyy).replace(/MM/g, mm).replace(/DD/g, dd);
  return timePart ? `${formattedDate} ${timePart}` : formattedDate;
}

export function fmtDateOnly(val: unknown, patternOverride?: string): string {
  if (val === null || val === undefined) return '';
  const raw = String(val).trim();
  if (!raw) return '';
  const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return raw;
  const [, yyyy, mm, dd] = m;
  const pattern = patternOverride || getDateFormatPattern();
  return pattern.replace(/YYYY/g, yyyy).replace(/MM/g, mm).replace(/DD/g, dd);
}

export function parseFlexibleDateToIso(input: unknown): string | null {
  if (input === null || input === undefined) return null;
  if (input instanceof Date && !Number.isNaN(input.getTime())) {
    const y = input.getFullYear();
    const m = String(input.getMonth() + 1).padStart(2, '0');
    const d = String(input.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const s = String(input).trim();
  if (!s) return null;

  // YYYY<sep>MM<sep>DD
  const ymd = s.match(/^(\d{4})[.\-\/\s](\d{1,2})[.\-\/\s](\d{1,2})/);
  if (ymd) {
    const yyyy = ymd[1];
    const mm = String(Number(ymd[2])).padStart(2, '0');
    const dd = String(Number(ymd[3])).padStart(2, '0');
    if (Number(mm) >= 1 && Number(mm) <= 12 && Number(dd) >= 1 && Number(dd) <= 31) {
      return `${yyyy}-${mm}-${dd}`;
    }
  }

  // DD<sep>MM<sep>YYYY
  const dmy = s.match(/^(\d{1,2})[.\-\/\s](\d{1,2})[.\-\/\s](\d{4})/);
  if (dmy) {
    const a = Number(dmy[1]);
    const b = Number(dmy[2]);
    const yyyy = dmy[3];
    const pattern = getDateFormatPattern();
    let dd = a;
    let mm = b;
    if (pattern.startsWith('MM') && a <= 12 && b <= 31) {
      mm = a;
      dd = b;
    } else if (b > 12 && a <= 12) {
      mm = a;
      dd = b;
    }
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${yyyy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  }

  return null;
}

// ============================================================================
// Yearly Databases: Active Write DB vs Search Range
// ============================================================================
export function listExistingDbYears(): number[] {
  const years: number[] = [];
  const gudangDir = path.join(DATA_DIR, 'gudang');
  if (fs.existsSync(gudangDir)) {
    for (const entry of fs.readdirSync(gudangDir)) {
      if (/^\d{4}$/.test(entry)) {
        const y = parseInt(entry, 10);
        const f = path.join(gudangDir, entry, `gudang-${y}.sqlite`);
        if (fs.existsSync(f)) years.push(y);
      }
    }
  }
  return years.sort((a, b) => b - a);
}

export function gudangRangeTahun(): { mulai: number; selesai: number } {
  const existing = listExistingDbYears();
  const fallbackYear = existing[0] ?? new Date().getFullYear();
  const mulai = parseInt(konfigurasiGet('gudang_range_mulai', String(fallbackYear)) || String(fallbackYear), 10) || fallbackYear;
  const selesai = parseInt(konfigurasiGet('gudang_range_selesai', String(fallbackYear)) || String(fallbackYear), 10) || fallbackYear;
  return { mulai: Math.min(mulai, selesai), selesai: Math.max(mulai, selesai) };
}

export function getActiveDbYear(): number {
  const saved = parseInt(konfigurasiGet('gudang_active_db_year', '') || '', 10);
  const existing = listExistingDbYears();
  if (Number.isInteger(saved) && saved >= 2000 && saved <= 2100) {
    return saved;
  }
  const nowYear = new Date().getFullYear();
  if (existing.includes(nowYear)) return nowYear;
  return existing[0] ?? gudangRangeTahun().selesai;
}

export function setActiveDbYear(year: number, userId: number | null = null): void {
  konfigurasiSet('gudang_active_db_year', String(year), userId);
}

export function availableYears(): number[] {
  const range = gudangRangeTahun();
  const years = new Set<number>();
  for (let y = range.mulai; y <= range.selesai; y++) years.add(y);
  for (const y of listExistingDbYears()) years.add(y);
  years.add(getActiveDbYear());
  return Array.from(years).sort((a, b) => b - a);
}

export function getSearchYears(): number[] {
  const range = gudangRangeTahun();
  const existingSet = new Set(listExistingDbYears());
  const out: number[] = [];
  for (let y = range.selesai; y >= range.mulai; y--) {
    if (existingSet.has(y)) out.push(y);
  }
  if (out.length === 0) out.push(getActiveDbYear());
  return out;
}

export function resolveTahun(requested?: unknown): number {
  const years = availableYears();
  const range = gudangRangeTahun();
  const parsed = Number(requested);
  if (Number.isInteger(parsed) && parsed >= 2000 && parsed <= 2100) {
    if (years.includes(parsed) || (parsed >= range.mulai && parsed <= range.selesai)) {
      return parsed;
    }
  }
  return getActiveDbYear();
}

export function createYearDatabase(year: number): { created: boolean; filePath: string } {
  const filePath = path.join(DATA_DIR, 'gudang', String(year), `gudang-${year}.sqlite`);
  const existed = fs.existsSync(filePath);
  const db = openSqlite(filePath);
  ensureGudangTahunSchema(db);
  return { created: !existed, filePath };
}

export function gudangTahunDb(tahun?: number): DatabaseSync {
  const y = resolveTahun(tahun);
  const filePath = path.join(DATA_DIR, 'gudang', String(y), `gudang-${y}.sqlite`);
  const db = openSqlite(filePath);
  ensureGudangTahunSchema(db);
  return db;
}

export function ensureGudangTahunSchema(db: DatabaseSync): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS aktivitas (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      user_id INTEGER NOT NULL,
      user_name TEXT NOT NULL,
      aksi TEXT NOT NULL,
      modul TEXT NOT NULL,
      referensi TEXT NULL,
      detail TEXT NULL,
      ip TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS rencana_kerja (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      nama TEXT NOT NULL,
      tanggal_rencana TEXT NULL,
      doc_header TEXT NULL,
      kode_aktivitas TEXT NULL,
      material_id INTEGER NULL,
      pembulatan REAL NOT NULL DEFAULT 1,
      populasi_jenis TEXT NOT NULL DEFAULT 'statement',
      dosis REAL NOT NULL DEFAULT 0,
      operator TEXT NULL DEFAULT 'none',
      operator_nilai REAL NULL DEFAULT 0,
      persentase_rkt REAL NOT NULL DEFAULT 100,
      sloc_mode TEXT NOT NULL DEFAULT 'fixed',
      barea_id INTEGER NULL,
      sloc_fixed TEXT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      created_by INTEGER NULL,
      updated_at TEXT NULL,
      updated_by INTEGER NULL
    );
    CREATE TABLE IF NOT EXISTS rencana_kerja_tahun_tanam (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      rencana_id INTEGER NOT NULL,
      tahun_tanam INTEGER NULL,
      dosis REAL NOT NULL DEFAULT 0,
      kode_aktivitas TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS rencana_kerja_blok (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      rencana_id INTEGER NOT NULL,
      tanggal TEXT NULL,
      blok_id INTEGER NOT NULL,
      blok_kode TEXT NOT NULL,
      barea_id INTEGER NULL,
      sloc_id INTEGER NULL,
      hektar REAL NULL,
      populasi INTEGER NULL,
      dosis REAL NULL,
      rkt REAL NULL,
      tabur REAL NULL,
      material_id INTEGER NULL,
      qty_une REAL NULL,
      eun TEXT NULL,
      cost_center TEXT NULL,
      wbs TEXT NULL,
      plant TEXT NULL,
      tahun_tanam INTEGER NULL,
      gl_acc TEXT NULL,
      spk TEXT NULL,
      migo TEXT NULL,
      keterangan TEXT NULL,
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS realisasi (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      rkb_id INTEGER NOT NULL,
      tanggal TEXT NOT NULL,
      material_id INTEGER NULL,
      qty_une REAL NULL,
      eun TEXT NULL,
      spk TEXT NULL,
      migo TEXT NULL,
      keterangan TEXT NULL,
      user_id INTEGER NOT NULL,
      user_name TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      rencana_id INTEGER NULL
    );
    CREATE TABLE IF NOT EXISTS migo_block_rules (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      rencana_id INTEGER NOT NULL DEFAULT 0,
      source_block TEXT NOT NULL,
      target_block TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      UNIQUE(rencana_id, source_block)
    );
    CREATE TABLE IF NOT EXISTS migo_locks (
      realisasi_id INTEGER PRIMARY KEY,
      is_locked INTEGER NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS material_stock_ledger (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      material_id INTEGER NOT NULL,
      sloc_id INTEGER NOT NULL,
      jenis TEXT NOT NULL CHECK (jenis IN ('masuk','keluar')),
      jumlah REAL NOT NULL CHECK (jumlah > 0),
      user_id INTEGER NOT NULL,
      user_name TEXT NOT NULL,
      actor_user_id INTEGER NULL,
      actor_user_name TEXT NULL,
      keterangan TEXT NULL,
      transfer_code TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS material_stock_document (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      document_code TEXT NOT NULL UNIQUE,
      transaction_date TEXT NOT NULL,
      sender_type TEXT NOT NULL,
      sender_user_id INTEGER NULL,
      sender_name TEXT NOT NULL,
      sender_sloc_id INTEGER NULL,
      receiver_type TEXT NOT NULL,
      receiver_user_id INTEGER NULL,
      receiver_name TEXT NOT NULL,
      receiver_sloc_id INTEGER NULL,
      keterangan TEXT NULL,
      actor_user_id INTEGER NULL,
      actor_user_name TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS material_stock_document_item (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      document_id INTEGER NOT NULL,
      material_id INTEGER NOT NULL,
      jumlah REAL NOT NULL CHECK(jumlah > 0)
    );
    CREATE TABLE IF NOT EXISTS material_stock_transfer (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      transfer_code TEXT NOT NULL UNIQUE,
      material_id INTEGER NOT NULL,
      jumlah REAL NOT NULL,
      source_user_id INTEGER NULL,
      source_user_name TEXT NULL,
      source_sloc_id INTEGER NULL,
      destination_user_id INTEGER NULL,
      destination_user_name TEXT NULL,
      destination_sloc_id INTEGER NULL,
      keterangan TEXT NULL,
      actor_user_id INTEGER NULL,
      actor_user_name TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS material_stock_transfer_request (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      request_code TEXT NOT NULL UNIQUE,
      transaction_date TEXT NOT NULL,
      sender_user_id INTEGER NOT NULL,
      sender_user_name TEXT NOT NULL,
      sender_sloc_id INTEGER NOT NULL,
      receiver_user_id INTEGER NOT NULL,
      receiver_user_name TEXT NOT NULL,
      receiver_sloc_id INTEGER NOT NULL,
      keterangan TEXT NULL,
      status TEXT NOT NULL DEFAULT 'pending',
      response_message TEXT NULL,
      responded_at TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS material_stock_transfer_request_item (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      request_id INTEGER NOT NULL,
      material_id INTEGER NOT NULL,
      jumlah REAL NOT NULL CHECK(jumlah > 0)
    );
    CREATE TABLE IF NOT EXISTS stok_rencana_masuk (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      transfer_code TEXT NOT NULL UNIQUE,
      rencana_id INTEGER NOT NULL,
      material_id INTEGER NOT NULL,
      sloc_id INTEGER NOT NULL,
      jumlah REAL NOT NULL,
      actor_user_id INTEGER NULL,
      actor_user_name TEXT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS tracking_rencana_kerja (
      rencana_id INTEGER PRIMARY KEY,
      created_at TEXT NOT NULL DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS tracking_rencana_kerja_rkt (
      rencana_id INTEGER NOT NULL,
      tahun INTEGER NOT NULL,
      bulan INTEGER NOT NULL,
      qty REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL DEFAULT (datetime('now')),
      updated_by TEXT NULL,
      PRIMARY KEY(rencana_id, tahun, bulan)
    );
    CREATE TABLE IF NOT EXISTS tracking_forms (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      material_id INTEGER NOT NULL DEFAULT 0,
      nama TEXT NULL,
      created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE IF NOT EXISTS tracking_form_rencana_bulanan (
      form_id INTEGER NOT NULL,
      tahun INTEGER NOT NULL,
      bulan INTEGER NOT NULL,
      rencana_id INTEGER NOT NULL,
      PRIMARY KEY(form_id,tahun,bulan,rencana_id)
    );
    CREATE TABLE IF NOT EXISTS tracking_form_rkt (
      form_id INTEGER NOT NULL,
      tahun INTEGER NOT NULL,
      bulan INTEGER NOT NULL,
      qty REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
      updated_by TEXT NULL,
      PRIMARY KEY(form_id,tahun,bulan)
    );
    CREATE TABLE IF NOT EXISTS laporan_stok_input (
      material_id INTEGER PRIMARY KEY,
      sap_awal REAL NOT NULL DEFAULT 0,
      stok_in REAL NOT NULL DEFAULT 0,
      dipinjam REAL NOT NULL DEFAULT 0,
      pinjam REAL NOT NULL DEFAULT 0,
      keterangan TEXT NULL,
      updated_at TEXT NOT NULL DEFAULT (datetime('now')),
      updated_by TEXT NULL
    );
    CREATE TABLE IF NOT EXISTS laporan_stok_sap_sloc (
      sloc_id INTEGER NOT NULL,
      material_id INTEGER NOT NULL,
      qty REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL DEFAULT (datetime('now')),
      PRIMARY KEY(sloc_id, material_id)
    );
  `);

  // Safe migration: ensure tracking_forms has `nama` column on existing year databases
  try {
    const tfCols = db.prepare('PRAGMA table_info(tracking_forms)').all() as Array<{ name: string }>;
    if (!tfCols.some((c) => c.name === 'nama')) {
      db.exec('ALTER TABLE tracking_forms ADD COLUMN nama TEXT NULL');
    }
  } catch {
    // ignore if already migrated
  }
}

export function tableExists(db: DatabaseSync, name: string): boolean {
  const row = db
    .prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name = ? LIMIT 1")
    .get(name);
  return Boolean(row);
}

export function logAktivitas(
  tahun: number,
  user: { id: number; username: string },
  aksi: string,
  modul: string,
  referensi: string | null = null,
  detail: string | null = null,
  ip: string | null = null
): void {
  try {
    gudangTahunDb(tahun)
      .prepare(
        `INSERT INTO aktivitas (user_id, user_name, aksi, modul, referensi, detail, ip)
         VALUES (?, ?, ?, ?, ?, ?, ?)`
      )
      .run(user.id, user.username, aksi, modul, referensi, detail, ip);
  } catch {
    // ignore logging failure
  }
}

export function getUserBareaIds(userId: number): number[] {
  try {
    const rows = gudangDb()
      .prepare('SELECT barea_id FROM gudang_user_barea WHERE user_id = ?')
      .all(userId) as Array<{ barea_id: number }>;
    return rows.map((r) => Number(r.barea_id));
  } catch {
    return [];
  }
}

export function getUserSlocs(userId: number): Array<{ id: number; kode: string; nama: string }> {
  try {
    return gudangDb()
      .prepare(
        `SELECT DISTINCT s.id, s.kode, COALESCE(s.nama, '') AS nama
         FROM gudang_user_barea gub
         JOIN barea_sloc bs ON bs.barea_id = gub.barea_id AND COALESCE(bs.is_active, 1) = 1
         JOIN sloc s ON s.id = bs.sloc_id AND COALESCE(s.is_active, 1) = 1
         WHERE gub.user_id = ?
         ORDER BY s.kode COLLATE NOCASE`
      )
      .all(userId) as Array<{ id: number; kode: string; nama: string }>;
  } catch {
    return [];
  }
}

export function fmtNum(val: unknown, decimals = 0): string {
  const n = Number(val ?? 0);
  if (!Number.isFinite(n)) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(n);
}

export function fmtQty(val: unknown): string {
  const n = Number(val ?? 0);
  if (!Number.isFinite(n)) return '0';
  const hasDec = Math.abs(n - Math.round(n)) > 0.0001;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: hasDec ? 2 : 0,
    maximumFractionDigits: 2,
  }).format(n);
}
