import bcrypt from 'bcryptjs';
import crypto from 'node:crypto';
import type { Request, Response, NextFunction } from 'express';
import { usersDb } from './db.ts';

export interface AppUser {
  id: number;
  username: string;
  role: 'admin' | 'user';
  is_active: number;
  theme: 'light' | 'dark' | 'system';
}

declare module 'express-session' {
  interface SessionData {
    uid?: number;
    csrf?: string;
    tahun?: number;
    flash?: Record<string, string>;
    ui_state?: Record<string, any>;
  }
}

export function verifyPhpBcrypt(password: string, hash: string): boolean {
  if (!hash) return false;
  const normalized = hash.replace(/^\$2y\$/, '$2a$');
  try {
    return bcrypt.compareSync(password, normalized);
  } catch {
    return false;
  }
}

export function hashPassword(password: string): string {
  return bcrypt.hashSync(password, 10);
}

export function findUserByUsername(username: string): (AppUser & { password_hash: string }) | null {
  const u = usersDb()
    .prepare('SELECT id, username, password_hash, role, is_active, theme FROM users WHERE username = ?')
    .get(username) as any;
  if (!u) return null;
  const role = u.role === 'admin' ? 'admin' : 'user';
  const theme = ['light', 'dark', 'system'].includes(u.theme) ? u.theme : 'system';
  return {
    id: Number(u.id),
    username: String(u.username),
    password_hash: String(u.password_hash),
    role,
    is_active: Number(u.is_active),
    theme,
  };
}

export function currentUser(req: Request): AppUser | null {
  if (!req.session?.uid) return null;
  const row = usersDb()
    .prepare('SELECT id, username, role, is_active, theme FROM users WHERE id = ?')
    .get(req.session.uid) as any;

  if (!row || !Number(row.is_active)) {
    req.session.uid = undefined;
    return null;
  }
  const role = row.role === 'admin' ? 'admin' : 'user';
  const theme = ['light', 'dark', 'system'].includes(row.theme) ? row.theme : 'system';
  return {
    id: Number(row.id),
    username: String(row.username),
    role,
    is_active: Number(row.is_active),
    theme,
  };
}

export function getHomeUrl(user: AppUser): string {
  return user.role === 'admin' ? '/gudang/admin/' : '/gudang/user/';
}

export function ensureCsrf(req: Request): string {
  if (!req.session.csrf) {
    req.session.csrf = crypto.randomBytes(24).toString('hex');
  }
  return req.session.csrf;
}

export function setFlash(req: Request, key: string, msg: string): void {
  if (!req.session.flash) req.session.flash = {};
  req.session.flash[key] = msg;
}

export function popFlash(req: Request, key: string): string | null {
  if (!req.session.flash || !req.session.flash[key]) return null;
  const val = req.session.flash[key];
  delete req.session.flash[key];
  return val;
}

export function loginAttempt(
  req: Request,
  username: string,
  password: string
): { ok: true; user: AppUser } | { ok: false; error: string } {
  const user = findUserByUsername(username.trim());
  const dummyHash = '$2a$10$invalidinvalidinvalidinvalidinvalidinvalidinvalidinvalidinv';
  const ok = verifyPhpBcrypt(password, user?.password_hash ?? dummyHash);

  if (!user || !ok || !user.is_active) {
    return { ok: false, error: 'Username atau password salah.' };
  }

  req.session.uid = user.id;
  usersDb().prepare("UPDATE users SET last_login = datetime('now') WHERE id = ?").run(user.id);

  const { password_hash: _, ...cleanUser } = user;
  return { ok: true, user: cleanUser };
}

export function requireLogin(req: Request, res: Response, next: NextFunction): void {
  const user = currentUser(req);
  if (!user) {
    res.redirect('/index.php');
    return;
  }
  res.locals.user = user;
  next();
}

export function requireGudangAccess(req: Request, res: Response, next: NextFunction): void {
  const user = currentUser(req);
  if (!user) {
    res.redirect('/index.php');
    return;
  }
  res.locals.user = user;
  next();
}

export function requireGudangAdmin(req: Request, res: Response, next: NextFunction): void {
  const user = currentUser(req);
  if (!user) {
    res.redirect('/index.php');
    return;
  }
  if (user.role !== 'admin') {
    res.status(403).send('Akses ditolak. Hanya admin yang dapat mengakses halaman ini.');
    return;
  }
  res.locals.user = user;
  next();
}
