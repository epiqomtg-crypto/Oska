import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dotenv from 'dotenv';
import express from 'express';
import type { NextFunction, Request, Response } from 'express';
import type {
  AuditLog,
  BranchInfo,
  CatalogItem,
  DailyClosingRecord,
  ExcelFileDoc,
  ExcelSheetRowDoc,
  FileVisibility,
  InventoryCount,
  InventoryMode,
  InventoryStock,
  OfferItem,
  ParsedExcelResult,
  SaleRecord,
  UserProfile,
  UserRole,
} from './src/types/erp.ts';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT || 3000);
const SESSION_SECRET =
  process.env.SESSION_SECRET && process.env.SESSION_SECRET.length >= 16
    ? process.env.SESSION_SECRET
    : crypto.randomBytes(32).toString('hex');

const DATA_DIR = path.resolve(__dirname, '.data');
const STORE_PATH = path.resolve(DATA_DIR, 'erp-store.json');
if (!STORE_PATH.startsWith(DATA_DIR + path.sep)) {
  throw new Error('Ruta de almacenamiento inválida');
}

const DEFAULT_BRANCHES_SEED: BranchInfo[] = [
  { branchId: 'SUC-01', name: 'Paseo Arcos Bosques', city: 'CDMX', active: true },
  { branchId: 'SUC-02', name: 'Centtral Interlomas', city: 'EdoMéx', active: true },
  { branchId: 'SUC-03', name: 'Paseo Interlomas', city: 'EdoMéx', active: true },
  { branchId: 'SUC-04', name: 'Midtown Jalisco', city: 'Guadalajara', active: true },
  { branchId: 'SUC-05', name: 'Paseo Querétaro', city: 'Querétaro', active: true },
  { branchId: 'SUC-06', name: 'Grand Outlet Cuernavaca', city: 'Cuernavaca', active: true },
  { branchId: 'SUC-07', name: 'La isla Mérida', city: 'Mérida', active: true },
  { branchId: 'SUC-08', name: 'Grand Outlet Riviera Maya', city: 'Cancún', active: true },
  { branchId: 'SUC-09', name: 'Galerías Valle Oriente', city: 'Monterrey', active: true },
  { branchId: 'SUC-10', name: 'Punto Valle Monterrey', city: 'Monterrey', active: true },
  { branchId: 'SUC-11', name: 'Paseo Central Chihuahua', city: 'Chihuahua', active: true },
];

interface StoredUser extends UserProfile {
  username: string;
  passwordHash: string;
}

interface CatalogCostRow {
  ean: number;
  costo: number;
  sourceFileId?: string;
}

interface SaleCostRow {
  saleId: string;
  costo: number;
  costoFinal: number;
}

interface ErpDatabaseStore {
  authConfig: {
    adminPasscodeHash: string | null;
    defaultBranchPasscodeHash: string | null;
    branchPasscodeHashes: Record<string, string>;
  };
  branches: BranchInfo[];
  users: StoredUser[];
  excel_files: ExcelFileDoc[];
  excel_sheet_rows: ExcelSheetRowDoc[];
  catalog_items: CatalogItem[];
  catalog_costs: CatalogCostRow[];
  offers: OfferItem[];
  sales_records: SaleRecord[];
  sales_costs: SaleCostRow[];
  inventory_stock: InventoryStock[];
  inventory_counts: InventoryCount[];
  daily_closings: DailyClosingRecord[];
  audit_logs: AuditLog[];
}

function createEmptyStore(): ErpDatabaseStore {
  return {
    authConfig: {
      adminPasscodeHash: null,
      defaultBranchPasscodeHash: null,
      branchPasscodeHashes: {},
    },
    branches: DEFAULT_BRANCHES_SEED.map((b) => ({
      ...b,
      updatedAt: new Date().toISOString(),
    })),
    users: [],
    excel_files: [],
    excel_sheet_rows: [],
    catalog_items: [],
    catalog_costs: [],
    offers: [],
    sales_records: [],
    sales_costs: [],
    inventory_stock: [],
    inventory_counts: [],
    daily_closings: [],
    audit_logs: [],
  };
}

function loadStore(): ErpDatabaseStore {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  if (!fs.existsSync(STORE_PATH)) {
    const initial = createEmptyStore();
    saveStore(initial);
    return initial;
  }
  try {
    const raw = fs.readFileSync(STORE_PATH, 'utf8');
    const parsed = JSON.parse(raw) as Partial<ErpDatabaseStore>;
    const empty = createEmptyStore();
    return {
      authConfig: {
        adminPasscodeHash: parsed.authConfig?.adminPasscodeHash ?? null,
        defaultBranchPasscodeHash: parsed.authConfig?.defaultBranchPasscodeHash ?? null,
        branchPasscodeHashes: parsed.authConfig?.branchPasscodeHashes ?? {},
      },
      branches:
        Array.isArray(parsed.branches) && parsed.branches.length > 0
          ? parsed.branches
          : empty.branches,
      users: Array.isArray(parsed.users) ? parsed.users : [],
      excel_files: Array.isArray(parsed.excel_files) ? parsed.excel_files : [],
      excel_sheet_rows: Array.isArray(parsed.excel_sheet_rows)
        ? parsed.excel_sheet_rows
        : [],
      catalog_items: Array.isArray(parsed.catalog_items) ? parsed.catalog_items : [],
      catalog_costs: Array.isArray(parsed.catalog_costs) ? parsed.catalog_costs : [],
      offers: Array.isArray(parsed.offers) ? parsed.offers : [],
      sales_records: Array.isArray(parsed.sales_records) ? parsed.sales_records : [],
      sales_costs: Array.isArray(parsed.sales_costs) ? parsed.sales_costs : [],
      inventory_stock: Array.isArray(parsed.inventory_stock) ? parsed.inventory_stock : [],
      inventory_counts: Array.isArray(parsed.inventory_counts) ? parsed.inventory_counts : [],
      daily_closings: Array.isArray(parsed.daily_closings) ? parsed.daily_closings : [],
      audit_logs: Array.isArray(parsed.audit_logs) ? parsed.audit_logs : [],
    };
  } catch {
    const fallback = createEmptyStore();
    saveStore(fallback);
    return fallback;
  }
}

function saveStore(store: ErpDatabaseStore): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  const tmpPath = path.resolve(DATA_DIR, `erp-store.${process.pid}.tmp`);
  if (!tmpPath.startsWith(DATA_DIR + path.sep)) {
    throw new Error('Ruta temporal inválida');
  }
  fs.writeFileSync(tmpPath, JSON.stringify(store), 'utf8');
  fs.renameSync(tmpPath, STORE_PATH);
}

let dbStore = loadStore();

function hashPasscode(secret: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(secret, salt, 64).toString('hex');
  return `${salt}:${derived}`;
}

function verifyPasscode(secret: string, storedHash: string | null | undefined): boolean {
  if (!storedHash || !storedHash.includes(':')) return false;
  const [salt, keyHex] = storedHash.split(':');
  if (!salt || !keyHex) return false;
  const expectedBuf = Buffer.from(keyHex, 'hex');
  const actualBuf = crypto.scryptSync(secret, salt, 64);
  if (expectedBuf.length !== actualBuf.length) return false;
  return crypto.timingSafeEqual(expectedBuf, actualBuf);
}

function timingSafeTextMatch(a: string, b: string): boolean {
  const bufA = Buffer.from(a, 'utf8');
  const bufB = Buffer.from(b, 'utf8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

interface SessionPayload {
  uid: string;
  role: UserRole;
  branchId: string;
  displayName: string;
  username: string;
  exp: number;
}

function signSessionToken(payload: Omit<SessionPayload, 'exp'>): string {
  const full: SessionPayload = {
    ...payload,
    exp: Date.now() + 24 * 60 * 60 * 1000,
  };
  const encoded = Buffer.from(JSON.stringify(full), 'utf8').toString('base64url');
  const sig = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(encoded)
    .digest('base64url');
  return `${encoded}.${sig}`;
}

function verifySessionToken(token: string): SessionPayload | null {
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const [encoded, sig] = parts;
  if (!encoded || !sig) return null;
  const expectedSig = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(encoded)
    .digest('base64url');
  if (!timingSafeTextMatch(sig, expectedSig)) return null;
  try {
    const parsed = JSON.parse(
      Buffer.from(encoded, 'base64url').toString('utf8')
    ) as SessionPayload;
    if (!parsed || typeof parsed.uid !== 'string' || typeof parsed.exp !== 'number') {
      return null;
    }
    if (Date.now() > parsed.exp) return null;
    return parsed;
  } catch {
    return null;
  }
}

function sanitizeId(raw: string): string {
  return String(raw || '')
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 120) || 'id';
}

function normPlaza(raw: unknown): string {
  const v = String(raw || '').trim().toUpperCase();
  if (!v) return 'SUC-04';
  if (v === 'GUADALAJARA' || v === 'MIDTOWN' || v === 'MIDTOWN JALISCO') return 'SUC-04';
  return v.slice(0, 24);
}

function round2(n: number): number {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function todayISO(): string {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(
    d.getDate()
  ).padStart(2, '0')}`;
}

function claveMesFromISO(fecha: string): number {
  const clean = String(fecha || '').replace(/[^\d]/g, '');
  if (clean.length >= 6) return Number(clean.slice(0, 6)) || 202601;
  const now = new Date();
  return Number(`${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}`);
}

function pushAuditLog(
  actorUid: string,
  actorName: string,
  action: string,
  targetType: string,
  targetId: string,
  summary: string
): void {
  dbStore.audit_logs.unshift({
    logId: `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    actorUid: sanitizeId(actorUid),
    actorName: (actorName || 'Usuario').slice(0, 120),
    action: action.slice(0, 80),
    targetType: targetType.slice(0, 60),
    targetId: sanitizeId(targetId),
    summary: summary.slice(0, 300),
    createdAt: new Date().toISOString(),
  });
  if (dbStore.audit_logs.length > 500) {
    dbStore.audit_logs = dbStore.audit_logs.slice(0, 500);
  }
}

interface AuthedRequest extends Request {
  user?: UserProfile;
}

function requireAuth(req: AuthedRequest, res: Response, next: NextFunction): void {
  const authHeader = req.headers.authorization || '';
  const token = authHeader.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';
  if (!token) {
    res.status(401).json({ error: 'Sesión requerida. Inicia sesión en la plataforma.' });
    return;
  }
  const session = verifySessionToken(token);
  if (!session) {
    res.status(401).json({ error: 'Tu sesión expiró o no es válida.' });
    return;
  }

  // If named user, verify they are still active and reflect updated role/branch
  const storedUser = dbStore.users.find((u) => u.uid === session.uid);
  if (storedUser) {
    if (!storedUser.active) {
      res.status(403).json({ error: 'Tu cuenta ha sido suspendida por el administrador.' });
      return;
    }
    req.user = {
      uid: storedUser.uid,
      username: storedUser.username,
      email: storedUser.email,
      displayName: storedUser.displayName,
      role: storedUser.role,
      branchId: storedUser.branchId,
      active: storedUser.active,
    };
    next();
    return;
  }

  req.user = {
    uid: session.uid,
    username: session.username,
    email: `${session.username}@epiqo.local`,
    displayName: session.displayName,
    role: session.role,
    branchId: session.branchId,
    active: true,
  };
  next();
}

function canViewExcelFile(user: UserProfile, f: ExcelFileDoc): boolean {
  if (user.role === 'admin') return true;
  if (f.ownerUid === user.uid) return true;
  if (f.visibility === 'all') return true;
  if (f.viewerUids.includes(user.uid) || f.editorUids.includes(user.uid)) return true;
  if (
    f.visibility === 'roles' &&
    f.viewRoles.includes(user.role) &&
    (f.allowedBranches.includes('ALL') || f.allowedBranches.includes(user.branchId))
  ) {
    return true;
  }
  return false;
}

function canEditExcelFile(user: UserProfile, f: ExcelFileDoc): boolean {
  if (user.role === 'admin') return true;
  if (f.status !== 'active') return false;
  if (f.ownerUid === user.uid || f.editorUids.includes(user.uid)) return true;
  if (
    f.visibility === 'roles' &&
    f.editRoles.includes(user.role) &&
    (f.allowedBranches.includes('ALL') || f.allowedBranches.includes(user.branchId))
  ) {
    return true;
  }
  return false;
}

function isEnvAdminConfigured(): boolean {
  return Boolean(process.env.ADMIN_PASSCODE && process.env.ADMIN_PASSCODE.trim().length > 0);
}

function isAdminPasscodeConfigured(): boolean {
  return isEnvAdminConfigured() || Boolean(dbStore.authConfig.adminPasscodeHash);
}

function isBranchPasscodeConfigured(): boolean {
  return (
    Boolean(dbStore.authConfig.defaultBranchPasscodeHash) ||
    Object.keys(dbStore.authConfig.branchPasscodeHashes).length > 0
  );
}

const app = express();
app.use(express.json({ limit: '150mb' }));

// ---------- Health ----------
app.get('/api/health', (_req, res) => {
  res.json({ ok: true, branches: dbStore.branches.length });
});

// ---------- Public Auth Status & Bootstrap ----------
app.get('/api/auth/status', (_req, res) => {
  res.json({
    adminConfigured: isAdminPasscodeConfigured(),
    branchConfigured: isBranchPasscodeConfigured(),
    envAdminOverride: isEnvAdminConfigured(),
    branches: dbStore.branches
      .filter((b) => b.active)
      .map((b) => ({
        branchId: b.branchId,
        name: b.name,
        city: b.city,
        active: b.active,
      })),
    namedUsers: dbStore.users
      .filter((u) => u.active)
      .map((u) => ({
        uid: u.uid,
        username: u.username,
        displayName: u.displayName,
        role: u.role,
        branchId: u.branchId,
      })),
  });
});

app.post('/api/auth/setup', (req, res) => {
  if (isAdminPasscodeConfigured()) {
    res.status(409).json({
      error: 'Las claves iniciales ya fueron configuradas. Usa la pantalla de inicio de sesión.',
    });
    return;
  }

  const adminPin = String(req.body?.adminPasscode || '').trim();
  const branchPin = String(req.body?.branchPasscode || '').trim();
  if (adminPin.length < 4) {
    res.status(400).json({ error: 'La clave de Administrador debe tener al menos 4 caracteres.' });
    return;
  }
  if (branchPin.length < 4) {
    res.status(400).json({ error: 'La clave de Sucursales debe tener al menos 4 caracteres.' });
    return;
  }

  dbStore.authConfig.adminPasscodeHash = hashPasscode(adminPin);
  dbStore.authConfig.defaultBranchPasscodeHash = hashPasscode(branchPin);

  const profile: UserProfile = {
    uid: 'admin_principal',
    username: 'admin',
    email: 'admin@epiqo.local',
    displayName: 'Administrador',
    role: 'admin',
    branchId: 'ALL',
    active: true,
  };

  pushAuditLog(
    profile.uid,
    profile.displayName,
    'INITIAL_SETUP',
    'auth',
    'admin_principal',
    'Configuración inicial de claves de Administrador y Sucursales'
  );
  saveStore(dbStore);

  const token = signSessionToken({
    uid: profile.uid,
    role: profile.role,
    branchId: profile.branchId,
    displayName: profile.displayName,
    username: 'admin',
  });
  res.json({ token, profile });
});

app.post('/api/auth/verify-branch', (req, res) => {
  const branchId = normPlaza(req.body?.branchId);
  const passcode = String(req.body?.passcode || '').trim();
  const branch = dbStore.branches.find((b) => b.branchId === branchId && b.active);
  if (!branch) {
    res.status(400).json({ error: 'Selecciona una sucursal válida y activa.' });
    return;
  }
  const branchHash =
    dbStore.authConfig.branchPasscodeHashes[branchId] ||
    dbStore.authConfig.defaultBranchPasscodeHash;
  if (!branchHash) {
    res.status(400).json({
      error:
        'Las claves de sucursal aún no están configuradas. El administrador debe definirlas primero.',
    });
    return;
  }
  if (!passcode || !verifyPasscode(passcode, branchHash)) {
    res.status(401).json({ error: `Clave incorrecta para ${branchId}.` });
    return;
  }
  res.json({ ok: true, branch });
});

app.post('/api/auth/login', (req, res) => {
  const mode = String(req.body?.mode || 'branch');
  const passcode = String(req.body?.passcode || '').trim();

  if (!passcode) {
    res.status(400).json({ error: 'Ingresa tu clave de acceso.' });
    return;
  }

  if (mode === 'admin') {
    if (!isAdminPasscodeConfigured()) {
      res.status(400).json({ error: 'Primero configura las claves iniciales de acceso.' });
      return;
    }
    const envPin = (process.env.ADMIN_PASSCODE || '').trim();
    const valid = envPin
      ? timingSafeTextMatch(passcode, envPin)
      : verifyPasscode(passcode, dbStore.authConfig.adminPasscodeHash);

    if (!valid) {
      res.status(401).json({ error: 'Clave de administrador incorrecta.' });
      return;
    }

    const profile: UserProfile = {
      uid: 'admin_principal',
      username: 'admin',
      email: 'admin@epiqo.local',
      displayName: 'Administrador',
      role: 'admin',
      branchId: 'ALL',
      active: true,
    };

    pushAuditLog(
      profile.uid,
      profile.displayName,
      'LOGIN_ADMIN',
      'auth',
      profile.uid,
      'Inicio de sesión como Administrador'
    );
    saveStore(dbStore);

    const token = signSessionToken({
      uid: profile.uid,
      role: profile.role,
      branchId: profile.branchId,
      displayName: profile.displayName,
      username: 'admin',
    });
    res.json({ token, profile });
    return;
  }

  if (mode === 'branch') {
    const branchId = normPlaza(req.body?.branchId);
    const sellerName = String(req.body?.sellerName || '').trim().slice(0, 120);
    const branch = dbStore.branches.find((b) => b.branchId === branchId && b.active);
    if (!branch) {
      res.status(400).json({ error: 'Selecciona una sucursal válida y activa.' });
      return;
    }
    const branchHash =
      dbStore.authConfig.branchPasscodeHashes[branchId] ||
      dbStore.authConfig.defaultBranchPasscodeHash;
    if (!branchHash) {
      res.status(400).json({
        error:
          'Las claves de sucursal aún no están configuradas. El administrador debe definirlas primero.',
      });
      return;
    }
    if (!verifyPasscode(passcode, branchHash)) {
      res.status(401).json({ error: `Clave incorrecta para ${branchId}.` });
      return;
    }
    if (!sellerName) {
      res.status(400).json({ error: 'Escribe el nombre del asesor para continuar.' });
      return;
    }

    const uid = sanitizeId(`suc_${branchId}_${sellerName.toLowerCase()}`);
    const profile: UserProfile = {
      uid,
      username: `${branchId.toLowerCase()}`,
      email: `${branchId.toLowerCase()}@epiqo.local`,
      displayName: sellerName,
      role: 'sucursal',
      branchId,
      active: true,
    };

    pushAuditLog(
      profile.uid,
      profile.displayName,
      'LOGIN_BRANCH',
      'auth',
      branchId,
      `Acceso de sucursal ${branchId} · Asesor ${sellerName}`
    );
    saveStore(dbStore);

    const token = signSessionToken({
      uid: profile.uid,
      role: profile.role,
      branchId: profile.branchId,
      displayName: profile.displayName,
      username: branchId.toLowerCase(),
    });
    res.json({ token, profile });
    return;
  }

  if (mode === 'user') {
    const username = String(req.body?.username || '').trim().toLowerCase();
    if (!username) {
      res.status(400).json({ error: 'Ingresa tu nombre de usuario.' });
      return;
    }
    const found = dbStore.users.find((u) => u.username.toLowerCase() === username);
    if (!found || !verifyPasscode(passcode, found.passwordHash)) {
      res.status(401).json({ error: 'Usuario o clave incorrectos.' });
      return;
    }
    if (!found.active) {
      res.status(403).json({ error: 'Usuario desactivado por el administrador.' });
      return;
    }

    const profile: UserProfile = {
      uid: found.uid,
      username: found.username,
      email: found.email,
      displayName: found.displayName,
      role: found.role,
      branchId: found.branchId,
      active: found.active,
    };

    pushAuditLog(
      profile.uid,
      profile.displayName,
      'LOGIN_USER',
      'auth',
      profile.uid,
      `Inicio de sesión nominal (${profile.role} · ${profile.branchId})`
    );
    saveStore(dbStore);

    const token = signSessionToken({
      uid: profile.uid,
      role: profile.role,
      branchId: profile.branchId,
      displayName: profile.displayName,
      username: found.username,
    });
    res.json({ token, profile });
    return;
  }

  res.status(400).json({ error: 'Modo de inicio de sesión inválido.' });
});

app.get('/api/auth/me', requireAuth, (req: AuthedRequest, res) => {
  res.json({ profile: req.user });
});

// ---------- Workspace Data ----------
app.get('/api/workspace', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  const isAdmin = user.role === 'admin';
  const isEditor = isAdmin || user.role === 'editor';

  const costByEan = new Map<number, number>();
  if (isAdmin) {
    dbStore.catalog_costs.forEach((c) => costByEan.set(c.ean, c.costo));
  }

  const catalog = dbStore.catalog_items
    .filter((c) => c.active)
    .map((c) => ({
      ...c,
      costo: isAdmin ? costByEan.get(c.ean) ?? null : null,
    }));

  const offers = dbStore.offers.filter((o) => o.active);

  const saleCostMap = new Map<string, SaleCostRow>();
  if (isAdmin) {
    dbStore.sales_costs.forEach((sc) => saleCostMap.set(sc.saleId, sc));
  }

  const sales = dbStore.sales_records
    .filter((s) => isEditor || normPlaza(s.plaza) === user.branchId)
    .map((s) => {
      const sc = isAdmin ? saleCostMap.get(s.saleId) : undefined;
      return {
        ...s,
        costo: sc ? sc.costo : null,
        costoFinal: sc ? sc.costoFinal : null,
      };
    })
    .sort((a, b) => b.fecha.localeCompare(a.fecha));

  const rawStock = dbStore.inventory_stock.filter(
    (st) => isAdmin || st.branchId === user.branchId
  );

  const stock = isAdmin
    ? rawStock.map((st) => ({ ...st, available: st.existenciaActual > 0 }))
    : rawStock.map((st) => ({
        stockId: st.stockId,
        branchId: st.branchId,
        ean: st.ean,
        nombre: st.nombre,
        marca: st.marca,
        existenciaInicial: 0,
        existenciaActual: 0,
        available: st.existenciaActual > 0,
        updatedByUid: st.updatedByUid,
      }));

  const counts = dbStore.inventory_counts
    .filter((c) => isEditor || c.branchId === user.branchId)
    .sort((a, b) => b.date.localeCompare(a.date));

  const dailyClosings = dbStore.daily_closings
    .filter((dc) => isEditor || dc.branchId === user.branchId)
    .sort((a, b) => b.date.localeCompare(a.date));

  const files = isAdmin ? dbStore.excel_files : [];

  const teamDirectory = dbStore.users
    .filter((u) => u.active)
    .map((u) => ({
      uid: u.uid,
      displayName: u.displayName,
      role: u.role,
      branchId: u.branchId,
      active: u.active,
      updatedAt: u.updatedAt,
    }));

  const branches = dbStore.branches.filter((b) => b.active);

  res.json({
    catalog,
    offers,
    sales,
    stock,
    counts,
    dailyClosings,
    files,
    teamDirectory,
    branches,
  });
});

// ---------- Excel Ingestion & RBAC (Solo Administrador) ----------
app.post('/api/excel/ingest', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({
      error: 'Solo el administrador puede cargar archivos Excel y gestionar permisos.',
    });
    return;
  }

  const parsed = req.body?.parsed as ParsedExcelResult | undefined;
  if (!parsed || !parsed.fileName) {
    res.status(400).json({ error: 'Datos de archivo Excel inválidos.' });
    return;
  }

  const visibility: FileVisibility =
    req.body?.visibility === 'private' || req.body?.visibility === 'all'
      ? req.body.visibility
      : 'roles';
  const viewRoles: UserRole[] = Array.isArray(req.body?.viewRoles)
    ? req.body.viewRoles
    : ['admin', 'editor', 'sucursal'];
  const editRoles: UserRole[] = Array.isArray(req.body?.editRoles)
    ? req.body.editRoles
    : ['admin', 'editor'];
  const allowedBranches: string[] = Array.isArray(req.body?.allowedBranches)
    ? req.body.allowedBranches
    : ['ALL'];
  const viewerUids = Array.from(
    new Set([...(Array.isArray(req.body?.viewerUids) ? req.body.viewerUids : []), user.uid])
  ).slice(0, 50);
  const editorUids = Array.from(
    new Set([...(Array.isArray(req.body?.editorUids) ? req.body.editorUids : []), user.uid])
  ).slice(0, 50);
  const stripCostsForBranch = Boolean(req.body?.stripCostsForBranch ?? true);
  const defaultBranchForStock = normPlaza(
    req.body?.defaultBranchForStock || (user.branchId !== 'ALL' ? user.branchId : 'SUC-04')
  );

  const fileId = `xls_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const now = new Date().toISOString();
  const isAdmin = true;
  const canEditCatalog = true;

  const catList = Array.isArray(parsed.catalog) ? parsed.catalog.slice(0, 100000) : [];
  const offList = Array.isArray(parsed.offers) ? parsed.offers.slice(0, 100000) : [];
  const salesList = Array.isArray(parsed.sales) ? parsed.sales.slice(0, 100000) : [];
  const stockList = Array.isArray(parsed.stock) ? parsed.stock.slice(0, 100000) : [];
  const sheetRowsList = Array.isArray(parsed.sheetRows) ? parsed.sheetRows.slice(0, 500) : [];

  const fileDoc: ExcelFileDoc = {
    fileId,
    fileName: String(parsed.fileName).slice(0, 180),
    fileType: parsed.fileType || 'OTRO',
    ownerUid: user.uid,
    ownerName: user.displayName.slice(0, 120),
    visibility,
    viewRoles,
    editRoles,
    allowedBranches,
    viewerUids,
    editorUids,
    sheetNames: Array.isArray(parsed.sheetNames) ? parsed.sheetNames.slice(0, 30) : [],
    catalogCount: catList.length,
    offersCount: offList.length,
    salesCount: salesList.length,
    stockCount: stockList.length,
    totalRows:
      catList.length + offList.length + salesList.length + stockList.length + sheetRowsList.length,
    stripCostsForBranch,
    status: 'active',
    createdAt: now,
    updatedAt: now,
  };

  dbStore.excel_files.unshift(fileDoc);

  sheetRowsList.forEach((sr, idx) => {
    dbStore.excel_sheet_rows.push({
      rowId: `r_${idx + 1}`,
      fileId,
      sheetName: String(sr.sheetName || 'Hoja1').slice(0, 80),
      rowIndex: Number(sr.rowIndex) || idx + 1,
      ownerUid: user.uid,
      visibility,
      viewRoles,
      viewerUids,
      editorUids,
      cells: sr.cells || {},
      updatedAt: now,
    });
  });

  const isPlaceholder = (txt: string | undefined) => {
    if (!txt) return true;
    const t = txt.trim().toLowerCase();
    return !t || t.startsWith('sku ') || t.startsWith('producto ') || t.startsWith('artículo ') || t === '(sin catálogo)';
  };

  const catIdx = new Map<number, number>();
  dbStore.catalog_items.forEach((c, i) => catIdx.set(c.ean, i));
  const costIdx = new Map<number, number>();
  dbStore.catalog_costs.forEach((c, i) => costIdx.set(c.ean, i));

  if (canEditCatalog) {
    catList.forEach((item) => {
      const ean = Math.round(Number(item.ean));
      if (!ean) return;
      const existingI = catIdx.get(ean);
      const prev = existingI != null ? dbStore.catalog_items[existingI] : undefined;
      const incomingPpub = round2(item.ppub);
      const incomingName = String(item.nombre || '').slice(0, 200);

      const entry: CatalogItem = {
        ean,
        sku: String(item.sku || prev?.sku || '').slice(0, 80),
        sub: String(item.sub || prev?.sub || '').slice(0, 80),
        nombre:
          (!isPlaceholder(incomingName) ? incomingName : '') ||
          prev?.nombre ||
          incomingName ||
          `SKU ${ean}`,
        linea: String(item.linea || prev?.linea || '').slice(0, 100),
        color: String(item.color || prev?.color || '').slice(0, 80),
        tallaMex: String(item.tallaMex || prev?.tallaMex || '').slice(0, 32),
        tallaUsa: String(item.tallaUsa || prev?.tallaUsa || '').slice(0, 32),
        genero: String(item.genero || prev?.genero || '').slice(0, 40),
        ppub: incomingPpub > 0 ? incomingPpub : prev?.ppub || 0,
        marca: String(item.marca || prev?.marca || '').slice(0, 80),
        sourceFileId: fileId,
        active: true,
        updatedByUid: user.uid,
        updatedAt: now,
      };
      if (existingI != null) dbStore.catalog_items[existingI] = entry;
      else {
        catIdx.set(ean, dbStore.catalog_items.length);
        dbStore.catalog_items.push(entry);
      }

      if (isAdmin && item.costo != null) {
        const incomingCosto = round2(item.costo);
        const cI = costIdx.get(ean);
        const prevCost = cI != null ? dbStore.catalog_costs[cI] : undefined;
        const resolvedCosto = incomingCosto > 0 ? incomingCosto : prevCost?.costo ?? 0;
        if (resolvedCosto > 0 || prevCost == null) {
          const costEntry: CatalogCostRow = {
            ean,
            costo: resolvedCosto,
            sourceFileId: fileId,
          };
          if (cI != null) dbStore.catalog_costs[cI] = costEntry;
          else {
            costIdx.set(ean, dbStore.catalog_costs.length);
            dbStore.catalog_costs.push(costEntry);
          }
        }
      }
    });

    const offIdx = new Map<number, number>();
    dbStore.offers.forEach((o, i) => offIdx.set(o.ean, i));
    offList.forEach((off) => {
      const ean = Math.round(Number(off.ean));
      if (!ean) return;
      const catPos = catIdx.get(ean);
      const catItem = catPos != null ? dbStore.catalog_items[catPos] : undefined;
      const ppub = catItem?.ppub || 0;
      let descuento = Math.min(1, Math.max(0, Number(off.descuento) || 0));
      let precioOferta = round2(off.precioOferta || 0);
      if (precioOferta <= 0 && descuento > 0 && ppub > 0) {
        precioOferta = round2(ppub * (1 - descuento));
      } else if (descuento <= 0 && precioOferta > 0 && ppub > 0 && precioOferta < ppub) {
        descuento = round2((ppub - precioOferta) / ppub);
      }

      const entry: OfferItem = {
        ean,
        precioOferta,
        descuento,
        disponible: off.disponible === 'NO' ? 'NO' : 'SI',
        sourceFileId: fileId,
        active: true,
        updatedAt: now,
      };
      const oI = offIdx.get(ean);
      if (oI != null) dbStore.offers[oI] = entry;
      else {
        offIdx.set(ean, dbStore.offers.length);
        dbStore.offers.push(entry);
      }
    });
  }

  const offerLookup = new Map<number, OfferItem>();
  dbStore.offers.forEach((o) => offerLookup.set(o.ean, o));

  salesList.forEach((s, idx) => {
    const ean = Math.round(Number(s.ean));
    if (!ean) return;
    const targetPlaza = user.role === 'sucursal' ? user.branchId : normPlaza(s.plaza);
    const saleId = sanitizeId(`${fileId}_s_${idx + 1}_${ean}`);
    const qtyRaw = Math.round(Number(s.cantidad) || 1);
    const cantidad = qtyRaw === 0 ? 1 : qtyRaw;

    const catPos = catIdx.get(ean);
    const catMatch = catPos != null ? dbStore.catalog_items[catPos] : undefined;
    const costPos = costIdx.get(ean);
    const costMatch = costPos != null ? dbStore.catalog_costs[costPos] : undefined;
    const offMatch = offerLookup.get(ean);

    const incomingPpub = round2(s.ppub);
    const ppub = incomingPpub > 0 ? incomingPpub : round2(catMatch?.ppub || 0);

    let dcto = Math.min(1, Math.max(0, Number(s.dcto) || 0));
    const incomingPVenta = round2(s.precioVenta);

    if (dcto <= 0 && incomingPVenta > 0 && ppub > 0 && incomingPVenta < ppub) {
      dcto = round2((ppub - incomingPVenta) / ppub);
    } else if (dcto <= 0 && incomingPVenta <= 0 && offMatch?.disponible === 'SI') {
      dcto = offMatch.descuento;
    }

    const precioVenta =
      incomingPVenta > 0
        ? incomingPVenta
        : offMatch?.disponible === 'SI' &&
          offMatch.precioOferta &&
          offMatch.precioOferta > 0 &&
          dcto === offMatch.descuento
        ? round2(offMatch.precioOferta)
        : round2(ppub * (1 - dcto));

    const impDcto = round2(Math.max(0, ppub - precioVenta));
    const impDctoFinal = round2(impDcto * cantidad);
    const incomingImporte = round2(s.importeVenta);
    const importeVenta = incomingImporte > 0 ? incomingImporte : round2(precioVenta * cantidad);
    const incomingName = String(s.nombre || '').slice(0, 200);

    dbStore.sales_records.push({
      saleId,
      fecha: String(s.fecha || todayISO()).slice(0, 10),
      claveMes: s.claveMes || claveMesFromISO(s.fecha),
      plaza: targetPlaza,
      ean,
      sku: String(s.sku || catMatch?.sku || '').slice(0, 80),
      nombre:
        (!isPlaceholder(incomingName) ? incomingName : '') ||
        catMatch?.nombre ||
        incomingName ||
        `SKU ${ean}`,
      linea: String(s.linea || catMatch?.linea || '').slice(0, 100),
      marca: String(s.marca || catMatch?.marca || '').slice(0, 80),
      tallaMex: String(s.tallaMex || catMatch?.tallaMex || '').slice(0, 32),
      ppub,
      dcto,
      impDcto,
      precioVenta,
      cantidad,
      impDctoFinal,
      importeVenta,
      folio: String(s.folio || `IMP-${idx + 1}`).slice(0, 80),
      pago: s.pago || 'TARJETA',
      montoEfectivo: round2(s.montoEfectivo || 0),
      montoTarjeta: round2(s.montoTarjeta || 0),
      vendedor: String(s.vendedor || user.displayName).slice(0, 120),
      comentarios: String(s.comentarios || '').slice(0, 300),
      clientesDia: s.clientesDia && s.clientesDia > 0 ? Math.round(s.clientesDia) : undefined,
      conversionPct: s.conversionPct != null && s.conversionPct > 0 ? round2(s.conversionPct) : undefined,
      sourceFileId: fileId,
      createdByUid: user.uid,
      createdAt: now,
    });

    if (isAdmin) {
      const incomingCost = s.costo != null ? round2(s.costo) : 0;
      const resolvedCost = incomingCost > 0 ? incomingCost : costMatch?.costo ?? 0;
      if (s.costo != null || resolvedCost > 0) {
        dbStore.sales_costs.push({
          saleId,
          costo: resolvedCost,
          costoFinal: round2(
            s.costoFinal != null && Number(s.costoFinal) > 0
              ? s.costoFinal
              : resolvedCost * cantidad
          ),
        });
      }
    }
  });

  // Auto-upsert daily closings & conversion KPI when Ventas Excel includes CLIENTES traffic column
  const incomingClosings = new Map<
    string,
    { branchId: string; date: string; totalClients: number; sellerName: string }
  >();
  if (Array.isArray(parsed.dailyClosings)) {
    parsed.dailyClosings.forEach((dc) => {
      const bId = normPlaza(dc.branchId);
      const d = String(dc.date || '').slice(0, 10);
      const cli = Math.round(Number(dc.totalClients) || 0);
      if (bId && /^\d{4}-\d{2}-\d{2}$/.test(d) && cli > 0) {
        incomingClosings.set(`${bId}|${d}`, {
          branchId: bId,
          date: d,
          totalClients: cli,
          sellerName: String(dc.sellerName || user.displayName).slice(0, 120),
        });
      }
    });
  }
  salesList.forEach((s) => {
    const cli = Math.round(Number(s.clientesDia) || 0);
    if (cli > 0) {
      const bId = normPlaza(s.plaza);
      const d = String(s.fecha || todayISO()).slice(0, 10);
      const k = `${bId}|${d}`;
      const prev = incomingClosings.get(k);
      if (!prev || cli > prev.totalClients) {
        incomingClosings.set(k, {
          branchId: bId,
          date: d,
          totalClients: cli,
          sellerName: String(s.vendedor || user.displayName).slice(0, 120),
        });
      }
    }
  });

  incomingClosings.forEach(({ branchId: bId, date: d, totalClients, sellerName }) => {
    const daySales = dbStore.sales_records.filter(
      (sr) => normPlaza(sr.plaza) === bId && String(sr.fecha || '').slice(0, 10) === d
    );
    const folios = new Set<string>();
    let pieces = 0;
    let totalSales = 0;
    let efectivo = 0;
    daySales.forEach((sr) => {
      folios.add((sr.folio || sr.saleId).trim());
      pieces += Number(sr.cantidad) || 0;
      const imp = Number(sr.importeVenta) || 0;
      totalSales += imp;
      if (sr.pago === 'EFECTIVO') efectivo += imp;
      else if (sr.pago === 'COMBINADO') efectivo += Number(sr.montoEfectivo) || 0;
    });
    const tickets = folios.size;
    const totalRounded = round2(totalSales);
    const efeRounded = round2(efectivo);
    const tarRounded = round2(totalRounded - efeRounded);
    const conversionPct = totalClients > 0 ? round2((tickets / totalClients) * 100) : null;
    const closingId = sanitizeId(`cz_${bId}_${d}`);
    const cIdx = dbStore.daily_closings.findIndex((c) => c.closingId === closingId);
    const entry: DailyClosingRecord = {
      closingId,
      branchId: bId,
      date: d,
      sellerName,
      totalClients,
      tickets,
      pieces,
      totalSales: totalRounded,
      efectivo: efeRounded,
      tarjeta: tarRounded,
      conversionPct,
      avgTicket: tickets > 0 ? round2(totalRounded / tickets) : 0,
      upt: tickets > 0 ? round2(pieces / tickets) : 0,
      createdByUid: user.uid,
      createdAt: cIdx >= 0 ? dbStore.daily_closings[cIdx].createdAt : now,
      updatedAt: now,
    };
    if (cIdx >= 0) dbStore.daily_closings[cIdx] = entry;
    else dbStore.daily_closings.unshift(entry);
  });

  const stockIdx = new Map<string, number>();
  dbStore.inventory_stock.forEach((st, i) => stockIdx.set(st.stockId, i));
  stockList.forEach((st) => {
    const targetBranch =
      user.role === 'sucursal'
        ? user.branchId
        : normPlaza(st.branchId || defaultBranchForStock);
    const ean = Math.round(Number(st.ean));
    if (!ean) return;
    const catPos = catIdx.get(ean);
    const catMatch = catPos != null ? dbStore.catalog_items[catPos] : undefined;
    const incomingName = String(st.nombre || '').slice(0, 200);
    const stockId = sanitizeId(`${targetBranch}_${ean}`);
    const qty = Math.round(Number(st.cantidad) || 0);
    const entry: InventoryStock = {
      stockId,
      branchId: targetBranch,
      ean,
      nombre:
        (!isPlaceholder(incomingName) ? incomingName : '') ||
        catMatch?.nombre ||
        incomingName ||
        `SKU ${ean}`,
      marca: String(st.marca || catMatch?.marca || '').slice(0, 80),
      existenciaInicial: qty,
      existenciaActual: qty,
      sourceFileId: fileId,
      updatedByUid: user.uid,
      updatedAt: now,
    };
    const sI = stockIdx.get(stockId);
    if (sI != null) dbStore.inventory_stock[sI] = entry;
    else {
      stockIdx.set(stockId, dbStore.inventory_stock.length);
      dbStore.inventory_stock.push(entry);
    }
  });

  pushAuditLog(
    user.uid,
    user.displayName,
    'EXCEL_INGEST',
    'excel_files',
    fileId,
    `Archivo ${fileDoc.fileName} procesado (${catList.length} catálogo, ${salesList.length} ventas, ${stockList.length} existencias)`
  );
  saveStore(dbStore);

  res.json({ file: fileDoc });
});

app.get('/api/excel/:fileId/rows', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede consultar la pestaña Excel y permisos.' });
    return;
  }
  const fileDoc = dbStore.excel_files.find((f) => f.fileId === req.params.fileId);
  if (!fileDoc) {
    res.status(404).json({ error: 'Archivo no encontrado.' });
    return;
  }
  if (!canViewExcelFile(user, fileDoc)) {
    res.status(403).json({ error: 'No tienes permiso para ver este archivo.' });
    return;
  }
  const rows = dbStore.excel_sheet_rows
    .filter((r) => r.fileId === fileDoc.fileId)
    .sort((a, b) => a.rowIndex - b.rowIndex);
  res.json({ rows });
});

app.put('/api/excel/:fileId/permissions', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede editar permisos de Excel.' });
    return;
  }
  const idx = dbStore.excel_files.findIndex((f) => f.fileId === req.params.fileId);
  if (idx < 0) {
    res.status(404).json({ error: 'Archivo no encontrado.' });
    return;
  }
  const current = dbStore.excel_files[idx];

  const now = new Date().toISOString();
  const viewerUids = Array.from(
    new Set([...(Array.isArray(req.body?.viewerUids) ? req.body.viewerUids : []), current.ownerUid])
  ).slice(0, 50);
  const editorUids = Array.from(
    new Set([...(Array.isArray(req.body?.editorUids) ? req.body.editorUids : []), current.ownerUid])
  ).slice(0, 50);

  const updated: ExcelFileDoc = {
    ...current,
    visibility: req.body?.visibility || current.visibility,
    viewRoles: Array.isArray(req.body?.viewRoles) ? req.body.viewRoles : current.viewRoles,
    editRoles: Array.isArray(req.body?.editRoles) ? req.body.editRoles : current.editRoles,
    allowedBranches: Array.isArray(req.body?.allowedBranches)
      ? req.body.allowedBranches
      : current.allowedBranches,
    viewerUids,
    editorUids,
    stripCostsForBranch:
      typeof req.body?.stripCostsForBranch === 'boolean'
        ? req.body.stripCostsForBranch
        : current.stripCostsForBranch,
    status: req.body?.status === 'archived' ? 'archived' : 'active',
    updatedAt: now,
  };
  dbStore.excel_files[idx] = updated;

  dbStore.excel_sheet_rows.forEach((r) => {
    if (r.fileId === current.fileId) {
      r.visibility = updated.visibility;
      r.viewRoles = updated.viewRoles;
      r.viewerUids = viewerUids;
      r.editorUids = editorUids;
      r.updatedAt = now;
    }
  });

  pushAuditLog(
    user.uid,
    user.displayName,
    'ACL_UPDATE',
    'excel_files',
    current.fileId,
    `Permisos actualizados en ${current.fileName}: visibilidad ${updated.visibility}, estado ${updated.status}`
  );
  saveStore(dbStore);
  res.json({ file: updated });
});

app.put('/api/excel/:fileId/rows/:rowId', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede editar filas Excel.' });
    return;
  }
  const fileDoc = dbStore.excel_files.find((f) => f.fileId === req.params.fileId);
  if (!fileDoc) {
    res.status(404).json({ error: 'Archivo no encontrado.' });
    return;
  }
  if (!canEditExcelFile(user, fileDoc)) {
    res.status(403).json({ error: 'Sin permisos para editar filas de este archivo.' });
    return;
  }
  const row = dbStore.excel_sheet_rows.find(
    (r) => r.fileId === fileDoc.fileId && r.rowId === req.params.rowId
  );
  if (!row) {
    res.status(404).json({ error: 'Fila no encontrada.' });
    return;
  }
  row.cells = req.body?.cells || row.cells;
  row.updatedAt = new Date().toISOString();

  pushAuditLog(
    user.uid,
    user.displayName,
    'SHEET_ROW_EDIT',
    'excel_files',
    fileDoc.fileId,
    `Fila ${row.rowId} editada en ${fileDoc.fileName}`
  );
  saveStore(dbStore);
  res.json({ row });
});

app.delete('/api/excel/:fileId', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede eliminar archivos Excel.' });
    return;
  }
  const idx = dbStore.excel_files.findIndex((f) => f.fileId === req.params.fileId);
  if (idx < 0) {
    res.status(404).json({ error: 'Archivo no encontrado.' });
    return;
  }
  const target = dbStore.excel_files[idx];
  dbStore.excel_files.splice(idx, 1);
  dbStore.excel_sheet_rows = dbStore.excel_sheet_rows.filter(
    (r) => r.fileId !== target.fileId
  );

  pushAuditLog(
    user.uid,
    user.displayName,
    'EXCEL_DELETE',
    'excel_files',
    target.fileId,
    `Archivo ${target.fileName} eliminado`
  );
  saveStore(dbStore);
  res.json({ ok: true });
});

// ---------- Catalog (Solo Administrador) ----------
app.post('/api/catalog/item', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede cargar o modificar el catálogo.' });
    return;
  }
  const ean = Math.round(Number(req.body?.ean));
  const nombre = String(req.body?.nombre || '').trim().slice(0, 200);
  if (!ean || ean <= 0 || !nombre) {
    res.status(400).json({ error: 'EAN numérico y nombre del producto son obligatorios.' });
    return;
  }

  const now = new Date().toISOString();
  const entry: CatalogItem = {
    ean,
    sku: String(req.body?.sku || '').slice(0, 80),
    sub: '',
    nombre,
    linea: String(req.body?.linea || '').slice(0, 100),
    color: String(req.body?.color || '').slice(0, 80),
    tallaMex: String(req.body?.tallaMex || '').slice(0, 32),
    tallaUsa: String(req.body?.tallaUsa || '').slice(0, 32),
    genero: String(req.body?.genero || '').slice(0, 40),
    ppub: round2(req.body?.ppub),
    marca: String(req.body?.marca || '').slice(0, 80),
    sourceFileId: 'MANUAL',
    active: true,
    updatedByUid: user.uid,
    updatedAt: now,
  };

  const existingIdx = dbStore.catalog_items.findIndex((c) => c.ean === ean);
  if (existingIdx >= 0) dbStore.catalog_items[existingIdx] = entry;
  else dbStore.catalog_items.push(entry);

  if (user.role === 'admin' && req.body?.costo != null) {
    const costVal = round2(req.body.costo);
    const cIdx = dbStore.catalog_costs.findIndex((c) => c.ean === ean);
    if (cIdx >= 0) dbStore.catalog_costs[cIdx] = { ean, costo: costVal, sourceFileId: 'MANUAL' };
    else dbStore.catalog_costs.push({ ean, costo: costVal, sourceFileId: 'MANUAL' });
  }

  pushAuditLog(
    user.uid,
    user.displayName,
    'CATALOG_UPSERT',
    'catalog_items',
    String(ean),
    `Alta/edición de producto EAN ${ean} (${nombre})`
  );
  saveStore(dbStore);
  res.json({ item: entry });
});

// ---------- Sales / POS ----------
app.post('/api/sales/batch', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role === 'viewer') {
    res.status(403).json({ error: 'Tu rol es de solo lectura.' });
    return;
  }
  const records = Array.isArray(req.body?.records) ? req.body.records : [];
  if (!records.length) {
    res.status(400).json({ error: 'No hay partidas de venta para registrar.' });
    return;
  }

  const now = new Date().toISOString();
  const created: SaleRecord[] = [];
  const baseTs = Date.now();

  records.forEach((r: Partial<SaleRecord>, idx: number) => {
    const saleId = `pos_${baseTs}_${idx}_${r.ean}`;
    const plaza = user.role === 'sucursal' ? user.branchId : normPlaza(r.plaza);
    const qty = Math.round(Number(r.cantidad) || 1);
    let folioVal = String(r.folio || '').trim().slice(0, 80);
    if (!folioVal) {
      const branchNums = dbStore.sales_records
        .filter((sr) => normPlaza(sr.plaza) === plaza && sr.folio && !/^IMP-\d+$/i.test(sr.folio))
        .map((sr) => {
          const m = String(sr.folio).trim().match(/^(.*?)(\d+)$/);
          return m
            ? {
                fecha: String(sr.fecha || '').slice(0, 10),
                prefix: m[1] || '',
                digits: m[2],
                num: Number(m[2]),
              }
            : null;
        })
        .filter(
          (x): x is { fecha: string; prefix: string; digits: string; num: number } =>
            Boolean(x && Number.isFinite(x.num))
        )
        .sort((a, b) => b.fecha.localeCompare(a.fecha) || b.num - a.num);

      if (branchNums.length > 0) {
        const best = branchNums[0];
        const nextNum = best.num + 1;
        folioVal = `${best.prefix}${
          best.digits.length > 1 && best.digits.startsWith('0')
            ? String(nextNum).padStart(best.digits.length, '0')
            : String(nextNum)
        }`;
      } else {
        folioVal = '1';
      }
    }
    const rec: SaleRecord = {
      saleId,
      fecha: String(r.fecha || todayISO()).slice(0, 10),
      claveMes: r.claveMes || claveMesFromISO(String(r.fecha || todayISO())),
      plaza,
      ean: Math.round(Number(r.ean)),
      sku: String(r.sku || '').slice(0, 80),
      nombre: String(r.nombre || `SKU ${r.ean}`).slice(0, 200),
      linea: String(r.linea || '').slice(0, 100),
      marca: String(r.marca || '').slice(0, 80),
      tallaMex: String(r.tallaMex || '').slice(0, 32),
      ppub: round2(r.ppub || 0),
      dcto: Number(r.dcto) || 0,
      impDcto: round2(r.impDcto || 0),
      precioVenta: round2(r.precioVenta || 0),
      cantidad: qty === 0 ? 1 : qty,
      impDctoFinal: round2(r.impDctoFinal || 0),
      importeVenta: round2(r.importeVenta || 0),
      folio: folioVal,
      pago: r.pago || 'TARJETA',
      montoEfectivo: round2(r.montoEfectivo || 0),
      montoTarjeta: round2(r.montoTarjeta || 0),
      vendedor: String(r.vendedor || user.displayName).slice(0, 120),
      comentarios: String(r.comentarios || '').slice(0, 300),
      sourceFileId: r.sourceFileId || 'POS',
      createdByUid: user.uid,
      createdAt: now,
    };
    dbStore.sales_records.unshift(rec);

    if (user.role === 'admin' && r.costo != null) {
      dbStore.sales_costs.push({
        saleId,
        costo: round2(r.costo),
        costoFinal: round2(r.costoFinal ?? round2(r.costo * rec.cantidad)),
      });
    }

    created.push({
      ...rec,
      costo: user.role === 'admin' ? r.costo ?? null : null,
      costoFinal: user.role === 'admin' ? r.costoFinal ?? null : null,
    });
  });

  pushAuditLog(
    user.uid,
    user.displayName,
    'POS_SALE',
    'sales_records',
    created[0]?.saleId || 'pos',
    `Venta cobrada (${created.length} línea(s), folio ${created[0]?.folio || ''})`
  );
  saveStore(dbStore);
  res.json({ created });
});

// ---------- Inventory Stock & Counts ----------
app.post('/api/inventory/stock/batch', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({
      error: 'Solo el administrador puede cargar existencias de la sucursal.',
    });
    return;
  }
  const targetBranch = normPlaza(req.body?.branchId);
  const items = Array.isArray(req.body?.items) ? req.body.items : [];
  const sourceLabel = sanitizeId(String(req.body?.sourceLabel || 'INVENTARIO')).slice(0, 120);
  const now = new Date().toISOString();

  const stockIdx = new Map<string, number>();
  dbStore.inventory_stock.forEach((st, i) => stockIdx.set(st.stockId, i));

  let savedCount = 0;
  items.slice(0, 100000).forEach((it: { ean?: number; nombre?: string; marca?: string; cantidad?: number }) => {
    const ean = Math.round(Number(it.ean));
    if (!ean || ean <= 0) return;
    const stockId = sanitizeId(`${targetBranch}_${ean}`);
    const qty = Math.round(Number(it.cantidad) || 0);
    const entry: InventoryStock = {
      stockId,
      branchId: targetBranch,
      ean,
      nombre: String(it.nombre || `SKU ${ean}`).slice(0, 200),
      marca: String(it.marca || '').slice(0, 80),
      existenciaInicial: qty,
      existenciaActual: qty,
      sourceFileId: sourceLabel,
      updatedByUid: user.uid,
      updatedAt: now,
    };
    const idx = stockIdx.get(stockId);
    if (idx != null) dbStore.inventory_stock[idx] = entry;
    else {
      stockIdx.set(stockId, dbStore.inventory_stock.length);
      dbStore.inventory_stock.push(entry);
    }
    savedCount++;
  });

  pushAuditLog(
    user.uid,
    user.displayName,
    'STOCK_UPLOAD',
    'inventory_stock',
    targetBranch,
    `Existencias cargadas en ${targetBranch}: ${savedCount} EANs (${sourceLabel})`
  );
  saveStore(dbStore);
  res.json({ count: savedCount });
});

app.post('/api/inventory/stock/adjust', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({
      error: 'Solo el administrador puede modificar existencias de la sucursal.',
    });
    return;
  }
  const targetBranch = normPlaza(req.body?.branchId);
  const ean = Math.round(Number(req.body?.ean));
  if (!ean || ean <= 0) {
    res.status(400).json({ error: 'EAN numérico válido obligatorio.' });
    return;
  }
  const qty = Math.round(Number(req.body?.cantidad) || 0);
  const stockId = sanitizeId(`${targetBranch}_${ean}`);
  const idx = dbStore.inventory_stock.findIndex((s) => s.stockId === stockId);
  const prev = idx >= 0 ? dbStore.inventory_stock[idx] : undefined;
  const now = new Date().toISOString();

  const entry: InventoryStock = {
    stockId,
    branchId: targetBranch,
    ean,
    nombre: String(req.body?.nombre || prev?.nombre || `SKU ${ean}`).slice(0, 200),
    marca: String(req.body?.marca || prev?.marca || '').slice(0, 80),
    existenciaInicial: prev ? prev.existenciaInicial : qty,
    existenciaActual: qty,
    sourceFileId: 'AJUSTE_MANUAL',
    updatedByUid: user.uid,
    updatedAt: now,
  };

  if (idx >= 0) dbStore.inventory_stock[idx] = entry;
  else dbStore.inventory_stock.push(entry);

  pushAuditLog(
    user.uid,
    user.displayName,
    'STOCK_ADJUST',
    'inventory_stock',
    stockId,
    `Ajuste manual en ${targetBranch}: EAN ${ean} -> ${qty} pzas`
  );
  saveStore(dbStore);
  res.json({ stock: entry });
});

app.post('/api/inventory/corte-z-deduct', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role === 'viewer') {
    res.status(403).json({ error: 'Tu rol es de solo lectura.' });
    return;
  }
  const targetBranch =
    user.role === 'sucursal' ? user.branchId : normPlaza(req.body?.branchId);
  const salesToday = Array.isArray(req.body?.salesToday) ? req.body.salesToday : [];
  const byEan = new Map<number, number>();
  salesToday.forEach((s: { ean?: number; cantidad?: number }) => {
    const ean = Math.round(Number(s.ean));
    if (!ean) return;
    byEan.set(ean, (byEan.get(ean) || 0) + (Math.round(Number(s.cantidad) || 0)));
  });

  const now = new Date().toISOString();
  byEan.forEach((soldQty, ean) => {
    const stockId = sanitizeId(`${targetBranch}_${ean}`);
    const idx = dbStore.inventory_stock.findIndex((s) => s.stockId === stockId);
    const prev = idx >= 0 ? dbStore.inventory_stock[idx] : undefined;
    const entry: InventoryStock = {
      stockId,
      branchId: targetBranch,
      ean,
      nombre: prev?.nombre || `SKU ${ean}`,
      marca: prev?.marca || '',
      existenciaInicial: prev ? prev.existenciaInicial : 0,
      existenciaActual: (prev ? prev.existenciaActual : 0) - soldQty,
      sourceFileId: prev?.sourceFileId || 'CORTE_Z',
      updatedByUid: user.uid,
      updatedAt: now,
    };
    if (idx >= 0) dbStore.inventory_stock[idx] = entry;
    else dbStore.inventory_stock.push(entry);
  });

  pushAuditLog(
    user.uid,
    user.displayName,
    'CORTE_Z_DEDUCTION',
    'inventory_stock',
    targetBranch,
    `Corte Z ejecutado en ${targetBranch}: ${byEan.size} EANs descontados`
  );
  saveStore(dbStore);
  res.json({ deducted: byEan.size });
});

app.post('/api/inventory/counts', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role === 'viewer') {
    res.status(403).json({ error: 'Tu rol es de solo lectura.' });
    return;
  }
  const branchId =
    user.role === 'sucursal' ? user.branchId : normPlaza(req.body?.branchId);
  const modeRaw = req.body?.mode as InventoryMode;
  const mode: InventoryMode = ['15', 'mensual', 'solicitud', 'ciclico'].includes(modeRaw)
    ? modeRaw
    : '15';
  const countId = `cnt_${Date.now()}_${sanitizeId(branchId)}`;

  const countedItems = Array.isArray(req.body?.countedItems)
    ? (req.body.countedItems as Array<{ ean?: number; counted?: number }>)
    : null;

  let totalSkus = Math.max(0, Math.round(Number(req.body?.totalSkus) || 0));
  let matchedCount = Math.max(0, Math.round(Number(req.body?.matchedCount) || 0));
  let mismatchCount = Math.max(0, Math.round(Number(req.body?.mismatchCount) || 0));
  let mismatchEans: number[] = Array.isArray(req.body?.mismatchEans)
    ? req.body.mismatchEans.slice(0, 200).map((n: unknown) => Math.round(Number(n)))
    : [];

  if (countedItems && countedItems.length > 0) {
    const branchStockMap = new Map<number, number>();
    dbStore.inventory_stock
      .filter((s) => s.branchId === branchId)
      .forEach((s) => branchStockMap.set(s.ean, s.existenciaActual));

    const diffs: number[] = [];
    let matches = 0;
    countedItems.forEach((ci) => {
      const ean = Math.round(Number(ci.ean));
      if (!ean) return;
      const counted = Math.round(Number(ci.counted) || 0);
      const expected = branchStockMap.get(ean) ?? 0;
      if (counted === expected) matches++;
      else diffs.push(ean);
    });
    totalSkus = matches + diffs.length;
    matchedCount = matches;
    mismatchCount = diffs.length;
    mismatchEans = diffs.slice(0, 200);
  }

  const countDoc: InventoryCount = {
    countId,
    branchId,
    date: todayISO(),
    mode,
    brand: String(req.body?.brand || 'General').slice(0, 80),
    countNo: Math.max(1, Math.round(Number(req.body?.countNo) || 1)),
    totalSkus,
    matchedCount,
    mismatchCount,
    mismatchEans,
    createdByUid: user.uid,
    createdAt: new Date().toISOString(),
  };
  dbStore.inventory_counts.unshift(countDoc);

  pushAuditLog(
    user.uid,
    user.displayName,
    'INVENTORY_COUNT',
    'inventory_counts',
    countId,
    `Conteo ${mode} en ${branchId}: ${countDoc.matchedCount}/${countDoc.totalSkus} coinciden`
  );
  saveStore(dbStore);
  res.json({ count: countDoc });
});

app.post('/api/closings/corte-z', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role === 'viewer') {
    res.status(403).json({ error: 'Tu rol es de solo lectura.' });
    return;
  }

  const branchId =
    user.role === 'sucursal' ? user.branchId : normPlaza(req.body?.branchId);
  const rawDate = String(req.body?.date || '').trim();
  const date = /^\d{4}-\d{2}-\d{2}$/.test(rawDate) ? rawDate : todayISO();
  const sellerName =
    String(req.body?.sellerName || user.displayName || 'Asesor')
      .trim()
      .slice(0, 120) || 'Asesor';

  const parsedClients = Number(req.body?.totalClients);
  if (!Number.isFinite(parsedClients) || parsedClients < 0) {
    res.status(400).json({
      error: 'El número total de clientes debe ser un entero mayor o igual a 0.',
    });
    return;
  }
  const totalClients = Math.round(parsedClients);

  const daySales = dbStore.sales_records.filter(
    (s) => normPlaza(s.plaza) === branchId && String(s.fecha || '').slice(0, 10) === date
  );

  const folioSet = new Set<string>();
  let pieces = 0;
  let totalSales = 0;
  let efectivo = 0;
  daySales.forEach((s) => {
    folioSet.add((s.folio || s.saleId).trim());
    pieces += Number(s.cantidad) || 0;
    const imp = Number(s.importeVenta) || 0;
    totalSales += imp;
    if (s.pago === 'EFECTIVO') {
      efectivo += imp;
    } else if (s.pago === 'COMBINADO') {
      efectivo += Number(s.montoEfectivo) || 0;
    }
  });

  const tickets = folioSet.size;
  const totalRounded = round2(totalSales);
  const efectivoRounded = round2(efectivo);
  const tarjetaRounded = round2(totalRounded - efectivoRounded);
  const conversionPct =
    totalClients > 0 ? round2((tickets / totalClients) * 100) : null;
  const avgTicket = tickets > 0 ? round2(totalRounded / tickets) : 0;
  const upt = tickets > 0 ? round2(pieces / tickets) : 0;

  const now = new Date().toISOString();
  const closingId = sanitizeId(`cz_${branchId}_${date}`);
  const idx = dbStore.daily_closings.findIndex((c) => c.closingId === closingId);
  const prev = idx >= 0 ? dbStore.daily_closings[idx] : undefined;

  const closing: DailyClosingRecord = {
    closingId,
    branchId,
    date,
    sellerName,
    totalClients,
    tickets,
    pieces,
    totalSales: totalRounded,
    efectivo: efectivoRounded,
    tarjeta: tarjetaRounded,
    conversionPct,
    avgTicket,
    upt,
    createdByUid: prev?.createdByUid || user.uid,
    createdAt: prev?.createdAt || now,
    updatedAt: now,
  };

  if (idx >= 0) dbStore.daily_closings[idx] = closing;
  else dbStore.daily_closings.unshift(closing);

  pushAuditLog(
    user.uid,
    user.displayName,
    'CORTE_Z_CLOSING',
    'daily_closings',
    closingId,
    `Corte Z ${branchId} (${date}): ${tickets} tickets / ${totalClients} clientes = ${
      conversionPct != null ? `${conversionPct.toFixed(1)}%` : 'N/D'
    } conversión · $${totalRounded.toFixed(2)}`
  );
  saveStore(dbStore);
  res.json({ closing });
});

// ---------- Admin: Users, Branches, Passcodes & Audit ----------
app.get('/api/admin/overview', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Acceso exclusivo de administrador.' });
    return;
  }
  res.json({
    users: dbStore.users.map(({ passwordHash: _ph, ...rest }) => rest),
    branches: dbStore.branches.map((b) => ({
      ...b,
      hasCustomKey: Boolean(dbStore.authConfig.branchPasscodeHashes[b.branchId]),
    })),
    auditLogs: dbStore.audit_logs.slice(0, 100),
    defaultBranchPasscodeConfigured: Boolean(dbStore.authConfig.defaultBranchPasscodeHash),
    envAdminOverride: isEnvAdminConfigured(),
  });
});

app.post('/api/admin/passcodes', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede cambiar claves.' });
    return;
  }
  const target = String(req.body?.target || '');
  const newPasscode = String(req.body?.passcode || '').trim();
  if (newPasscode.length < 4) {
    res.status(400).json({ error: 'La clave debe tener al menos 4 caracteres.' });
    return;
  }

  if (target === 'admin') {
    if (isEnvAdminConfigured()) {
      res.status(400).json({
        error: 'ADMIN_PASSCODE está definida por variable de entorno en el servidor.',
      });
      return;
    }
    dbStore.authConfig.adminPasscodeHash = hashPasscode(newPasscode);
    pushAuditLog(
      user.uid,
      user.displayName,
      'PASSCODE_ADMIN',
      'auth',
      'admin',
      'Clave de administrador actualizada'
    );
  } else if (target === 'branch_default') {
    dbStore.authConfig.defaultBranchPasscodeHash = hashPasscode(newPasscode);
    pushAuditLog(
      user.uid,
      user.displayName,
      'PASSCODE_BRANCH_DEFAULT',
      'auth',
      'ALL',
      'Clave general de sucursales actualizada'
    );
  } else if (target === 'branch') {
    const branchId = normPlaza(req.body?.branchId);
    dbStore.authConfig.branchPasscodeHashes[branchId] = hashPasscode(newPasscode);
    pushAuditLog(
      user.uid,
      user.displayName,
      'PASSCODE_BRANCH',
      'branches',
      branchId,
      `Clave específica actualizada para ${branchId}`
    );
  } else {
    res.status(400).json({ error: 'Objetivo de clave inválido.' });
    return;
  }

  saveStore(dbStore);
  res.json({ ok: true });
});

app.post('/api/admin/users', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede crear usuarios.' });
    return;
  }
  const username = String(req.body?.username || '').trim().toLowerCase();
  const displayName = String(req.body?.displayName || '').trim().slice(0, 120);
  const role = req.body?.role as UserRole;
  const branchId =
    role === 'admin' || role === 'editor'
      ? String(req.body?.branchId || 'ALL').trim().toUpperCase()
      : normPlaza(req.body?.branchId || 'SUC-04');
  const passcode = String(req.body?.passcode || '').trim();

  if (!username || username.length < 3 || !/^[a-z0-9_.-]+$/.test(username)) {
    res.status(400).json({
      error: 'Usuario inválido (mínimo 3 caracteres alfanuméricos, guiones o puntos).',
    });
    return;
  }
  if (!displayName) {
    res.status(400).json({ error: 'El nombre visible es obligatorio.' });
    return;
  }
  if (!['admin', 'editor', 'sucursal', 'viewer'].includes(role)) {
    res.status(400).json({ error: 'Rol inválido.' });
    return;
  }
  if (passcode.length < 4) {
    res.status(400).json({ error: 'La clave del usuario debe tener al menos 4 caracteres.' });
    return;
  }
  if (dbStore.users.some((u) => u.username.toLowerCase() === username)) {
    res.status(409).json({ error: `El usuario "${username}" ya existe.` });
    return;
  }

  const now = new Date().toISOString();
  const newUser: StoredUser = {
    uid: `usr_${Date.now()}_${sanitizeId(username)}`,
    username,
    email: `${username}@epiqo.local`,
    displayName,
    role,
    branchId,
    active: true,
    passwordHash: hashPasscode(passcode),
    createdAt: now,
    updatedAt: now,
  };
  dbStore.users.push(newUser);
  pushAuditLog(
    user.uid,
    user.displayName,
    'USER_CREATE',
    'users',
    newUser.uid,
    `Usuario creado: ${username} (${role} · ${branchId})`
  );
  saveStore(dbStore);

  const { passwordHash: _ph, ...safeUser } = newUser;
  res.json({ user: safeUser });
});

app.put('/api/admin/users/:uid', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede editar usuarios.' });
    return;
  }
  const target = dbStore.users.find((u) => u.uid === req.params.uid);
  if (!target) {
    res.status(404).json({ error: 'Usuario no encontrado.' });
    return;
  }
  if (req.body?.role && ['admin', 'editor', 'sucursal', 'viewer'].includes(req.body.role)) {
    target.role = req.body.role;
  }
  if (req.body?.branchId) {
    target.branchId = String(req.body.branchId).trim().toUpperCase().slice(0, 24);
  }
  if (typeof req.body?.active === 'boolean') {
    target.active = req.body.active;
  }
  if (req.body?.passcode && String(req.body.passcode).trim().length >= 4) {
    target.passwordHash = hashPasscode(String(req.body.passcode).trim());
  }
  target.updatedAt = new Date().toISOString();

  pushAuditLog(
    user.uid,
    user.displayName,
    'RBAC_UPDATE',
    'users',
    target.uid,
    `Permisos actualizados para ${target.displayName}: ${target.role} · ${target.branchId} (${
      target.active ? 'activo' : 'suspendido'
    })`
  );
  saveStore(dbStore);

  const { passwordHash: _ph, ...safeUser } = target;
  res.json({ user: safeUser });
});

app.post('/api/admin/branches', requireAuth, (req: AuthedRequest, res) => {
  const user = req.user!;
  if (user.role !== 'admin') {
    res.status(403).json({ error: 'Solo el administrador puede administrar sucursales.' });
    return;
  }
  const branchId = String(req.body?.branchId || '').trim().toUpperCase().slice(0, 24);
  const name = String(req.body?.name || '').trim().slice(0, 120);
  const city = String(req.body?.city || '').trim().slice(0, 80);
  const active = typeof req.body?.active === 'boolean' ? req.body.active : true;
  if (!branchId || !/^[A-Z0-9_-]{2,24}$/.test(branchId) || !name) {
    res.status(400).json({ error: 'Código de sucursal (ej. SUC-12) y nombre son obligatorios.' });
    return;
  }

  const now = new Date().toISOString();
  const idx = dbStore.branches.findIndex((b) => b.branchId === branchId);
  const entry: BranchInfo = { branchId, name, city, active, updatedAt: now };
  if (idx >= 0) dbStore.branches[idx] = entry;
  else dbStore.branches.push(entry);

  pushAuditLog(
    user.uid,
    user.displayName,
    'BRANCH_UPSERT',
    'branches',
    branchId,
    `Sucursal ${branchId} (${name}) ${active ? 'activa' : 'inactiva'}`
  );
  saveStore(dbStore);
  res.json({ branch: entry });
});

async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const { createServer } = await import('vite');
    const vite = await createServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.resolve(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`epiqo ERP server running on http://0.0.0.0:${PORT}`);
  });
}

void startServer();
