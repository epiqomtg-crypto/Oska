import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  ArrowLeft,
  BarChart3,
  BookOpen,
  Building2,
  Calculator,
  ClipboardList,
  FileSpreadsheet,
  FileText,
  FlaskConical,
  KeyRound,
  LogOut,
  RefreshCw,
  Shield,
  ShoppingCart,
  UserCheck,
} from 'lucide-react';
import { AdminRbacView } from './components/AdminRbacView';
import { CatalogView } from './components/CatalogView';
import { CierreDeDiaView } from './components/CierreDeDiaView';
import { ErrorBoundary } from './components/ErrorBoundary';
import { ExcelRbacView } from './components/ExcelRbacView';
import { InventoryView } from './components/InventoryView';
import { PosView } from './components/PosView';
import { QueryAnalyticsView } from './components/QueryAnalyticsView';
import { ReportsView } from './components/ReportsView';
import { AuthProvider, useAuth } from './contexts/AuthContext';
import { loadErpWorkspaceData } from './services/erpDbService';
import {
  BranchInfo,
  CartLine,
  CatalogItem,
  DailyClosingRecord,
  ExcelFileDoc,
  InventoryCount,
  InventoryStock,
  OfferItem,
  SaleRecord,
  TeamDirectoryEntry,
  UserRole,
} from './types/erp';
import { DEFAULT_BRANCHES, branchLabel, todayDMY } from './utils/currency';

type ErpTab =
  | 'pos'
  | 'practice'
  | 'closing'
  | 'inv'
  | 'rep'
  | 'excel'
  | 'query'
  | 'cat'
  | 'rbac';

type LoginMode = 'branch' | 'admin' | 'user';

const ROLE_LABELS: Record<UserRole, string> = {
  admin: 'Administrador',
  editor: 'Editor',
  sucursal: 'Sucursal',
  viewer: 'Solo lectura',
};

const NAV_ITEMS: Array<{
  id: ErpTab;
  label: string;
  section: string;
  roles: UserRole[];
  icon: React.ComponentType<{ className?: string }>;
}> = [
  {
    id: 'pos',
    label: 'Venta (POS)',
    section: 'Operación',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: ShoppingCart,
  },
  {
    id: 'practice',
    label: 'Modo Práctica',
    section: 'Operación',
    roles: ['admin', 'editor', 'sucursal'],
    icon: FlaskConical,
  },
  {
    id: 'closing',
    label: 'Cierre de día',
    section: 'Operación',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: Calculator,
  },
  {
    id: 'inv',
    label: 'Inventario',
    section: 'Operación',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: ClipboardList,
  },
  {
    id: 'rep',
    label: 'Reportes Semanales',
    section: 'Operación',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: FileText,
  },
  {
    id: 'excel',
    label: 'Archivos Excel y Permisos',
    section: 'Datos y RBAC',
    roles: ['admin'],
    icon: FileSpreadsheet,
  },
  {
    id: 'query',
    label: 'Consultas y Análisis',
    section: 'Datos y RBAC',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: BarChart3,
  },
  {
    id: 'cat',
    label: 'Catálogo',
    section: 'Datos y RBAC',
    roles: ['admin', 'editor', 'sucursal', 'viewer'],
    icon: BookOpen,
  },
  {
    id: 'rbac',
    label: 'Usuarios, Sucursales y Claves',
    section: 'Administración',
    roles: ['admin'],
    icon: Shield,
  },
];

function LoginScreen() {
  const {
    authStatus,
    submitting,
    authError,
    clearError,
    setupInitialPasscodes,
    verifyBranchKey,
    signInBranch,
    signInAdmin,
    signInNamedUser,
  } = useAuth();

  const branches: BranchInfo[] =
    authStatus?.branches && authStatus.branches.length > 0
      ? authStatus.branches
      : DEFAULT_BRANCHES.map((b) => ({ ...b, active: true }));

  const needsInitialSetup =
    Boolean(authStatus) &&
    !authStatus!.adminConfigured &&
    !authStatus!.envAdminOverride;

  // Initial Setup Form state
  const [setupAdminPin, setSetupAdminPin] = useState('');
  const [setupAdminConfirm, setSetupAdminConfirm] = useState('');
  const [setupBranchPin, setSetupBranchPin] = useState('');
  const [localMsg, setLocalMsg] = useState<string | null>(null);

  // Standard Login Form state
  const [loginMode, setLoginMode] = useState<LoginMode>('branch');
  const [branchId, setBranchId] = useState(branches[0]?.branchId || 'SUC-01');
  const [branchPasscode, setBranchPasscode] = useState('');
  const [branchStep, setBranchStep] = useState<1 | 2>(1);
  const [sellerName, setSellerName] = useState('');

  const [adminPasscode, setAdminPasscode] = useState('');
  const [username, setUsername] = useState('');
  const [userPasscode, setUserPasscode] = useState('');

  useEffect(() => {
    if (branches.length > 0 && !branches.some((b) => b.branchId === branchId)) {
      setBranchId(branches[0].branchId);
    }
  }, [branches, branchId]);

  const handleModeSwitch = (m: LoginMode) => {
    setLoginMode(m);
    setBranchStep(1);
    setLocalMsg(null);
    clearError();
  };

  const handleInitialSetup = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalMsg(null);
    if (setupAdminPin.trim().length < 4) {
      setLocalMsg('La clave de Administrador debe tener al menos 4 caracteres.');
      return;
    }
    if (setupAdminPin !== setupAdminConfirm) {
      setLocalMsg('Las claves de Administrador no coinciden.');
      return;
    }
    if (setupBranchPin.trim().length < 4) {
      setLocalMsg('La clave general de Sucursales debe tener al menos 4 caracteres.');
      return;
    }
    await setupInitialPasscodes(setupAdminPin.trim(), setupBranchPin.trim());
  };

  const handleBranchStep1 = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalMsg(null);
    if (!branchPasscode.trim()) {
      setLocalMsg('Ingresa la clave de acceso de la sucursal.');
      return;
    }
    const ok = await verifyBranchKey(branchId, branchPasscode.trim());
    if (ok) {
      setBranchStep(2);
    }
  };

  const handleBranchStep2 = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalMsg(null);
    if (!sellerName.trim()) {
      setLocalMsg('Escribe el nombre del asesor / vendedor.');
      return;
    }
    await signInBranch(branchId, branchPasscode.trim(), sellerName.trim());
  };

  const handleAdminSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalMsg(null);
    await signInAdmin(adminPasscode.trim());
  };

  const handleNamedUserSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setLocalMsg(null);
    await signInNamedUser(username.trim(), userPasscode.trim());
  };

  const displayError = localMsg || authError;

  if (needsInitialSetup) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl p-7 space-y-5">
          <div className="space-y-1">
            <div className="flex items-baseline justify-between">
              <p className="text-2xl font-extrabold tracking-tight text-slate-900">epiqo</p>
              <span className="text-xs font-mono text-slate-400">ERP Sucursal</span>
            </div>
            <h1 className="text-base font-bold text-slate-900">
              Configuración inicial de acceso
            </h1>
            <p className="text-xs text-slate-600 leading-relaxed">
              Define por única ocasión la clave maestra de <strong>Administrador</strong> y la clave inicial compartida para las <strong>11 Sucursales</strong>. Después podrás asignar claves individuales por sucursal y crear usuarios nominales.
            </p>
          </div>

          {displayError && (
            <div className="p-3 rounded-lg border border-rose-200 bg-rose-50 text-xs text-rose-800">
              {displayError}
            </div>
          )}

          <form onSubmit={(e) => void handleInitialSetup(e)} className="space-y-3.5">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Clave de Administrador (mín. 4 caracteres)
              </label>
              <input
                type="password"
                value={setupAdminPin}
                onChange={(e) => setSetupAdminPin(e.target.value)}
                placeholder="Define tu clave de administrador"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                required
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Confirmar clave de Administrador
              </label>
              <input
                type="password"
                value={setupAdminConfirm}
                onChange={(e) => setSetupAdminConfirm(e.target.value)}
                placeholder="Repite la clave de administrador"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                required
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Clave inicial para Sucursales (SUC-01 a SUC-11)
              </label>
              <input
                type="password"
                value={setupBranchPin}
                onChange={(e) => setSetupBranchPin(e.target.value)}
                placeholder="Clave operativa para sucursales"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                required
              />
            </div>
            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 rounded-lg bg-sky-600 text-white text-sm font-semibold hover:bg-sky-700 disabled:opacity-50 cursor-pointer"
            >
              {submitting ? 'Guardando configuración…' : 'Guardar claves y entrar al ERP'}
            </button>
          </form>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
      <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl p-7 space-y-5">
        <div className="space-y-1">
          <div className="flex items-baseline justify-between">
            <p className="text-2xl font-extrabold tracking-tight text-slate-900">epiqo</p>
            <span className="text-xs font-mono text-slate-400">Plataforma Sucursal</span>
          </div>
          <h1 className="text-base font-semibold text-slate-700">
            Acceso a Plataforma ERP · {branches.length} Sucursales
          </h1>
        </div>

        {/* Role Selector */}
        <div className="grid grid-cols-3 gap-1.5 bg-slate-100 p-1 rounded-lg">
          <button
            type="button"
            onClick={() => handleModeSwitch('branch')}
            className={`inline-flex items-center justify-center gap-1.5 py-2 px-2 rounded-md text-xs font-semibold cursor-pointer transition-colors ${
              loginMode === 'branch'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Building2 className="w-3.5 h-3.5" />
            Sucursal
          </button>
          <button
            type="button"
            onClick={() => handleModeSwitch('admin')}
            className={`inline-flex items-center justify-center gap-1.5 py-2 px-2 rounded-md text-xs font-semibold cursor-pointer transition-colors ${
              loginMode === 'admin'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <KeyRound className="w-3.5 h-3.5" />
            Admin
          </button>
          <button
            type="button"
            onClick={() => handleModeSwitch('user')}
            className={`inline-flex items-center justify-center gap-1.5 py-2 px-2 rounded-md text-xs font-semibold cursor-pointer transition-colors ${
              loginMode === 'user'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <UserCheck className="w-3.5 h-3.5" />
            Usuario
          </button>
        </div>

        {displayError && (
          <div className="p-3 rounded-lg border border-rose-200 bg-rose-50 text-xs text-rose-800">
            {displayError}
          </div>
        )}

        {/* Mode 1: Sucursal (Original 2-step flow) */}
        {loginMode === 'branch' && branchStep === 1 && (
          <form onSubmit={(e) => void handleBranchStep1(e)} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Sucursal
              </label>
              <select
                value={branchId}
                onChange={(e) => setBranchId(e.target.value)}
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm bg-white"
              >
                {branches.map((b) => (
                  <option key={b.branchId} value={b.branchId}>
                    {b.branchId} · {b.name} {b.city ? `(${b.city})` : ''}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Clave de sucursal
              </label>
              <input
                type="password"
                value={branchPasscode}
                onChange={(e) => setBranchPasscode(e.target.value)}
                placeholder="Ingresa la clave de acceso"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                autoFocus
                required
              />
            </div>
            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 rounded-lg bg-sky-600 text-white text-sm font-semibold hover:bg-sky-700 disabled:opacity-50 cursor-pointer"
            >
              {submitting ? 'Verificando…' : 'Continuar'}
            </button>
          </form>
        )}

        {loginMode === 'branch' && branchStep === 2 && (
          <form onSubmit={(e) => void handleBranchStep2(e)} className="space-y-4">
            <div className="rounded-lg bg-slate-50 border border-slate-200 px-3.5 py-2.5 flex items-center justify-between text-xs">
              <div>
                <span className="text-slate-500 block">Sucursal verificada</span>
                <strong className="text-slate-900 font-mono">
                  {branchLabel(branchId, branches)}
                </strong>
              </div>
              <button
                type="button"
                onClick={() => {
                  setBranchStep(1);
                  clearError();
                }}
                className="inline-flex items-center gap-1 text-sky-700 font-semibold hover:underline cursor-pointer"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Cambiar
              </button>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Nombre del Asesor / Vendedor
              </label>
              <input
                type="text"
                value={sellerName}
                onChange={(e) => setSellerName(e.target.value)}
                placeholder="Ej. Ana López"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                autoFocus
                required
              />
            </div>

            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 rounded-lg bg-emerald-600 text-white text-sm font-semibold hover:bg-emerald-700 disabled:opacity-50 cursor-pointer"
            >
              {submitting ? 'Ingresando…' : 'Entrar a operar'}
            </button>
          </form>
        )}

        {/* Mode 2: Administrador */}
        {loginMode === 'admin' && (
          <form onSubmit={(e) => void handleAdminSubmit(e)} className="space-y-4">
            <p className="text-xs text-slate-600">
              Acceso completo multi-sucursal, gestión de claves, usuarios, permisos de Excel, catálogo y costos.
            </p>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Clave de Administrador
              </label>
              <input
                type="password"
                value={adminPasscode}
                onChange={(e) => setAdminPasscode(e.target.value)}
                placeholder="Ingresa la clave maestra"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                autoFocus
                required
              />
            </div>
            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 rounded-lg bg-slate-900 text-white text-sm font-semibold hover:bg-slate-800 disabled:opacity-50 cursor-pointer"
            >
              {submitting ? 'Verificando…' : 'Entrar como Administrador'}
            </button>
          </form>
        )}

        {/* Mode 3: Usuario Nominal (Editor / Viewer / Sucursal) */}
        {loginMode === 'user' && (
          <form onSubmit={(e) => void handleNamedUserSubmit(e)} className="space-y-3.5">
            <p className="text-xs text-slate-600">
              Acceso con cuenta asignada por el administrador (Editor, Sucursal o Solo lectura).
            </p>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Nombre de usuario
              </label>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder="ej. editor.central"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm font-mono"
                autoFocus
                required
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Clave de usuario
              </label>
              <input
                type="password"
                value={userPasscode}
                onChange={(e) => setUserPasscode(e.target.value)}
                placeholder="Ingresa tu clave"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                required
              />
            </div>
            <button
              type="submit"
              disabled={submitting}
              className="w-full py-2.5 px-4 rounded-lg bg-sky-600 text-white text-sm font-semibold hover:bg-sky-700 disabled:opacity-50 cursor-pointer"
            >
              {submitting ? 'Ingresando…' : 'Iniciar sesión'}
            </button>
          </form>
        )}

        <div className="border-t border-slate-100 pt-3 text-xs text-slate-500 flex items-center justify-between">
          <span>Control RBAC</span>
          <span className="font-mono text-slate-600">
            Admin · Editor · Sucursal · Consulta
          </span>
        </div>
      </div>
    </div>
  );
}

function ErpWorkspace() {
  const { profile, signOut } = useAuth();

  const [activeTab, setActiveTab] = useState<ErpTab>('pos');
  const [activeBranch, setActiveBranch] = useState<string>('SUC-04');
  const [sellerName, setSellerName] = useState<string>('');

  const [branches, setBranches] = useState<BranchInfo[]>(
    DEFAULT_BRANCHES.map((b) => ({ ...b, active: true }))
  );
  const [catalog, setCatalog] = useState<CatalogItem[]>([]);
  const [offers, setOffers] = useState<OfferItem[]>([]);
  const [sales, setSales] = useState<SaleRecord[]>([]);
  const [stock, setStock] = useState<InventoryStock[]>([]);
  const [counts, setCounts] = useState<InventoryCount[]>([]);
  const [dailyClosings, setDailyClosings] = useState<DailyClosingRecord[]>([]);
  const [files, setFiles] = useState<ExcelFileDoc[]>([]);
  const [teamDirectory, setTeamDirectory] = useState<TeamDirectoryEntry[]>([]);

  const [loadingData, setLoadingData] = useState(false);
  const [notice, setNotice] = useState<{ text: string; ok: boolean } | null>(null);

  const [corteXDone, setCorteXDone] = useState(false);
  const [practiceSales, setPracticeSales] = useState<CartLine[]>([]);

  const notify = useCallback((text: string, ok = false) => {
    setNotice({ text, ok });
  }, []);

  const refreshWorkspace = useCallback(async () => {
    if (!profile) return;
    setLoadingData(true);
    try {
      const wsData = await loadErpWorkspaceData(profile);
      setCatalog(wsData.catalog);
      setOffers(wsData.offers);
      setSales(wsData.sales);
      setStock(wsData.stock);
      setCounts(wsData.counts);
      setDailyClosings(wsData.dailyClosings || []);
      setFiles(wsData.files);
      setTeamDirectory(wsData.teamDirectory);
      if (wsData.branches && wsData.branches.length > 0) {
        setBranches(wsData.branches);
      }
    } catch (err) {
      notify(
        `No se pudieron cargar los datos: ${
          err instanceof Error ? err.message : String(err)
        }`
      );
    } finally {
      setLoadingData(false);
    }
  }, [profile, notify]);

  useEffect(() => {
    if (!profile) return;
    setSellerName(profile.displayName);
    if (profile.branchId && profile.branchId !== 'ALL') {
      setActiveBranch(profile.branchId);
    } else {
      setActiveBranch('SUC-04');
    }
    void refreshWorkspace();
  }, [profile, refreshWorkspace]);

  const allowedTabs = useMemo(() => {
    if (!profile) return [];
    return NAV_ITEMS.filter((item) => item.roles.includes(profile.role));
  }, [profile]);

  useEffect(() => {
    if (allowedTabs.length > 0 && !allowedTabs.some((t) => t.id === activeTab)) {
      setActiveTab(allowedTabs[0].id);
    }
  }, [allowedTabs, activeTab]);

  if (!profile) return null;

  if (!profile.active) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl p-6 space-y-4">
          <h2 className="text-lg font-bold text-slate-900">Cuenta suspendida</h2>
          <p className="text-sm text-slate-600">
            Tu usuario está desactivado por el administrador del sistema. Solicita reactivación para continuar.
          </p>
          <button
            type="button"
            onClick={signOut}
            className="px-4 py-2 rounded-lg bg-slate-900 text-white text-sm font-semibold cursor-pointer"
          >
            Cerrar sesión
          </button>
        </div>
      </div>
    );
  }

  const canSwitchBranch = profile.role === 'admin' || profile.role === 'editor';
  const currentNav = NAV_ITEMS.find((n) => n.id === activeTab);

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col md:flex-row">
      {/* Sidebar */}
      <aside className="w-full md:w-64 shrink-0 bg-white border-b md:border-b-0 md:border-r border-slate-200 flex flex-col">
        <div className="px-5 py-4 border-b border-slate-200">
          <div className="flex items-baseline justify-between">
            <span className="text-2xl font-extrabold tracking-tight text-slate-900">
              epiqo
            </span>
            <span className="text-xs font-mono text-slate-400">ERP v2</span>
          </div>
          <p className="text-xs text-slate-500 mt-0.5 truncate">
            {profile.displayName} · {ROLE_LABELS[profile.role]}
          </p>
        </div>

        <nav className="p-3 flex md:flex-col gap-1 overflow-x-auto flex-1">
          {allowedTabs.map((item) => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setActiveTab(item.id)}
                className={`flex items-center gap-2.5 px-3 py-2 rounded-lg text-sm font-semibold whitespace-nowrap text-left transition-colors cursor-pointer ${
                  active
                    ? 'bg-sky-600 text-white'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                <Icon className="w-4 h-4 shrink-0" />
                {item.label}
              </button>
            );
          })}
        </nav>

        <div className="hidden md:block p-4 border-t border-slate-200 text-xs text-slate-500 space-y-2">
          <div>
            <span className="block font-semibold text-slate-700">Sucursal activa</span>
            <span className="font-mono">{branchLabel(activeBranch, branches)}</span>
          </div>
          <button
            type="button"
            onClick={signOut}
            className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg border border-slate-200 text-slate-700 font-semibold hover:bg-slate-50 cursor-pointer"
          >
            <LogOut className="w-3.5 h-3.5" />
            Cerrar sesión
          </button>
        </div>
      </aside>

      {/* Main Content */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Top Bar Contract */}
        <header className="bg-white border-b border-slate-200 px-6 py-3.5 flex flex-wrap items-center justify-between gap-4">
          <div className="min-w-0">
            <p className="text-xs text-slate-500">
              epiqo ERP / {currentNav?.section} /{' '}
              <span className="font-semibold text-slate-800">{currentNav?.label}</span>
            </p>
            <p className="text-sm font-semibold text-slate-900 mt-0.5 font-mono tabular-nums">
              {branchLabel(activeBranch, branches)} · {ROLE_LABELS[profile.role]} · {todayDMY()}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {canSwitchBranch && (
              <select
                value={activeBranch}
                onChange={(e) => setActiveBranch(e.target.value)}
                className="rounded-lg border border-slate-200 px-2.5 py-1.5 text-xs font-semibold bg-white"
                aria-label="Seleccionar sucursal activa"
              >
                {branches.map((b) => (
                  <option key={b.branchId} value={b.branchId}>
                    {b.branchId} · {b.name}
                  </option>
                ))}
              </select>
            )}

            <button
              type="button"
              disabled={loadingData}
              onClick={() => void refreshWorkspace()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${loadingData ? 'animate-spin' : ''}`} />
              Sincronizar BD
            </button>

            <button
              type="button"
              onClick={signOut}
              className="md:hidden inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700"
            >
              Salir
            </button>
          </div>
        </header>

        <main className="p-6 max-w-7xl w-full mx-auto space-y-5">
          {notice && (
            <div
              className={`rounded-xl border px-4 py-3 text-sm flex items-center justify-between gap-4 ${
                notice.ok
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                  : 'bg-rose-50 border-rose-200 text-rose-900'
              }`}
            >
              <span>{notice.text}</span>
              <button
                type="button"
                onClick={() => setNotice(null)}
                className="text-xs font-semibold underline shrink-0 cursor-pointer"
              >
                Cerrar
              </button>
            </div>
          )}

          {(activeTab === 'pos' || activeTab === 'practice') && (
            <PosView
              mode={activeTab}
              profile={profile}
              sellerName={sellerName}
              activeBranch={activeBranch}
              catalog={catalog}
              offers={offers}
              sales={sales}
              stock={stock}
              onChangeSellerName={setSellerName}
              onAddPracticeSale={(lines) =>
                setPracticeSales((prev) => [...prev, ...lines])
              }
              onSalesRecorded={(created) =>
                setSales((prev) => [...created, ...prev])
              }
              onResetPractice={() => setPracticeSales([])}
              onNavigateTab={(t) => setActiveTab(t)}
              onNotify={notify}
            />
          )}

          {activeTab === 'closing' && (
            <CierreDeDiaView
              profile={profile}
              sellerName={sellerName}
              activeBranch={activeBranch}
              sales={sales}
              stock={stock}
              practiceSales={practiceSales}
              dailyClosings={dailyClosings}
              corteXDone={corteXDone}
              onChangeSellerName={setSellerName}
              onUnlockCorteZ={() => setCorteXDone(true)}
              onClosingSaved={(saved) =>
                setDailyClosings((prev) => {
                  const next = prev.filter((c) => c.closingId !== saved.closingId);
                  return [saved, ...next];
                })
              }
              onRefreshAll={refreshWorkspace}
              onResetPractice={() => setPracticeSales([])}
              onNotify={notify}
            />
          )}

          {activeTab === 'inv' && (
            <InventoryView
              profile={profile}
              activeBranch={activeBranch}
              branches={branches}
              catalog={catalog}
              stock={stock}
              counts={counts}
              sales={sales}
              onCountSaved={(cnt) => setCounts((prev) => [cnt, ...prev])}
              onRefreshAll={refreshWorkspace}
              onNotify={notify}
            />
          )}

          {activeTab === 'rep' && (
            <ReportsView
              profile={profile}
              activeBranch={activeBranch}
              sales={sales}
              catalog={catalog}
              stock={stock}
              counts={counts}
              dailyClosings={dailyClosings}
              onNotify={notify}
            />
          )}

          {activeTab === 'excel' && profile.role === 'admin' && (
            <ExcelRbacView
              profile={profile}
              files={files}
              teamDirectory={teamDirectory}
              catalog={catalog}
              offers={offers}
              sales={sales}
              onNotify={notify}
              onRefreshAll={refreshWorkspace}
            />
          )}

          {activeTab === 'query' && (
            <QueryAnalyticsView
              profile={profile}
              sales={sales}
              catalog={catalog}
              files={files}
              dailyClosings={dailyClosings}
              onNotify={notify}
            />
          )}

          {activeTab === 'cat' && (
            <CatalogView
              profile={profile}
              activeBranch={activeBranch}
              catalog={catalog}
              offers={offers}
              stock={stock}
              onNotify={notify}
              onRefreshAll={refreshWorkspace}
            />
          )}

          {activeTab === 'rbac' && profile.role === 'admin' && (
            <AdminRbacView
              profile={profile}
              branches={branches}
              onNotify={notify}
              onRefreshAll={refreshWorkspace}
            />
          )}
        </main>
      </div>
    </div>
  );
}

function AuthRouter() {
  const { profile, loading } = useAuth();

  if (loading) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="text-sm font-semibold text-slate-600">
          Cargando plataforma epiqo ERP…
        </div>
      </div>
    );
  }

  if (!profile) {
    return <LoginScreen />;
  }

  return <ErpWorkspace />;
}

export default function App() {
  return (
    <ErrorBoundary>
      <AuthProvider>
        <AuthRouter />
      </AuthProvider>
    </ErrorBoundary>
  );
}
