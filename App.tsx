import { useCallback, useEffect, useMemo, useState, type FormEvent, type ReactNode } from "react";
import {
  Activity, ArrowDownToLine, ArrowLeftRight, ArrowUpFromLine, Bell, Boxes, ChevronDown,
  ChartNoAxesCombined, Check, CircleAlert, ClipboardList, Clock, Fuel,
  Gauge, LayoutDashboard, LogOut, Moon, Printer, RotateCcw, Search, Settings2, Sun,
  ShieldCheck, Truck, X,
} from "lucide-react";
import {
  Area, AreaChart, Bar, BarChart, CartesianGrid, Cell,
  Pie, PieChart, ResponsiveContainer, Tooltip, XAxis, YAxis,
} from "recharts";
import { api, patch, post } from "./api";

type Role = "admin" | "operator" | "viewer";
type User = { id: number; name: string; username: string; role: Role; active: number };
type Employee = { id: number; name: string; active: number };
type Fueling = {
  id: number; code: string; date: string; time: string; odometerStart: number;
  odometerEnd: number; distance: number; pumpStart: number; pumpEnd: number;
  litres: number; fullTank: number; pumpResetReason?: string | null;
  odometerWarning: number; notes?: string | null; status: string;
  cancellationReason?: string | null; plate: string; model: string; employeeName: string; actorName: string;
};
type PlateSummary = { plate: string | null; totalDistance: number; totalLitres: number; fuelingCount: number };
type Tank = {
  capacity: number; balance: number; occupancy: number; lowStockThreshold: number;
  initialized: boolean; low: boolean;
};
type Dashboard = {
  tank: Tank; todayLitres: number; todayCount: number; monthLitres: number; vehiclesToday: number;
  daily: { date: string; litres: number }[];
  byVehicle: { plate: string; model: string; litres: number; fuelings: number }[];
  recent: { id: number; code: string; date: string; time: string; litres: number; plate: string; employeeName: string }[];
};
type Movement = {
  id: number; type: string; litres: number; balanceBefore: number; balanceAfter: number;
  justification: string | null; occurredAt: string; employeeName: string; actorName: string; fuelingCode: string | null;
};
type Consumption = {
  intervals: { plate: string; model: string; date: string; distance: number; litres: number; kmPerLitre: number | null }[];
  monthly: { plate: string; month: string; litres: number }[];
  comparison: { plate: string; currentLitres: number; previousLitres: number }[];
};
type Page = "dashboard" | "tank3d" | "fueling" | "history" | "tank" | "reports" | "audit" | "configuration";

const roleName: Record<Role, string> = { admin: "Administrador", operator: "Operador", viewer: "Consulta" };
const nav: { id: Page; label: string; icon: typeof Fuel; roles?: Role[] }[] = [
  { id: "dashboard", label: "Visão geral", icon: LayoutDashboard },
  { id: "tank3d", label: "Nível do tanque", icon: Gauge },
  { id: "fueling", label: "Novo abastecimento", icon: Fuel, roles: ["admin", "operator"] },
  { id: "history", label: "Abastecimentos", icon: ClipboardList },
  { id: "tank", label: "Estoque do tanque", icon: Boxes },
  { id: "reports", label: "Relatórios", icon: ChartNoAxesCombined },
  { id: "audit", label: "Auditoria", icon: ShieldCheck, roles: ["admin"] },
  { id: "configuration", label: "Configuração", icon: Settings2 },
];
const colors = ["#292d32", "#555b62", "#7d838a", "#a7acb2", "#c5c9ce", "#92979e"];
const fixedResponsibleName = "Guilherme";
const chartGrid = "#e6e8eb";
const chartLabel = "#777d84";
const chartTooltip = { borderRadius: 10, border: "1px solid #e1e3e6", backgroundColor: "#fff", color: "#30343a", boxShadow: "0 8px 22px #11182016" };
const fmt = (value: number, digits = 0) => new Intl.NumberFormat("pt-BR", { minimumFractionDigits: digits, maximumFractionDigits: digits }).format(value);
const findFixedResponsible = (employees: Employee[]) => employees.find(
  (employee) => employee.active && employee.name.trim().toLocaleLowerCase() === fixedResponsibleName.toLocaleLowerCase(),
);
const dateString = (date: Date) => {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
};
const today = () => dateString(new Date());
const monthStart = () => `${today().slice(0, 7)}-01`;
const dateLabel = (date: string) => date ? new Date(`${date}T12:00:00`).toLocaleDateString("pt-BR") : "—";
const xmlEscape = (value: string) => value
  .replaceAll("&", "&amp;")
  .replaceAll("<", "&lt;")
  .replaceAll(">", "&gt;")
  .replaceAll('"', "&quot;")
  .replaceAll("'", "&apos;");

function downloadExcel(rows: unknown[][], filename: string) {
  const worksheetRows = rows.map((row) => `<Row>${row.map((value) => {
    const isNumber = typeof value === "number" && Number.isFinite(value);
    const type = isNumber ? "Number" : "String";
    const cellValue = xmlEscape(String(value ?? ""));
    return `<Cell><Data ss:Type="${type}">${cellValue}</Data></Cell>`;
  }).join("")}</Row>`).join("");
  const workbook = `<?xml version="1.0" encoding="UTF-8"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Worksheet ss:Name="Abastecimentos"><Table>${worksheetRows}</Table></Worksheet>
</Workbook>`;
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([workbook], { type: "application/vnd.ms-excel;charset=utf-8" }));
  link.download = filename;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}

function downloadLibreOffice(rows: unknown[][], filename: string) {
  const worksheetRows = rows.map((row) => `<table:table-row>${row.map((value) => {
    const isNumber = typeof value === "number" && Number.isFinite(value);
    const cellValue = xmlEscape(String(value ?? ""));
    return isNumber
      ? `<table:table-cell office:value-type="float" office:value="${cellValue}"><text:p>${cellValue}</text:p></table:table-cell>`
      : `<table:table-cell office:value-type="string"><text:p>${cellValue}</text:p></table:table-cell>`;
  }).join("")}</table:table-row>`).join("");
  const spreadsheet = `<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
  <office:body><office:spreadsheet><table:table table:name="Abastecimentos">${worksheetRows}</table:table></office:spreadsheet></office:body>
</office:document>`;
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([spreadsheet], { type: "application/vnd.oasis.opendocument.spreadsheet-flat-xml;charset=utf-8" }));
  link.download = filename;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}

function App() {
  const [bootstrap, setBootstrap] = useState<{ setupRequired: boolean; tankInitialized: boolean } | null>(null);
  const [user, setUser] = useState<User | null>(null);
  const [page, setPage] = useState<Page>("dashboard");
  const [notice, setNotice] = useState<{ kind: "success" | "error"; message: string } | null>(null);
  const [loading, setLoading] = useState(true);
  const [theme, setTheme] = useState<"light" | "dark">("dark");
  const [currentTime, setCurrentTime] = useState(() => new Date());

  const refreshAuth = useCallback(async () => {
    try {
      const state = await api<{ setupRequired: boolean; tankInitialized: boolean }>("/bootstrap");
      setBootstrap(state);
      if (!state.setupRequired) setUser(await api<User>("/me"));
    } catch {
      setUser(null);
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => { void refreshAuth(); }, [refreshAuth]);
  useEffect(() => {
    if (!user) return;
    const events = new EventSource("/api/events");
    const handleDataChanged = () => window.dispatchEvent(new Event("server-data-changed"));
    events.addEventListener("data-changed", handleDataChanged);
    return () => {
      events.removeEventListener("data-changed", handleDataChanged);
      events.close();
    };
  }, [user?.id]);
  useEffect(() => {
    document.documentElement.dataset.theme = theme;
  }, [theme]);
  useEffect(() => {
    const timer = window.setInterval(() => setCurrentTime(new Date()), 1000);
    return () => window.clearInterval(timer);
  }, []);
  useEffect(() => {
    if (!notice) return;
    const timer = window.setTimeout(() => setNotice(null), 5200);
    return () => window.clearTimeout(timer);
  }, [notice]);
  useEffect(() => {
    const handleNavigation = (event: Event) => {
      const target = (event as CustomEvent<Page>).detail;
      if (nav.some((item) => item.id === target && (!item.roles || item.roles.includes(user?.role || "viewer")))) setPage(target);
    };
    window.addEventListener("navigate", handleNavigation);
    return () => window.removeEventListener("navigate", handleNavigation);
  }, [user]);

  const notify = useCallback((kind: "success" | "error", message: string) => setNotice({ kind, message }), []);

  if (loading) return <div className="loading-screen"><div className="brand-mark"><Fuel size={22} /></div><span>Preparando seu painel...</span></div>;
  if (bootstrap?.setupRequired) return <AccessScreen setup onSuccess={() => { void refreshAuth(); }} />;
  if (!user) return <AccessScreen onSuccess={() => { void refreshAuth(); }} />;

  const visibleNav = nav.filter((item) =>
    item.id !== "tank" && item.id !== "reports" && item.id !== "audit"
      && (!item.roles || item.roles.includes(user.role)),
  );
  const logout = async () => {
    await api("/logout", { method: "POST" });
    setUser(null);
    setPage("dashboard");
  };

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <img className="company-logo" src="/van-de-velde-logo.png" alt="Van de Velde" />
          <div className="brand-copy"><strong>Controle de Abastecimento</strong></div>
        </div>
        <div className="workspace-label">OPERAÇÃO</div>
        <nav className="side-nav">
          {visibleNav.map((item) => {
            const Icon = item.icon;
            return <button key={item.id} className={`nav-item ${page === item.id ? "active" : ""}`} onClick={() => setPage(item.id)} title={item.label}>
              <Icon size={18} strokeWidth={1.9} /><span>{item.label}</span>{page === item.id && <i />}
            </button>;
          })}
        </nav>
        <div className="sidebar-bottom">
          <button className="profile-button" onClick={logout}>
            <div className="avatar">{user.name.split(" ").map((part) => part[0]).slice(0, 2).join("").toUpperCase()}</div>
            <div className="profile-copy"><strong>{user.name.charAt(0).toLocaleUpperCase("pt-BR") + user.name.slice(1)}</strong><small>{roleName[user.role]}</small></div>
            <LogOut size={16} className="logout-icon" />
          </button>
        </div>
      </aside>
      <main className="main-area">
        <header className="topbar">
          <div className="topbar-right">
            <time className="date-chip" dateTime={currentTime.toISOString()}>{currentTime.toLocaleDateString("pt-BR", { weekday: "short", day: "2-digit", month: "short", year: "numeric" })}</time>
            <time className="clock-chip" dateTime={currentTime.toISOString()} aria-label="Horário local atual">
              <Clock size={14} aria-hidden="true" />
              {currentTime.toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit", second: "2-digit" })}
            </time>
          </div>
        </header>
        <div className="page-content">
          {page === "dashboard" && <DashboardPage />}
          {page === "tank3d" && <Tank3DPage user={user} notify={notify} />}
          {page === "fueling" && <FuelingPage role={user.role} responsibleName={user.name} notify={notify} onDone={() => setPage("history")} />}
          {page === "history" && <HistoryPage user={user} notify={notify} />}
          {page === "tank" && <TankPage user={user} notify={notify} />}
          {page === "reports" && <ReportsPage />}
          {page === "audit" && <AuditPage />}
          {page === "configuration" && <ConfigurationPage
            theme={theme}
            onThemeChange={setTheme}
            isAdmin={user.role === "admin"}
            notify={notify}
            onReset={() => {
              setBootstrap({ setupRequired: true, tankInitialized: false });
              setUser(null);
              setPage("dashboard");
            }}
          />}
        </div>
      </main>
      {notice && <div className={`toast ${notice.kind}`} role="status"><span>{notice.kind === "success" ? <Check size={17} /> : <CircleAlert size={17} />}</span>{notice.message}<button onClick={() => setNotice(null)} aria-label="Fechar"><X size={15} /></button></div>}
    </div>
  );
}

function useServerDataChanges(onUpdate: () => void | Promise<void>) {
  useEffect(() => {
    const handleDataChanged = () => { void onUpdate(); };
    window.addEventListener("server-data-changed", handleDataChanged);
    return () => window.removeEventListener("server-data-changed", handleDataChanged);
  }, [onUpdate]);
}

function AccessScreen({ setup = false, onSuccess }: { setup?: boolean; onSuccess: () => void }) {
  const [setupMode, setSetupMode] = useState(setup);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const handle = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    setError("");
    setBusy(true);
    const form = new FormData(event.currentTarget);
    try {
      if (setupMode) {
        const username = form.get("username");
        await post("/setup", { name: username, username, password: form.get("password") });
        setSetupMode(false);
        setError("Administrador criado. Entre com as credenciais para continuar.");
      } else {
        await post("/login", { username: form.get("username"), password: form.get("password") });
        onSuccess();
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : "Não foi possível concluir a operação.");
    } finally {
      setBusy(false);
    }
  };
  return <div className="access-screen access-screen-simple">
    <form className="access-card" onSubmit={handle}>
      <h2>{setupMode ? "Configure seu acesso" : "Bem-vindo"}</h2>
      <Field label="Usuário"><input name="username" autoComplete="username" required maxLength={60} /></Field>
      <Field label="Senha"><input name="password" type="password" autoComplete={setupMode ? "new-password" : "current-password"} inputMode={setupMode ? "numeric" : undefined} pattern={setupMode ? "[0-9]{4}" : undefined} placeholder={setupMode ? "4 dígitos numéricos" : undefined} required minLength={setupMode ? 4 : 1} maxLength={setupMode ? 4 : 128} /></Field>
      {error && <div className={error.includes("criado") ? "inline-success" : "inline-error"}>{error}</div>}
      <button className="button primary wide" disabled={busy}>{busy ? "Aguarde..." : setupMode ? "Criar administrador" : "Entrar"}</button>
    </form>
  </div>;
}

function PageHeading({ eyebrow, title, description, action }: { eyebrow: string; title: string; description?: string; action?: ReactNode }) {
  return <div className="page-heading"><div><div className="eyebrow">{eyebrow}</div><h1>{title}</h1>{description && <p>{description}</p>}</div>{action}</div>;
}

function Card({ children, className = "" }: { children: ReactNode; className?: string }) {
  return <section className={`card ${className}`}>{children}</section>;
}

function Field({ label, children, hint }: { label: string; children: ReactNode; hint?: string }) {
  return <label className="field"><span>{label}</span>{children}{hint && <small>{hint}</small>}</label>;
}

function MetricCard({ title, value, unit, icon: Icon, tone = "green", caption }: {
  title: string; value: string; unit?: string; icon: typeof Fuel; tone?: string; caption?: string;
}) {
  return <div className="metric-card"><div className={`metric-icon ${tone}`}><Icon size={18} /></div><div className="metric-title">{title}</div>
    <div className="metric-value">{value}<span>{unit}</span></div>{caption && <div className="metric-caption">{caption}</div>}</div>;
}

function LoadingCard() {
  return <div className="loading-inline"><span className="spinner" /> Carregando dados...</div>;
}

function DashboardPage() {
  const [data, setData] = useState<Dashboard | null>(null);
  const [error, setError] = useState("");
  const load = useCallback(() => api<Dashboard>("/dashboard").then(setData).catch((err) => setError(err.message)), []);
  useServerDataChanges(load);
  useEffect(() => {
    void load();
    const timer = window.setInterval(() => { void load(); }, 30_000);
    return () => window.clearInterval(timer);
  }, [load]);
  if (error) return <ErrorPanel message={error} />;
  if (!data) return <LoadingCard />;
  const tank = data.tank;
  const chartData = data.daily.map((item) => ({ ...item, day: new Date(`${item.date}T12:00:00`).toLocaleDateString("pt-BR", { day: "2-digit", month: "short" }) }));
  return <>
    <PageHeading eyebrow="RESUMO DA OPERAÇÃO" title="Visão geral" />
    {tank.low && <div className="alert-banner"><CircleAlert size={19} /><div><strong>Estoque baixo</strong><span>O tanque está com {fmt(tank.balance)} L. Limite de alerta: {fmt(tank.lowStockThreshold)} L.</span></div></div>}
    {!tank.initialized && <div className="alert-banner info"><Settings2 size={19} /><div><strong>Configure o saldo inicial</strong><span>Use Gerenciar estoque abaixo para registrar o saldo físico antes de iniciar os abastecimentos.</span></div></div>}
    <div className="metric-grid">
      <MetricCard title="Estoque disponível" value={fmt(tank.balance)} unit="L" icon={Fuel} tone={tank.low ? "amber" : "green"} caption={`${fmt(tank.occupancy, 1)}% da capacidade ocupada`} />
      <MetricCard title="Abastecido hoje" value={fmt(data.todayLitres, 1)} unit="L" icon={ArrowUpFromLine} tone="blue" caption={`${data.todayCount} abastecimento${data.todayCount === 1 ? "" : "s"} registrado${data.todayCount === 1 ? "" : "s"}`} />
      <MetricCard title="Total no mês" value={fmt(data.monthLitres, 1)} unit="L" icon={Activity} tone="violet" />
      <MetricCard title="Veículos hoje" value={fmt(data.vehiclesToday)} unit="" icon={Truck} tone="amber" />
    </div>
    <div className="dashboard-grid">
      <Card className="chart-card"><div className="card-heading"><div><h3>Consumo diário</h3><p>Litros abastecidos · últimos 14 dias</p></div><span className="chart-key"><i /> Litros</span></div>
        {chartData.length ? <ResponsiveContainer width="100%" height={238}><AreaChart data={chartData} margin={{ top: 10, right: 12, left: -18, bottom: 0 }}>
          <defs><linearGradient id="dailyGradient" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="#555b62" stopOpacity={0.18} /><stop offset="95%" stopColor="#555b62" stopOpacity={0.01} /></linearGradient></defs>
          <CartesianGrid vertical={false} stroke={chartGrid} /><XAxis dataKey="day" axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 12 }} />
          <YAxis axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 12 }} />
          <Tooltip formatter={(value) => [`${fmt(Number(value), 1)} L`, "Abastecido"]} contentStyle={chartTooltip} />
          <Area type="monotone" dataKey="litres" stroke="#555b62" strokeWidth={2.5} fill="url(#dailyGradient)" activeDot={{ r: 5, fill: "#34383d", stroke: "#fff", strokeWidth: 2 }} />
        </AreaChart></ResponsiveContainer> : <EmptyState title="Sem consumo neste período" text="Os registros dos últimos dias aparecerão neste gráfico." />}</Card>
      <Card className="chart-card vehicle-chart-card"><div className="card-heading"><div><h3>Consumo por veículo</h3><p>Distribuição deste mês</p></div></div>
        {data.byVehicle.length ? <div className="vehicle-chart-wrap"><ResponsiveContainer width="100%" height={164}><PieChart><Pie data={data.byVehicle} dataKey="litres" nameKey="plate" innerRadius={49} outerRadius={72} paddingAngle={4} stroke="none">{data.byVehicle.map((item, index) => <Cell key={item.plate} fill={colors[index % colors.length]} />)}</Pie>
          <Tooltip formatter={(value) => [`${fmt(Number(value), 1)} L`, "Consumo"]} contentStyle={chartTooltip} /></PieChart></ResponsiveContainer>
          <div className="vehicle-legend">{data.byVehicle.slice(0, 4).map((vehicle, index) => <div key={vehicle.plate}><i style={{ background: colors[index % colors.length] }} /><span>{vehicle.plate} <small>{vehicle.model}</small></span><b>{fmt(vehicle.litres)} L</b></div>)}</div></div> : <EmptyState title="Sem abastecimentos no mês" text="O comparativo será formado conforme os registros forem feitos." />}</Card>
    </div>
    <div className="dashboard-grid lower-grid">
      <Card><div className="card-heading"><div><h3>Estoque do tanque</h3></div><button className="text-button" onClick={() => window.dispatchEvent(new CustomEvent("navigate", { detail: "tank" }))}>Gerenciar estoque <span>→</span></button></div>
        <div className="tank-progress-label"><strong>{fmt(tank.balance)} <small>L</small></strong><span>{fmt(tank.occupancy, 1)}% ocupado</span></div>
        <div className="progress-track"><div className={`progress-fill ${tank.low ? "warning" : ""}`} style={{ width: `${Math.min(tank.occupancy, 100)}%` }} /><i style={{ left: `${tank.lowStockThreshold / tank.capacity * 100}%` }} /></div>
        <div className="progress-scale"><span>0 L</span><span>Alerta · {fmt(tank.lowStockThreshold)} L</span><span>{fmt(tank.capacity)} L</span></div>
      </Card>
      <Card className="recent-card"><div className="card-heading"><div><h3>Abastecimentos recentes</h3></div><button className="text-button" onClick={() => window.dispatchEvent(new CustomEvent("navigate", { detail: "history" }))}>Ver histórico <span>→</span></button></div>
        {data.recent.length ? <div className="recent-list">{data.recent.map((item) => <div className="recent-row" key={item.id}><div className="recent-icon"><Fuel size={15} /></div><div className="recent-main"><strong>{item.plate}<small>{item.code} · {dateLabel(item.date)}</small></strong></div><div className="recent-volume"><strong>{fmt(item.litres, 1)} L</strong><small>{item.employeeName}</small></div></div>)}</div> : <EmptyState title="Nenhum registro ainda" text="Seus abastecimentos aparecerão aqui." />}</Card>
    </div>
  </>;
}

function Tank3DPage({ user, notify }: { user: User; notify: (kind: "success" | "error", message: string) => void }) {
  const [tank, setTank] = useState<Tank | null>(null);
  const [error, setError] = useState("");
  const [movements, setMovements] = useState<Movement[]>([]);
  const [historyError, setHistoryError] = useState("");
  const [editing, setEditing] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const load = useCallback(async () => {
    const [tankResult, historyResult] = await Promise.allSettled([
      api<Tank>("/tank"),
      api<Movement[]>("/tank/movements?source=stock-editor"),
    ]);
    if (tankResult.status === "fulfilled") {
      setTank(tankResult.value);
      setError("");
    } else {
      setError(tankResult.reason instanceof Error ? tankResult.reason.message : "Não foi possível carregar o estoque.");
    }
    if (historyResult.status === "fulfilled") {
      setMovements(historyResult.value);
      setHistoryError("");
    } else {
      setHistoryError(historyResult.reason instanceof Error ? historyResult.reason.message : "Não foi possível carregar o histórico de lançamentos.");
    }
  }, []);
  useServerDataChanges(load);
  useEffect(() => {
    void load();
    const timer = window.setInterval(() => { void load(); }, 30_000);
    window.addEventListener("focus", load);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener("focus", load);
    };
  }, [load]);
  return <>
    <div className="page-heading">
      <div><div className="eyebrow">ESTOQUE / {showHistory ? "HISTÓRICO DE LANÇAMENTOS" : "VISUALIZAÇÃO 3D"}</div><h1>{showHistory ? "Histórico de Lançamentos" : "Nível do tanque"}</h1></div>
      <div className="tank-page-actions">
        {user.role === "admin" && <button className="button secondary" onClick={() => setEditing(true)}><Settings2 size={16} />Editar estoque</button>}
        <button className={`button ${showHistory ? "primary" : "secondary"}`} aria-pressed={showHistory} onClick={() => setShowHistory((visible) => !visible)}>
          {showHistory ? <Gauge size={16} /> : <ClipboardList size={16} />}{showHistory ? "Voltar ao tanque" : "Histórico de Lançamentos"}
        </button>
      </div>
    </div>
    {!showHistory && tank?.low && <div className="alert-banner"><CircleAlert size={19} /><div><strong>Estoque baixo</strong><span>O tanque está com {fmt(tank.balance)} L. Limite de alerta: {fmt(tank.lowStockThreshold)} L.</span></div></div>}
    {!showHistory && error && <ErrorPanel message={error} />}
    {showHistory ? <TankStockHistory movements={movements} error={historyError} /> : !tank ? <LoadingCard /> : <TankVisualization tank={tank} />}
    {editing && tank && <TankStockEditor tank={tank} notify={notify} onClose={() => setEditing(false)} onSaved={load} />}
  </>;
}

function TankStockHistory({ movements, error }: { movements: Movement[]; error: string }) {
  return <Card className="stock-editor-history-card">
    <div className="card-heading">
      <div><h3>Histórico de Lançamentos</h3><p>{movements.length} registro{movements.length === 1 ? "" : "s"}</p></div>
    </div>
    {error ? <ErrorPanel message={error} /> : movements.length ? <div className="stock-editor-history-list">
      {movements.map((movement) => {
        const isInitial = movement.type === "initial";
        const isAddition = movement.type === "entry"
          || (movement.type === "adjustment" && movement.balanceAfter >= movement.balanceBefore);
        const label = isInitial ? "Saldo inicial" : movement.type === "entry" ? "Entrada de diesel" : `Ajuste · ${isAddition ? "entrada" : "saída"}`;
        const sign = isInitial ? "" : isAddition ? "+" : "−";
        return <article className="stock-editor-history-item" key={movement.id}>
          <div className="stock-editor-history-top">
            <span className={`movement-type ${movement.type}`}><i />{label}</span>
            <strong className={isInitial || isAddition ? "positive-volume" : "negative-volume"}>{sign}{fmt(movement.litres, 1)} L</strong>
          </div>
          <time className="stock-editor-history-time">
            {new Date(movement.occurredAt).toLocaleDateString("pt-BR")} · {new Date(movement.occurredAt).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })}
          </time>
          <p className="stock-editor-history-reason">{movement.justification || "Sem descrição"}</p>
          <small>Saldo: {fmt(movement.balanceBefore, 1)} → {fmt(movement.balanceAfter, 1)} L · {movement.employeeName}</small>
        </article>;
      })}
    </div> : <EmptyState title="Nenhum lançamento ainda" text="Os registros e as descrições de Editar estoque aparecerão aqui." />}
  </Card>;
}

function TankStockEditor({ tank, notify, onClose, onSaved }: {
  tank: Tank; notify: (kind: "success" | "error", message: string) => void;
  onClose: () => void; onSaved: () => Promise<void>;
}) {
  const [employeeId, setEmployeeId] = useState("");
  const [amount, setAmount] = useState("");
  const [justification, setJustification] = useState("");
  const [direction, setDirection] = useState<"in" | "out">("in");
  const [loadingEmployee, setLoadingEmployee] = useState(true);
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    let active = true;
    void api<Employee[]>("/employees")
      .then((items) => {
        if (!active) return;
        const responsible = findFixedResponsible(items);
        if (responsible) setEmployeeId(String(responsible.id));
        else notify("error", `O responsável ${fixedResponsibleName} não foi encontrado ou está inativo.`);
      })
      .catch((error) => { if (active) notify("error", error instanceof Error ? error.message : "Falha ao carregar o responsável."); })
      .finally(() => { if (active) setLoadingEmployee(false); });
    return () => { active = false; };
  }, [notify]);

  const litres = Number(amount || 0);
  const maximum = tank.initialized
    ? direction === "in" ? tank.capacity - tank.balance : tank.balance
    : tank.capacity;
  const balanceAfter = tank.initialized
    ? tank.balance + (direction === "in" ? litres : -litres)
    : litres;
  const submit = async (event: FormEvent) => {
    event.preventDefault();
    setBusy(true);
    try {
      const movement = { litres, employeeId: Number(employeeId), justification: justification.trim() };
      if (!tank.initialized) {
        await post("/tank/initial", movement);
        notify("success", "Saldo inicial do tanque configurado e auditado.");
      } else if (direction === "in") {
        await post("/tank/entries", movement);
        notify("success", "Entrada de diesel registrada.");
      } else {
        await post("/tank/adjustments", { ...movement, direction });
        notify("success", "Saída de diesel registrada.");
      }
      await onSaved();
      onClose();
    } catch (error) {
      notify("error", error instanceof Error ? error.message : "Falha ao movimentar o estoque.");
    } finally {
      setBusy(false);
    }
  };

  return <div className="modal-backdrop" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
    <div className="modal" role="dialog" aria-modal="true" aria-labelledby="tank-stock-editor-title">
      <button className="modal-close" type="button" onClick={onClose} aria-label="Fechar"><X size={18} /></button>
      <div className="modal-icon"><Fuel size={19} /></div>
      <h2 id="tank-stock-editor-title">{tank.initialized ? "Editar estoque do tanque" : "Configurar saldo inicial"}</h2>
      <p>{tank.initialized ? "Registre a entrada ou saída de diesel. O saldo e a auditoria serão atualizados." : "Informe o saldo físico atual do tanque. Esta configuração será registrada em auditoria."}</p>
      {tank.initialized && <div className="movement-tabs">
        <button type="button" className={direction === "in" ? "selected" : ""} onClick={() => setDirection("in")}><ArrowDownToLine size={15} />Adicionar diesel</button>
        <button type="button" className={direction === "out" ? "selected" : ""} onClick={() => setDirection("out")}><ArrowUpFromLine size={15} />Remover diesel</button>
      </div>}
      <form onSubmit={submit}>
        <Field label={`Quantidade em litros (máximo ${fmt(maximum, 1)} L)`}>
          <input type="number" min={tank.initialized ? "0.001" : "0"} max={maximum} step="0.001" required value={amount} onChange={(event) => setAmount(event.target.value)} placeholder="Informe o volume" />
        </Field>
        <Field label="Justificativa"><textarea rows={3} maxLength={500} required value={justification} onChange={(event) => setJustification(event.target.value)} placeholder="Ex.: recebimento de combustível ou ajuste após conferência" /></Field>
        <div className="stock-after"><span>Saldo após movimentação</span><strong>{fmt(balanceAfter, 1)} L</strong></div>
        <div className="modal-actions">
          <button type="button" className="button secondary" onClick={onClose}>Cancelar</button>
          <button className="button primary" disabled={busy || loadingEmployee || !employeeId || amount === "" || litres > maximum || !justification.trim()}>
            {busy ? "Salvando..." : !tank.initialized ? "Definir saldo inicial" : direction === "in" ? "Adicionar diesel" : "Remover diesel"}
          </button>
        </div>
      </form>
      <small className="tank-editor-responsible">Responsável: {fixedResponsibleName}</small>
    </div>
  </div>;
}

function horizontalTankLevel(percentage: number) {
  const target = Math.max(0, Math.min(percentage, 100)) / 100;
  if (target === 0 || target === 1) return target;
  let low = 0;
  let high = 1;
  for (let iteration = 0; iteration < 32; iteration += 1) {
    const height = (low + high) / 2;
    const chord = 1 - 2 * height;
    const area = (Math.acos(chord) - chord * Math.sqrt(1 - chord * chord)) / Math.PI;
    if (area < target) low = height;
    else high = height;
  }
  return (low + high) / 2;
}

function TankVisualization({ tank }: { tank: Tank }) {
  const percentage = tank.initialized ? Math.max(0, Math.min(tank.occupancy, 100)) : 0;
  const interiorTop = 115;
  const interiorBottom = 352;
  const liquidTop = interiorBottom - (interiorBottom - interiorTop) * horizontalTankLevel(percentage);
  const liquidHeight = Math.max(0, interiorBottom - liquidTop + 4);
  return <Card className="tank-3d-card horizontal-tank-card">
    <div className="card-heading tank-3d-heading">
      <div><h3>Simulação 3D do tanque</h3><p>Nível visual proporcional ao volume armazenado</p></div>
      <span className={`stock-status ${tank.low ? "low" : ""}`}><i />{tank.low ? "ESTOQUE BAIXO" : tank.initialized ? "NÍVEL NORMAL" : "SEM LEITURA"}</span>
    </div>
    <div className="horizontal-tank-stage">
      <svg className="horizontal-tank-svg" viewBox="0 0 760 440" role="img"
        aria-label={tank.initialized
          ? `Tanque horizontal com ${fmt(tank.balance, 1)} litros de ${fmt(tank.capacity)} litros, ${fmt(percentage, 1)} por cento`
          : "Tanque horizontal vazio: saldo inicial ainda não configurado"}>
        <defs>
          <linearGradient id="horizontalTankShell" x1="0" x2="1">
            <stop offset="0" stopColor="#72777d" />
            <stop offset=".08" stopColor="#d5d8dc" />
            <stop offset=".22" stopColor="#fff" />
            <stop offset=".46" stopColor="#b2b6bb" />
            <stop offset=".72" stopColor="#f5f6f7" />
            <stop offset=".94" stopColor="#a1a6ac" />
            <stop offset="1" stopColor="#666b72" />
          </linearGradient>
          <linearGradient id="horizontalTankInterior" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0" stopColor="#72777d" />
            <stop offset="1" stopColor="#4a4f55" />
          </linearGradient>
          <linearGradient id="horizontalDiesel" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0" stopColor="#f0f1f2" />
            <stop offset=".48" stopColor="#b8bcc1" />
            <stop offset="1" stopColor="#858a91" />
          </linearGradient>
          <linearGradient id="horizontalBase" x1="0" x2="0" y1="0" y2="1">
            <stop offset="0" stopColor="#b0b4b9" />
            <stop offset="1" stopColor="#757a81" />
          </linearGradient>
          <clipPath id="horizontalTankClip">
            <path d="M148 115 H578 C638 115 672 158 672 233 C672 309 638 352 578 352 H148 C88 352 68 309 68 233 C68 158 88 115 148 115 Z" />
          </clipPath>
        </defs>
        <ellipse cx="380" cy="408" rx="330" ry="18" fill="#020914" opacity=".48" />
        <path d="M65 382 H695 V407 H65 Z" fill="url(#horizontalBase)" />
        <path d="M65 382 H695" stroke="#d6e2e3" strokeWidth="4" />
        <path d="M168 324 H224 V384 H168 Z M536 324 H592 V384 H536 Z" fill="url(#horizontalBase)" stroke="#858a91" strokeWidth="2" />
        <path d="M148 91 H578 C657 91 693 147 693 233 C693 318 657 375 578 375 H148 C69 375 47 318 47 233 C47 147 69 91 148 91 Z" fill="url(#horizontalTankShell)" stroke="#898e94" strokeWidth="3" />
        <g clipPath="url(#horizontalTankClip)">
          <path d="M65 112 H675 V355 H65 Z" fill="url(#horizontalTankInterior)" opacity=".72" />
          {percentage > 0 && <>
            <rect x="65" y={liquidTop} width="610" height={liquidHeight} fill="url(#horizontalDiesel)" />
            <path d={`M69 ${liquidTop + 4} Q180 ${liquidTop - 7} 290 ${liquidTop + 3} T510 ${liquidTop + 3} T672 ${liquidTop + 4} V${liquidTop + 15} Q565 ${liquidTop + 8} 455 ${liquidTop + 15} T235 ${liquidTop + 15} T69 ${liquidTop + 15} Z`} fill="#f8d98b" opacity=".53" />
            <path className="horizontal-liquid-line" d={`M71 ${liquidTop + 5} Q180 ${liquidTop - 5} 290 ${liquidTop + 5} T510 ${liquidTop + 5} T672 ${liquidTop + 5}`} fill="none" stroke="#fff0bd" strokeWidth="3" opacity=".76" />
          </>}
        </g>
        <path d="M148 94 C79 94 51 149 51 233 C51 317 79 372 148 372" fill="none" stroke="#fff" strokeWidth="9" opacity=".68" />
        <path d="M578 94 C657 94 690 149 690 233 C690 317 657 372 578 372" fill="none" stroke="#73787f" strokeWidth="10" opacity=".65" />
        <path d="M148 91 H578 C657 91 693 147 693 233 C693 318 657 375 578 375 H148 C69 375 47 318 47 233 C47 147 69 91 148 91 Z" fill="none" stroke="#92979e" strokeWidth="3" />
        <path d="M94 125 H648" stroke="#fff" strokeWidth="17" opacity=".26" />
        <path d="M182 355 V393 H210 V355 M550 355 V393 H578 V355" fill="none" stroke="#858a91" strokeWidth="5" />
        <path d="M232 91 V57 H528 V91 M232 57 V39 H528 V57 M232 39 V91 M528 39 V91" fill="none" stroke="#646a72" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
        <g fill="none" stroke="#646a72" strokeWidth="4" strokeLinecap="round">
          <path d="M366 41 V157 M394 41 V157 M366 183 V375 M394 183 V375" />
          <path d="M367 54 H393 M367 84 H393 M367 114 H393 M367 144 H393 M367 194 H393 M367 224 H393 M367 254 H393 M367 284 H393 M367 314 H393 M367 344 H393 M367 374 H393" />
        </g>
        <rect x="356" y="91" width="48" height="20" rx="2" fill="url(#horizontalBase)" stroke="#858a91" strokeWidth="2" />
        <path d="M130 160 L165 219 H95 Z" fill="#d3d5d8" stroke="#41464c" strokeWidth="3" strokeLinejoin="round" />
        <path d="M130 177 C125 187 139 187 131 199 C141 196 145 186 138 180 C138 186 133 186 130 177 Z" fill="#232f2d" />
        <path d="M125 204 H136" stroke="#232f2d" strokeWidth="3" strokeLinecap="round" />
      </svg>
      <div className="horizontal-tank-readout">
        <span>{tank.initialized ? "ESTOQUE ATUAL" : "SALDO PENDENTE"}</span>
        <strong>{tank.initialized ? fmt(tank.balance, 1) : "—"}<small>{tank.initialized ? "L" : ""}</small></strong>
        <em>{tank.initialized ? `${fmt(percentage, 1)}% da capacidade` : "Configure o saldo inicial"}</em>
      </div>
    </div>
    <div className="horizontal-tank-summary">
      <div className="horizontal-current"><span>LITROS DISPONÍVEIS</span><strong>{tank.initialized ? fmt(tank.balance, 1) : "—"} <small>{tank.initialized ? "L" : ""}</small></strong></div>
      <div><span>OCUPAÇÃO</span><strong>{tank.initialized ? `${fmt(percentage, 1)}%` : "—"}</strong></div>
      <div><span>ESPAÇO LIVRE</span><strong>{tank.initialized ? `${fmt(Math.max(0, tank.capacity - tank.balance))} L` : "—"}</strong></div>
      <div><span>CAPACIDADE MÁXIMA</span><strong>{fmt(tank.capacity)} L</strong></div>
      <div><span>ALERTA DE ESTOQUE</span><strong>{fmt(tank.lowStockThreshold)} L</strong></div>
    </div>
  </Card>;
}

function FuelingPage({ role, responsibleName, notify, onDone }: { role: Role; responsibleName: string; notify: (kind: "success" | "error", message: string) => void; onDone: () => void }) {
  const [tank, setTank] = useState<Tank | null>(null);
  const [refreshPreviousOdometer, setRefreshPreviousOdometer] = useState(0);
  const [form, setForm] = useState({ plate: "", odometer: "", pumpStart: "", pumpEnd: "", pumpResetReason: "", resetLitres: "" });
  const [currentTime, setCurrentTime] = useState(() => new Date());
  const [previousOdometer, setPreviousOdometer] = useState<{ value: number; code: string } | null>(null);
  const [loadingPreviousOdometer, setLoadingPreviousOdometer] = useState(false);
  const [odometerQueryError, setOdometerQueryError] = useState("");
  const [busy, setBusy] = useState(false);
  const [warning, setWarning] = useState("");
  const refreshCurrentData = useCallback(() => {
    void api<Tank>("/tank").then(setTank).catch((err) => notify("error", err.message));
    setRefreshPreviousOdometer((value) => value + 1);
  }, [notify]);
  useServerDataChanges(refreshCurrentData);
  useEffect(() => {
    refreshCurrentData();
  }, [refreshCurrentData]);
  useEffect(() => {
    const timer = window.setInterval(() => setCurrentTime(new Date()), 15_000);
    return () => window.clearInterval(timer);
  }, []);
  useEffect(() => {
    const plate = form.plate.trim().toUpperCase();
    if (!plate) {
      setPreviousOdometer(null);
      setLoadingPreviousOdometer(false);
      setOdometerQueryError("");
      return;
    }
    let active = true;
    setLoadingPreviousOdometer(true);
    setOdometerQueryError("");
    void api<Fueling[]>(`/fuelings?plate=${encodeURIComponent(plate)}&status=confirmed&exact=true`)
      .then((rows) => {
        if (!active) return;
        const latest = rows[0];
        setPreviousOdometer(latest ? { value: latest.odometerEnd, code: latest.code } : null);
      })
      .catch((err) => {
        if (!active) return;
        setOdometerQueryError("Não foi possível consultar a quilometragem anterior.");
        notify("error", err.message);
      })
      .finally(() => { if (active) setLoadingPreviousOdometer(false); });
    return () => { active = false; };
  }, [form.plate, notify, refreshPreviousOdometer]);
  useEffect(() => {
    if (!previousOdometer || !form.odometer || Number(form.odometer) >= previousOdometer.value) {
      setWarning("");
      return;
    }
    setWarning(`KM atual menor que o último registrado (${fmt(previousOdometer.value)} km em ${previousOdometer.code}). Confira antes de salvar.`);
  }, [form.odometer, previousOdometer]);
  const litres = Number(form.pumpEnd) > Number(form.pumpStart) ? Number(form.pumpEnd) - Number(form.pumpStart) : Number(form.resetLitres || 0);
  const set = (key: keyof typeof form, value: string | boolean) => setForm((current) => ({ ...current, [key]: value }));
  const enterPlate = (plate: string) => {
    const value = plate.trim().toUpperCase();
    setPreviousOdometer(null);
    setLoadingPreviousOdometer(Boolean(value));
    setWarning("");
    setOdometerQueryError("");
    set("plate", value);
  };
  const submit = async (event: FormEvent) => {
    event.preventDefault();
    setBusy(true);
    try {
      const result = await post<{ code: string; litres: number; odometerWarning: boolean }>("/fuelings", {
        plate: form.plate.trim().toUpperCase(), odometer: Number(form.odometer),
        pumpStart: Number(form.pumpStart), pumpEnd: Number(form.pumpEnd),
        resetLitres: form.resetLitres ? Number(form.resetLitres) : undefined,
        pumpResetReason: form.pumpResetReason,
      });
      notify("success", `Abastecimento ${result.code} registrado · ${fmt(result.litres, 1)} litros.`);
      if (result.odometerWarning) notify("error", "Registro salvo com alerta: KM atual inferior ao último valor registrado.");
      onDone();
    } catch (error) {
      notify("error", error instanceof Error ? error.message : "Não foi possível registrar o abastecimento.");
    } finally { setBusy(false); }
  };
  return <>
    <PageHeading eyebrow="OPERAÇÃO / NOVO REGISTRO" title="Abastecimento de diesel" description="Registre a operação e mantenha o estoque da frota atualizado." />
    {tank && !tank.initialized && <div className="alert-banner info"><Settings2 size={19} /><div><strong>Saldo inicial pendente</strong><span>Um administrador precisa configurar o saldo inicial do tanque antes do primeiro abastecimento.</span></div></div>}
    <form onSubmit={submit} className="fueling-layout">
      <div className="form-column">
        <Card className="form-card"><SectionTitle number="01" title="Veículo e quilometragem" description="Informe a placa e o hodômetro atual" />
          <div className="form-grid two">
            <Field label="Placa do caminhão"><input type="text" required maxLength={12} autoCapitalize="characters" autoComplete="off" spellCheck={false} placeholder="Ex.: ABC1D23" value={form.plate} onChange={(e) => enterPlate(e.target.value)} /></Field>
            <Field label="KM atual do caminhão"><input type="number" min="0" step="0.1" required placeholder="Ex.: 45.620" value={form.odometer} onChange={(e) => set("odometer", e.target.value)} /></Field>
          </div>
          {warning && <div className="inline-warning"><CircleAlert size={15} />{warning}</div>}
        </Card>
        <Card className="form-card"><SectionTitle number="02" title="Mostrador da bomba" description="A quantidade é calculada automaticamente pela diferença das leituras" />
          <div className="form-grid two">
            <Field label="Leitura inicial (litros)"><input type="number" min="0" step="0.001" required placeholder="Ex.: 1.250" value={form.pumpStart} onChange={(e) => set("pumpStart", e.target.value)} /></Field>
            <Field label="Leitura final (litros)"><input type="number" min="0" step="0.001" required placeholder="Ex.: 1.310" value={form.pumpEnd} onChange={(e) => set("pumpEnd", e.target.value)} /></Field>
          </div>
          {form.pumpStart !== "" && form.pumpEnd !== "" && Number(form.pumpEnd) < Number(form.pumpStart) && <div className="reset-panel">
            <div className="reset-heading"><CircleAlert size={16} /><strong>Possível reinicialização do mostrador</strong></div>
            <p>{role === "admin" ? "Registre os litros manualmente e justifique a reinicialização. A ação ficará registrada na auditoria." : "A reinicialização do mostrador exige autorização de um administrador."}</p>
            {role === "admin" && <div className="form-grid two"><Field label="Litros abastecidos"><input type="number" min="0.001" step="0.001" required placeholder="Volume real" value={form.resetLitres} onChange={(e) => set("resetLitres", e.target.value)} /></Field>
              <Field label="Justificativa da reinicialização"><input maxLength={500} required placeholder="Descreva o motivo" value={form.pumpResetReason} onChange={(e) => set("pumpResetReason", e.target.value)} /></Field></div>}
          </div>}
          <div className="litres-result"><div className="litres-icon"><Fuel size={19} /></div><div><small>QUANTIDADE ABASTECIDA</small><strong>{fmt(Math.max(0, litres), 1)} <span>L</span></strong></div><div className="formula">{form.pumpStart !== "" && form.pumpEnd !== "" && Number(form.pumpEnd) < Number(form.pumpStart) ? "Volume informado após reinicialização" : "Leitura final − leitura inicial"}</div></div>
        </Card>
      </div>
      <aside className="form-aside">
        <Card className="summary-card"><div className="summary-header"><span className="summary-label">RESUMO DO REGISTRO</span><span className="draft-tag">NOVO</span></div>
          <div className="summary-vehicle"><div className="vehicle-summary-icon"><Truck size={20} /></div><div><small>VEÍCULO</small><strong>{form.plate || "Digite a placa"}</strong><span>{form.plate ? "Identificado pela placa" : "Placa do caminhão"}</span></div></div>
          <div className="summary-row"><span>Data e horário</span><strong>{dateLabel(dateString(currentTime))} · {currentTime.toTimeString().slice(0, 5)}</strong></div>
          <div className="summary-row"><span>KM atual</span><strong>{form.odometer ? `${fmt(Number(form.odometer), 1)} km` : "—"}</strong></div>
          <div className="summary-row"><span>Responsável</span><strong>{responsibleName}</strong></div>
          <div className="summary-fuel"><small>TOTAL A ABASTECER</small><strong>{fmt(Math.max(0, litres), 1)} <span>L</span></strong></div>
          {tank && <div className={`stock-after ${tank.balance < litres ? "stock-error" : ""}`}><span>Estoque após abastecimento</span><strong>{fmt(tank.balance - litres)} L</strong>{tank.balance < litres && <small>Saldo insuficiente para este abastecimento.</small>}</div>}
          <button className="button primary wide submit-fueling" disabled={busy || !tank?.initialized || !form.plate.trim() || loadingPreviousOdometer || Boolean(odometerQueryError) || !form.odometer || !form.pumpStart || !form.pumpEnd || litres <= 0}>
            <Fuel size={17} /> {busy ? "Registrando..." : "Confirmar abastecimento"}
          </button>
          <div className="summary-secure"><ShieldCheck size={15} /> Registro protegido com trilha de auditoria</div>
        </Card>
      </aside>
    </form>
  </>;
}

function SectionTitle({ number, title, description }: { number: string; title: string; description: string }) {
  return <div className="section-title"><span>{number}</span><div><h3>{title}</h3><p>{description}</p></div></div>;
}

function HistoryPage({ user, notify }: { user: User; notify: (kind: "success" | "error", message: string) => void }) {
  const [rows, setRows] = useState<Fueling[]>([]);
  const [filters, setFilters] = useState({ from: monthStart(), to: today(), plate: "" });
  const [plateSummary, setPlateSummary] = useState<PlateSummary | null>(null);
  const [summaryLoading, setSummaryLoading] = useState(false);
  const [summaryError, setSummaryError] = useState("");
  const [summaryRefresh, setSummaryRefresh] = useState(0);
  const [loading, setLoading] = useState(true);
  const [cancel, setCancel] = useState<Fueling | null>(null);
  const [detail, setDetail] = useState<Fueling | null>(null);
  const [employeesList, setEmployeesList] = useState<Employee[]>([]);
  const load = useCallback(async () => {
    setLoading(true);
    try {
      const staff = await api<Employee[]>("/employees");
      setEmployeesList(staff.filter((employee) => employee.active));
      const responsible = findFixedResponsible(staff);
      if (!responsible) throw new Error(`O responsável ${fixedResponsibleName} não foi encontrado ou está inativo.`);
      const params = new URLSearchParams(Object.entries({ ...filters, employeeId: String(responsible.id) }).filter(([, value]) => value));
      setRows(await api<Fueling[]>(`/fuelings?${params}`));
    } catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao carregar o histórico."); }
    finally { setLoading(false); }
  }, [filters, notify]);
  useServerDataChanges(load);
  const refreshPlateSummary = useCallback(() => setSummaryRefresh((value) => value + 1), []);
  useServerDataChanges(refreshPlateSummary);
  useEffect(() => { void load(); }, [load]);
  useEffect(() => {
    const plate = filters.plate.trim().toUpperCase();
    if (!plate) {
      setPlateSummary(null);
      setSummaryError("");
      setSummaryLoading(false);
      return;
    }
    let active = true;
    setSummaryLoading(true);
    setSummaryError("");
    void api<PlateSummary>(`/fuelings/plate-summary?plate=${encodeURIComponent(plate)}`)
      .then((summary) => { if (active) setPlateSummary(summary); })
      .catch((error) => { if (active) setSummaryError(error instanceof Error ? error.message : "Falha ao calcular os totais da placa."); })
      .finally(() => { if (active) setSummaryLoading(false); });
    return () => { active = false; };
  }, [filters.plate, summaryRefresh]);
  const handleCancel = async (reason: string, employeeId: number) => {
    if (!cancel) return;
    try {
      await post(`/fuelings/${cancel.id}/cancel`, { reason, employeeId });
      notify("success", `${cancel.code} cancelado. O histórico e a movimentação foram preservados.`);
      setCancel(null); await load();
    } catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao cancelar."); }
  };
  const historyRows = [
    ["Número", "Data", "Horário", "Placa", "Responsável", "KM", "Leitura inicial", "Leitura final", "Litros", "Status"],
    ...rows.map((r) => [r.code, r.date, r.time, r.plate, r.employeeName, r.odometerEnd, r.pumpStart, r.pumpEnd, r.litres, r.status === "confirmed" ? "Confirmado" : "Cancelado"]),
  ];
  const exportRows = () => downloadExcel(historyRows, "historico-abastecimentos.xls");
  const exportLibreOfficeRows = () => downloadLibreOffice(historyRows, "historico-abastecimentos.fods");
  const cancellationResponsible = findFixedResponsible(employeesList);
  return <>
    <PageHeading eyebrow="REGISTROS / ABASTECIMENTOS" title="Histórico de abastecimentos" description="Consulte, filtre e exporte os registros da operação."
      action={<div className="heading-actions"><button className="button secondary" onClick={exportRows}><ArrowDownToLine size={16} /> Exportar Excel</button><button className="button secondary" onClick={exportLibreOfficeRows}><ArrowDownToLine size={16} /> Exportar LibreOffice</button><button className="button secondary" onClick={() => window.print()}><Printer size={16} /> Imprimir</button></div>} />
    <Card className="filter-card"><div className="filter-grid">
      <Field label="Pesquisar por placa"><div className="input-icon"><Search size={16} /><input placeholder="Ex.: ABC1D23" value={filters.plate} onChange={(e) => setFilters({ ...filters, plate: e.target.value })} /></div></Field>
      <Field label="Responsável"><input value={fixedResponsibleName} readOnly /></Field>
      <Field label="Data inicial"><input type="date" value={filters.from} onChange={(e) => setFilters({ ...filters, from: e.target.value })} /></Field>
      <Field label="Data final"><input type="date" value={filters.to} onChange={(e) => setFilters({ ...filters, to: e.target.value })} /></Field>
    </div><div className="filter-foot"><span>{loading ? "Atualizando..." : `${rows.length} registro${rows.length === 1 ? "" : "s"} encontrado${rows.length === 1 ? "" : "s"}`}</span><button className="text-button" onClick={() => setFilters({ from: "", to: "", plate: "" })}>Limpar filtros</button></div></Card>
    {filters.plate.trim() && <div className="plate-summary-section">
      {summaryLoading && <LoadingCard />}
      {!summaryLoading && summaryError && <ErrorPanel message={summaryError} />}
      {!summaryLoading && !summaryError && plateSummary?.plate && <>
        <div className="eyebrow plate-summary-caption">TOTAL ACUMULADO · {plateSummary.plate} · TODOS OS PERÍODOS · ABASTECIMENTOS CONFIRMADOS</div>
        <div className="report-summary-grid plate-summary-grid">
          <MetricCard title="KM total percorrido" value={fmt(plateSummary.totalDistance, 1)} unit="km" icon={Gauge} tone="blue"
            caption={plateSummary.fuelingCount === 0 ? "Não há abastecimentos confirmados para somar"
              : plateSummary.fuelingCount === 1 ? "A distância será calculada a partir do próximo abastecimento"
                : "Soma das distâncias entre abastecimentos confirmados"} />
          <MetricCard title="Litros abastecidos" value={fmt(plateSummary.totalLitres, 1)} unit="L" icon={Fuel} tone="green" caption={`${plateSummary.fuelingCount} abastecimento${plateSummary.fuelingCount === 1 ? "" : "s"} confirmado${plateSummary.fuelingCount === 1 ? "" : "s"}`} />
        </div>
      </>}
      {!summaryLoading && !summaryError && !plateSummary?.plate && <div className="inline-warning">Digite a placa completa para consultar os totais acumulados.</div>}
    </div>}
    <Card className="table-card"><div className="table-wrap"><table><thead><tr><th>ABASTECIMENTO</th><th>DATA / HORA</th><th>VEÍCULO</th><th>RESPONSÁVEL</th><th>QUILOMETRAGEM</th><th>MOSTRADOR DA BOMBA</th><th>LITROS</th><th>STATUS</th>{user.role === "admin" && <th />}</tr></thead>
      <tbody>{rows.map((r) => <tr key={r.id}><td><button className="code-button" onClick={() => setDetail(r)}>{r.code}</button></td><td>{dateLabel(r.date)}<small className="cell-sub">{r.time}</small></td>
        <td><strong>{r.plate}</strong><small className="cell-sub">{r.model}</small></td><td>{r.employeeName}</td>
        <td>{fmt(r.odometerStart)} → {fmt(r.odometerEnd)}<small className="cell-sub">{fmt(r.distance, 1)} km</small>{Boolean(r.odometerWarning) && <small className="warning-cell">KM abaixo do último registro</small>}</td>
        <td>{fmt(r.pumpStart, 1)} → {fmt(r.pumpEnd, 1)}<small className="cell-sub">{Boolean(r.fullTank) ? "Tanque cheio" : "Parcial"}</small></td><td><strong className="litre-cell">{fmt(r.litres, 1)} L</strong></td>
        <td><span className={`status-pill ${r.status === "confirmed" ? "confirmed" : "cancelled"}`}><i />{r.status === "confirmed" ? "Confirmado" : "Cancelado"}</span></td>
        {user.role === "admin" && <td>{r.status === "confirmed" && <button className="table-action" onClick={() => setCancel(r)} title="Cancelar com justificativa"><X size={16} /></button>}</td>}</tr>)}
      {!rows.length && !loading && <tr><td colSpan={user.role === "admin" ? 9 : 8}><EmptyState title="Nenhum abastecimento encontrado" text="Ajuste os filtros ou registre o primeiro abastecimento." /></td></tr>}
      {loading && <tr><td colSpan={9}><LoadingCard /></td></tr>}</tbody></table></div></Card>
    {cancel && <CancelModal fueling={cancel} responsible={cancellationResponsible} onClose={() => setCancel(null)} onConfirm={handleCancel} />}
      {detail && <FuelingDetailModal fueling={detail} onClose={() => setDetail(null)} />}
  </>;
}

function FuelingDetailModal({ fueling, onClose }: { fueling: Fueling; onClose: () => void }) {
  return <div className="modal-backdrop" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}><div className="modal detail-modal">
      <button className="modal-close" onClick={onClose} aria-label="Fechar"><X size={18} /></button>
      <div className="modal-icon"><Fuel size={19} /></div><div className="eyebrow">DETALHE DO REGISTRO</div><h2>{fueling.code}</h2>
      <span className={`status-pill ${fueling.status === "confirmed" ? "confirmed" : "cancelled"}`}><i />{fueling.status === "confirmed" ? "Confirmado" : "Cancelado"}</span>
      <div className="detail-grid">
        <div><small>VEÍCULO</small><strong>{fueling.plate} · {fueling.model}</strong></div>
        <div><small>DATA E HORÁRIO</small><strong>{dateLabel(fueling.date)} · {fueling.time}</strong></div>
        <div><small>RESPONSÁVEL</small><strong>{fueling.employeeName}</strong></div>
        <div><small>REGISTRADO POR</small><strong>{fueling.actorName}</strong></div>
        <div><small>QUILOMETRAGEM</small><strong>{fmt(fueling.odometerStart, 1)} → {fmt(fueling.odometerEnd, 1)} km</strong></div>
        <div><small>DISTÂNCIA</small><strong>{fmt(fueling.distance, 1)} km</strong></div>
        <div><small>MOSTRADOR DA BOMBA</small><strong>{fmt(fueling.pumpStart, 3)} → {fmt(fueling.pumpEnd, 3)} L</strong></div>
        <div><small>LITROS ABASTECIDOS</small><strong className="efficiency">{fmt(fueling.litres, 3)} L</strong></div>
        <div><small>MEDIÇÃO</small><strong>{fueling.fullTank ? "Tanque cheio" : "Abastecimento parcial"}</strong></div>
        {fueling.notes && <div className="detail-wide"><small>OBSERVAÇÕES</small><strong>{fueling.notes}</strong></div>}
        {fueling.pumpResetReason && <div className="detail-wide"><small>REINICIALIZAÇÃO DA BOMBA</small><strong>{fueling.pumpResetReason}</strong></div>}
        {fueling.cancellationReason && <div className="detail-wide"><small>JUSTIFICATIVA DO CANCELAMENTO</small><strong>{fueling.cancellationReason}</strong></div>}
      </div>
      <div className="modal-actions"><button className="button secondary" onClick={() => window.print()}><Printer size={15} /> Imprimir</button><button className="button primary" onClick={onClose}>Fechar</button></div>
  </div></div>;
}

function CancelModal({ fueling, responsible, onClose, onConfirm }: {
  fueling: Fueling; responsible: Employee | undefined; onClose: () => void; onConfirm: (reason: string, employeeId: number) => Promise<void>;
}) {
  const [reason, setReason] = useState("");
  const [busy, setBusy] = useState(false);
  return <div className="modal-backdrop" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}><div className="modal">
    <button className="modal-close" onClick={onClose}><X size={18} /></button><div className="modal-icon warning-icon"><CircleAlert size={20} /></div>
    <h2>Cancelar {fueling.code}?</h2><p>O registro será mantido no histórico e o volume será devolvido ao saldo do tanque. Esta ação exige justificativa.</p>
    <Field label="Responsável pela movimentação"><input value={responsible?.name ?? fixedResponsibleName} readOnly /></Field>
    {!responsible && <div className="inline-warning">O responsável {fixedResponsibleName} não foi encontrado ou está inativo.</div>}
    <Field label="Justificativa do cancelamento"><textarea rows={3} maxLength={500} placeholder="Descreva por que este registro precisa ser cancelado" value={reason} onChange={(e) => setReason(e.target.value)} /></Field>
    <div className="modal-actions"><button className="button secondary" onClick={onClose}>Voltar</button><button className="button danger" disabled={!reason.trim() || !responsible || busy} onClick={async () => { if (!responsible) return; setBusy(true); await onConfirm(reason, responsible.id); setBusy(false); }}>{busy ? "Cancelando..." : "Confirmar cancelamento"}</button></div>
  </div></div>;
}

function TankPage({ user, notify }: { user: User; notify: (kind: "success" | "error", message: string) => void }) {
  const [tank, setTank] = useState<Tank | null>(null);
  const [movements, setMovements] = useState<Movement[]>([]);
  const [threshold, setThreshold] = useState("");
  const [form, setForm] = useState({ litres: "", employeeId: "", justification: "", direction: "in" });
  const [kind, setKind] = useState<"entry" | "adjustment">("entry");
  const [loading, setLoading] = useState(true);
  const load = useCallback(async (preserveEdits = false) => {
    setLoading(true);
    try {
      const [t, employees, history] = await Promise.all([api<Tank>("/tank"), api<Employee[]>("/employees"), api<Movement[]>("/tank/movements")]);
      const responsible = findFixedResponsible(employees);
      setTank(t); setMovements(history);
      if (!preserveEdits) {
        setThreshold(String(t.lowStockThreshold));
        setForm((current) => ({ ...current, employeeId: responsible ? String(responsible.id) : "" }));
      }
      if (!responsible) notify("error", `O responsável ${fixedResponsibleName} não foi encontrado ou está inativo.`);
    } catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao carregar o estoque."); }
    finally { setLoading(false); }
  }, [notify]);
  const refreshServerData = useCallback(() => load(true), [load]);
  useServerDataChanges(refreshServerData);
  useEffect(() => { void load(); }, [load]);
  const updateForm = (key: string, value: string) => setForm((current) => ({ ...current, [key]: value }));
  const submit = async (event: FormEvent) => {
    event.preventDefault();
    try {
      await post(kind === "entry" ? "/tank/entries" : "/tank/adjustments", {
        litres: Number(form.litres), employeeId: Number(form.employeeId), justification: form.justification,
        ...(kind === "adjustment" ? { direction: form.direction } : {}),
      });
      notify("success", kind === "entry" ? "Entrada de diesel registrada." : "Ajuste de estoque registrado.");
      setForm({ litres: "", employeeId: "", justification: "", direction: "in" });
      await load();
    } catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao movimentar estoque."); }
  };
  const initial = async (event: FormEvent) => {
    event.preventDefault();
    try {
      await post("/tank/initial", { litres: Number(form.litres), employeeId: Number(form.employeeId), justification: form.justification });
      notify("success", "Saldo inicial do tanque configurado e auditado.");
      setForm({ litres: "", employeeId: "", justification: "", direction: "in" }); await load();
    } catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao configurar saldo inicial."); }
  };
  const saveThreshold = async () => {
    try { await patch("/tank/settings", { lowStockThreshold: Number(threshold) }); notify("success", "Limite do alerta de estoque atualizado."); await load(); }
    catch (error) { notify("error", error instanceof Error ? error.message : "Falha ao salvar limite."); }
  };
  if (loading && !tank) return <LoadingCard />;
  if (!tank) return <ErrorPanel message="Não foi possível carregar o estoque do tanque." />;
  const typeNames: Record<string, string> = { initial: "Saldo inicial", entry: "Entrada", fueling: "Abastecimento", adjustment: "Ajuste", cancellation: "Estorno de cancelamento" };
  const needsStaff = Boolean(form.employeeId);
  return <>
    <PageHeading eyebrow="ESTOQUE / MOVIMENTAÇÕES" title="Controle do tanque" description="Saldo em tempo real, entradas, saídas e histórico auditável." />
    <div className="tank-overview-grid">
      <Card className="tank-hero"><div className="tank-hero-top"><div><span className="eyebrow">SALDO DISPONÍVEL</span><div className="tank-big-number">{fmt(tank.balance, 1)} <small>L</small></div></div><div className={`tank-large-icon ${tank.low ? "low" : ""}`}><Fuel size={24} /></div></div>
        <div className="progress-track large"><div className={`progress-fill ${tank.low ? "warning" : ""}`} style={{ width: `${Math.min(tank.occupancy, 100)}%` }} /><i style={{ left: `${tank.lowStockThreshold / tank.capacity * 100}%` }} /></div>
        <div className="tank-hero-bottom"><span><b>{fmt(tank.occupancy, 1)}%</b> de ocupação</span><span>Capacidade: <b>{fmt(tank.capacity)} L</b></span></div>
        <div className={`stock-callout ${tank.low ? "low" : ""}`}><span className="stock-dot" />{tank.low ? `Atenção: saldo atingiu o limite de ${fmt(tank.lowStockThreshold)} L.` : `Nível normal · alerta configurado em ${fmt(tank.lowStockThreshold)} L.`}</div>
      </Card>
      {user.role === "admin" && <Card className="threshold-card"><div className="threshold-icon"><Bell size={18} /></div><div><h3>Alerta de estoque baixo</h3><p>Defina o limite para alertar quando o tanque atingir o nível mínimo.</p></div><div className="threshold-input"><input type="number" min="0" max={tank.capacity} value={threshold} onChange={(e) => setThreshold(e.target.value)} /><span>L</span><button className="button secondary small-button" onClick={saveThreshold}>Salvar</button></div><small className="threshold-caption">PADRÃO RECOMENDADO · 20% DA CAPACIDADE (1.000 L)</small></Card>}
      {user.role === "admin" && !tank.initialized && <Card className="tank-form-card initial-stock-card"><SectionTitle number="!" title="Configuração inicial do tanque" description="Cadastre o saldo físico atual. Esta configuração será registrada em auditoria." />
        {!needsStaff ? <EmptyState title="Responsável indisponível" text={`Não foi encontrado um cadastro ativo para ${fixedResponsibleName}.`} /> :
          <form onSubmit={initial}><div className="form-grid"><Field label="Saldo atual (litros)"><input type="number" min="0" max={tank.capacity} step="0.001" required value={form.litres} onChange={(e) => updateForm("litres", e.target.value)} placeholder="Volume verificado fisicamente" /></Field>
            <Field label="Responsável pela configuração"><input value={fixedResponsibleName} readOnly /></Field>
            <Field label="Justificativa"><input required maxLength={500} value={form.justification} onChange={(e) => updateForm("justification", e.target.value)} placeholder="Ex.: saldo físico na implantação" /></Field></div><button className="button primary" disabled={!form.litres || !form.employeeId || !form.justification}><Check size={16} /> Registrar saldo inicial</button></form>}
      </Card>}
      {user.role === "admin" && tank.initialized && <Card className="tank-form-card"><div className="movement-tabs"><button className={kind === "entry" ? "selected" : ""} onClick={() => setKind("entry")}><ArrowDownToLine size={15} /> Entrada de diesel</button><button className={kind === "adjustment" ? "selected" : ""} onClick={() => setKind("adjustment")}><ArrowLeftRight size={15} /> Ajuste de estoque</button></div>
        <SectionTitle number={kind === "entry" ? "＋" : "↕"} title={kind === "entry" ? "Registrar entrada" : "Registrar ajuste"} description={kind === "entry" ? "Compra ou recebimento de diesel" : "Ajuste autorizado do saldo físico"} />
        {!needsStaff ? <EmptyState title="Responsável indisponível" text={`Não foi encontrado um cadastro ativo para ${fixedResponsibleName}.`} /> :
          <form onSubmit={submit}><div className="form-grid two">
            {kind === "adjustment" && <Field label="Tipo de ajuste"><select value={form.direction} onChange={(e) => updateForm("direction", e.target.value)}><option value="in">Entrada (somar ao saldo)</option><option value="out">Saída (subtrair do saldo)</option></select></Field>}
            <Field label="Volume (litros)"><input type="number" min="0.001" step="0.001" required value={form.litres} onChange={(e) => updateForm("litres", e.target.value)} placeholder="Informe o volume" /></Field>
            <Field label="Responsável"><input value={fixedResponsibleName} readOnly /></Field>
            <Field label="Justificativa"><input required maxLength={500} value={form.justification} onChange={(e) => updateForm("justification", e.target.value)} placeholder="Motivo da movimentação" /></Field>
          </div><div className="movement-submit-row"><div>Saldo após movimentação <strong>{fmt(tank.balance + (Number(form.litres) || 0) * (kind === "entry" || form.direction === "in" ? 1 : -1), 1)} L</strong></div><button className="button primary" disabled={!form.litres || !form.employeeId || !form.justification}>Registrar movimentação</button></div></form>}
      </Card>}
    </div>
    <Card className="table-card movements-table"><div className="card-heading table-heading"><div><h3>Histórico de movimentações</h3><p>Entradas, abastecimentos, ajustes e estornos · {movements.length} registros recentes</p></div></div>
      <div className="table-wrap"><table><thead><tr><th>DATA / HORA</th><th>MOVIMENTAÇÃO</th><th>RESPONSÁVEL</th><th>OPERADOR</th><th>VOLUME</th><th>SALDO ANTERIOR</th><th>SALDO APÓS</th><th>JUSTIFICATIVA</th></tr></thead><tbody>
        {movements.map((m) => <tr key={m.id}><td>{new Date(m.occurredAt).toLocaleDateString("pt-BR")}<small className="cell-sub">{new Date(m.occurredAt).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })}</small></td>
          <td><span className={`movement-type ${m.type}`}><i />{typeNames[m.type] || m.type}</span>{m.fuelingCode && <small className="cell-sub">{m.fuelingCode}</small>}</td>
          <td>{m.employeeName}</td><td>{m.actorName}</td><td><strong className={m.type === "fueling" ? "negative-volume" : "positive-volume"}>{m.type === "fueling" ? "−" : "+"}{fmt(m.litres, 1)} L</strong></td>
          <td>{fmt(m.balanceBefore, 1)} L</td><td><strong>{fmt(m.balanceAfter, 1)} L</strong></td><td className="reason-cell">{m.justification || "—"}</td></tr>)}
        {!movements.length && <tr><td colSpan={8}><EmptyState title="Nenhuma movimentação" text="O histórico será preenchido automaticamente com entradas e abastecimentos." /></td></tr>}
      </tbody></table></div></Card>
  </>;
}

function ReportsPage() {
  const [filters, setFilters] = useState({ from: monthStart(), to: today() });
  const [data, setData] = useState<Consumption | null>(null);
  const [error, setError] = useState("");
  const query = useMemo(() => {
    const from = new Date(`${filters.from}T00:00:00`);
    const to = new Date(`${filters.to}T00:00:00`);
    const days = Math.max(1, Math.floor((to.getTime() - from.getTime()) / 86400000) + 1);
    const previousTo = new Date(from);
    previousTo.setDate(previousTo.getDate() - 1);
    const previousFrom = new Date(from);
    previousFrom.setDate(previousFrom.getDate() - days);
    return new URLSearchParams({
      ...filters,
      previousFrom: dateString(previousFrom),
      previousTo: dateString(previousTo),
    }).toString();
  }, [filters]);
  const load = useCallback(() => api<Consumption>(`/reports/consumption?${query}`).then(setData).catch((e) => setError(e.message)), [query]);
  useServerDataChanges(load);
  useEffect(() => { void load(); }, [load]);
  return <>
    <PageHeading eyebrow="ANÁLISE / EFICIÊNCIA" title="Consumo da frota" description="Médias km/l calculadas somente entre abastecimentos consecutivos de tanque cheio." />
    <Card className="report-filter"><div className="report-filter-copy"><div className="report-filter-icon"><ChartNoAxesCombined size={18} /></div><div><strong>Período de análise</strong><small>Os litros mensais consideram todos os abastecimentos confirmados.</small></div></div>
      <div className="report-date-fields"><Field label="De"><input type="date" value={filters.from} onChange={(e) => setFilters({ ...filters, from: e.target.value })} /></Field><span>—</span><Field label="Até"><input type="date" value={filters.to} onChange={(e) => setFilters({ ...filters, to: e.target.value })} /></Field></div></Card>
    {error && <ErrorPanel message={error} />}
    {!data ? <LoadingCard /> : <>
      <div className="report-note"><Gauge size={17} /><span><strong>Métrica confiável:</strong> km/l é exibido apenas em intervalos entre dois abastecimentos marcados como tanque cheio. Abastecimentos parciais não geram uma média enganosa.</span></div>
      <div className="report-summary-grid"><MetricCard title="Intervalos de tanque cheio" value={fmt(data.intervals.length)} icon={Gauge} tone="green" caption="Medições completas no período" /><MetricCard title="Veículos com medição" value={fmt(new Set(data.intervals.map((r) => r.plate)).size)} icon={Truck} tone="blue" caption="Com par de tanques cheios" /><MetricCard title="Veículos abastecidos" value={fmt(new Set(data.monthly.map((r) => r.plate)).size)} icon={Fuel} tone="violet" caption="No período selecionado" /></div>
      <Card className="chart-card monthly-chart-card"><div className="card-heading"><div><h3>Comparativo de consumo por veículo</h3><p>Período selecionado × período imediatamente anterior, com a mesma duração</p></div><div className="comparison-legend"><span><i /> Anterior</span><span><i /> Selecionado</span></div></div>
        {data.comparison.length ? <ResponsiveContainer width="100%" height={260}><BarChart data={data.comparison.slice(0, 14)} margin={{ top: 12, right: 15, left: -12, bottom: 0 }}><CartesianGrid vertical={false} stroke={chartGrid} /><XAxis dataKey="plate" axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 11 }} /><YAxis axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 12 }} /><Tooltip formatter={(value, name) => [`${fmt(Number(value), 1)} L`, name]} contentStyle={chartTooltip} /><Bar dataKey="previousLitres" name="Período anterior" fill="#c6c9cd" radius={[4, 4, 0, 0]} maxBarSize={24} /><Bar dataKey="currentLitres" name="Período selecionado" fill="#555b62" radius={[4, 4, 0, 0]} maxBarSize={24} /></BarChart></ResponsiveContainer> : <EmptyState title="Sem consumo por veículo" text="O comparativo será formado conforme os abastecimentos forem registrados." />}</Card>
      <Card className="chart-card monthly-chart-card"><div className="card-heading"><div><h3>Litros abastecidos por mês</h3><p>Consumo mensal por veículo</p></div></div>
        {data.monthly.length ? <ResponsiveContainer width="100%" height={260}><BarChart data={data.monthly.slice(0, 18)} margin={{ top: 12, right: 15, left: -12, bottom: 0 }}><CartesianGrid vertical={false} stroke={chartGrid} /><XAxis dataKey="label" axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 11 }} /><YAxis axisLine={false} tickLine={false} tick={{ fill: chartLabel, fontSize: 12 }} /><Tooltip formatter={(value) => [`${fmt(Number(value), 1)} L`, "Litros"]} contentStyle={chartTooltip} /><Bar dataKey="litres" fill="#555b62" radius={[5, 5, 0, 0]} maxBarSize={32} /></BarChart></ResponsiveContainer> : <EmptyState title="Sem dados para o período" text="Abastecimentos aparecerão após serem registrados." />}</Card>
      <Card className="table-card"><div className="card-heading table-heading"><div><h3>Consumo entre tanques cheios</h3><p>Distância, volume consumido e média real por intervalo</p></div></div><div className="table-wrap"><table><thead><tr><th>VEÍCULO</th><th>DATA DO TANQUE CHEIO</th><th>DISTÂNCIA</th><th>LITROS NO INTERVALO</th><th>MÉDIA KM/L</th></tr></thead><tbody>
        {data.intervals.map((row, i) => <tr key={`${row.plate}-${row.date}-${i}`}><td><strong>{row.plate}</strong><small className="cell-sub">{row.model}</small></td><td>{dateLabel(row.date)}</td><td>{fmt(row.distance, 1)} km</td><td>{fmt(row.litres, 1)} L</td><td><strong className="efficiency">{row.kmPerLitre === null ? "—" : `${fmt(row.kmPerLitre, 2)} km/l`}</strong></td></tr>)}
        {!data.intervals.length && <tr><td colSpan={5}><EmptyState title="Ainda não há intervalos completos" text="Marque como tanque cheio em dois abastecimentos consecutivos do mesmo veículo para obter o km/l." /></td></tr>}
      </tbody></table></div></Card>
    </>}
  </>;
}

function ConfigurationPage({ theme, onThemeChange, isAdmin, notify, onReset }: {
  theme: "light" | "dark";
  onThemeChange: (theme: "light" | "dark") => void;
  isAdmin: boolean;
  notify: (kind: "success" | "error", message: string) => void;
  onReset: () => void;
}) {
  const [resetting, setResetting] = useState(false);
  const resetAllData = async () => {
    if (resetting || !window.confirm("Isso apagará permanentemente todos os abastecimentos, estoque, cadastros, usuários e auditoria. O aplicativo voltará à configuração inicial e será necessário criar um novo administrador. Esta ação não pode ser desfeita. Deseja continuar?")) return;
    setResetting(true);
    try {
      await post("/reset", {});
      onReset();
    } catch (error) {
      setResetting(false);
      notify("error", error instanceof Error ? error.message : "Falha ao zerar os dados.");
    }
  };
  return <>
    <PageHeading eyebrow="PREFERÊNCIAS DO APLICATIVO" title="Configuração" />
    <div className="configuration-grid">
      <Card className="configuration-card">
        <div className="card-heading"><div><h3>Aparência</h3></div></div>
        <div className="theme-control" role="group" aria-label="Tema do aplicativo">
          <div className="theme-options">
            <button className={`theme-choice ${theme === "light" ? "selected" : ""}`} type="button" aria-pressed={theme === "light"} onClick={() => onThemeChange("light")}>
              <Sun size={16} /><span>Claro</span>
            </button>
            <button className={`theme-choice ${theme === "dark" ? "selected" : ""}`} type="button" aria-pressed={theme === "dark"} onClick={() => onThemeChange("dark")}>
              <Moon size={16} /><span>Escuro</span>
            </button>
          </div>
        </div>
      </Card>
      {isAdmin && <details className="card configuration-card reset-card">
        <summary><RotateCcw size={16} /><span>Reset</span><ChevronDown size={16} className="reset-chevron" /></summary>
        <div className="reset-panel">
          <p>Apaga os dados operacionais, usuários e auditoria. Esta ação não pode ser desfeita.</p>
          <button className="button danger" disabled={resetting} onClick={() => void resetAllData()}>{resetting ? "Apagando..." : "Reset"}</button>
        </div>
      </details>}
    </div>
  </>;
}

function AuditPage() {
  const [items, setItems] = useState<{ id: number; action: string; entity: string; entityId: string; oldValue: unknown; newValue: unknown; justification: string | null; occurredAt: string; actorName: string }[]>([]);
  const [error, setError] = useState("");
  const load = useCallback(() => api<typeof items>("/audit").then(setItems).catch((e) => setError(e.message)), []);
  useServerDataChanges(load);
  useEffect(() => { void load(); }, [load]);
  const actionName: Record<string, string> = { setup: "Configuração inicial", create: "Criação", update: "Alteração", cancel: "Cancelamento", initial_balance: "Saldo inicial", tank_entry: "Entrada de diesel", tank_adjustment: "Ajuste de estoque", update_setting: "Configuração alterada" };
  return <>
    <PageHeading eyebrow="SEGURANÇA / RASTREABILIDADE" title="Trilha de auditoria" description="Ações administrativas com usuário, data, valores e justificativa." />
    <div className="audit-info"><ShieldCheck size={18} /><span>Os registros confirmados não são apagados. Alterações relevantes são vinculadas ao usuário autenticado.</span></div>
    {error && <ErrorPanel message={error} />}
    <Card className="table-card"><div className="table-wrap"><table><thead><tr><th>DATA / HORA</th><th>USUÁRIO</th><th>AÇÃO</th><th>REGISTRO</th><th>VALOR ANTERIOR</th><th>VALOR NOVO</th><th>JUSTIFICATIVA</th></tr></thead><tbody>
      {items.map((item) => <tr key={item.id}><td>{new Date(item.occurredAt).toLocaleDateString("pt-BR")}<small className="cell-sub">{new Date(item.occurredAt).toLocaleTimeString("pt-BR")}</small></td><td><strong>{item.actorName}</strong></td><td><span className="audit-action">{actionName[item.action] || item.action}</span></td><td>{item.entity} #{item.entityId}</td><td className="json-cell">{item.oldValue == null ? "—" : JSON.stringify(item.oldValue)}</td><td className="json-cell">{item.newValue == null ? "—" : JSON.stringify(item.newValue)}</td><td>{item.justification || "—"}</td></tr>)}
      {!items.length && !error && <tr><td colSpan={7}><EmptyState title="Nenhuma ação registrada" text="As ações administrativas aparecerão nesta trilha." /></td></tr>}
    </tbody></table></div></Card>
  </>;
}

function EmptyState({ title, text }: { title: string; text: string }) {
  return <div className="empty-state"><div><ClipboardList size={20} /></div><strong>{title}</strong><span>{text}</span></div>;
}

function ErrorPanel({ message }: { message: string }) {
  return <div className="error-panel"><CircleAlert size={18} /><span>{message}</span></div>;
}

export default App;
