import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUpRight,
  AudioLines,
  BarChart3,
  BookOpen,
  CalendarDays,
  Camera,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  CircleHelp,
  ClipboardList,
  Download,
  FileSpreadsheet,
  Filter,
  Heart,
  Home,
  Languages,
  LayoutDashboard,
  LogOut,
  Mic,
  MoreHorizontal,
  Plus,
  Search,
  Send,
  Settings,
  ShieldCheck,
  Sparkles,
  Stethoscope,
  TrendingUp,
  Users,
  Volume2,
  X,
} from "lucide-react";
import {
  Area,
  AreaChart,
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import {
  getActivity,
  getPeople,
  getSession,
  getTasks,
  getVisits,
  logActivity,
  login,
  logout,
  savePeople,
  saveTasks,
  saveVisits,
  type Person,
  type Task,
  type Visit,
} from "./store";
import { parseNarration } from "./parseNarration";
type Page =
  | "Overview"
  | "My Assistant"
  | "My Work"
  | "Assignments"
  | "Household Visits"
  | "Beneficiaries"
  | "Digital Registers"
  | "Reports & Analytics"
  | "Learning Centre"
  | "Activity History"
  | "Settings";
const nav: { name: Page; icon: any; href: string }[] = [
  { name: "Overview", icon: LayoutDashboard, href: "/dashboard" },
  { name: "My Assistant", icon: AudioLines, href: "/dashboard/assistant" },
  { name: "My Work", icon: ClipboardList, href: "/dashboard/my-work" },
  { name: "Assignments", icon: CalendarDays, href: "/dashboard/assignments" },
  { name: "Household Visits", icon: Heart, href: "/dashboard/visits" },
  { name: "Beneficiaries", icon: Users, href: "/dashboard/beneficiaries" },
  {
    name: "Digital Registers",
    icon: FileSpreadsheet,
    href: "/dashboard/registers",
  },
  { name: "Reports & Analytics", icon: BarChart3, href: "/dashboard/reports" },
  { name: "Learning Centre", icon: BookOpen, href: "/dashboard/learning" },
  { name: "Activity History", icon: TrendingUp, href: "/dashboard/history" },
];
const dateLabel = new Date().toLocaleDateString("en-IN", {
  weekday: "short",
  day: "numeric",
  month: "short",
});
const languages = [
  "English",
  "Hindi",
  "Telugu",
  "Tamil",
  "Punjabi",
  "Bengali",
  "Marathi",
];
function Orb({
  state = "idle",
  size = "lg",
  onClick,
}: {
  state?: string;
  size?: string;
  onClick?: () => void;
}) {
  return (
    <button
      onClick={onClick}
      className={`orb orb-${state} orb-${size}`}
      aria-label="SwarRegister voice assistant"
    >
      <span className="orb-halo" />
      <span className="orb-ring orb-ring-1" />
      <span className="orb-ring orb-ring-2" />
      <span className="orb-core">
        <span className="orb-flare" />
        <AudioLines size={size === "lg" ? 27 : 19} strokeWidth={1.55} />
      </span>
    </button>
  );
}
function App() {
  const [path, setPath] = useState(location.pathname);
  const [session, setSession] = useState(getSession());
  const [people, setPeopleState] = useState(getPeople());
  const [visits, setVisitsState] = useState(getVisits());
  const [tasks, setTasksState] = useState(getTasks());
  const [activities, setActivities] = useState(getActivity());
  const [search, setSearch] = useState("");
  const [language, setLanguage] = useState("English");
  const [langOpen, setLangOpen] = useState(false);
  const [notification, setNotification] = useState("");
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const navigate = (p: string) => {
    history.pushState({}, "", p);
    setPath(p);
    setSidebarOpen(false);
  };
  useEffect(() => {
    const fn = () => setPath(location.pathname);
    addEventListener("popstate", fn);
    return () => removeEventListener("popstate", fn);
  }, []);
  useEffect(() => {
    const t = setTimeout(() => setNotification(""), 3500);
    return () => clearTimeout(t);
  }, [notification]);
  const refreshActivity = () => setActivities(getActivity());
  const addVisit = (v: Visit) => {
    const next = [v, ...getVisits()];
    saveVisits(next);
    setVisitsState(next);
    logActivity(`Visit recorded for ${v.person}`, "✓");
    refreshActivity();
  };
  const patchTasks = (next: Task[]) => {
    saveTasks(next);
    setTasksState(next);
  };
  const exportRows = (kind = "all") => {
    const today = new Date().toISOString().slice(0, 10);
    const month = today.slice(0, 7);
    const rows = visits
      .filter((v) =>
        kind === "all" || kind === "All records"
          ? true
          : kind === "Today"
            ? v.date === today
            : kind === "This month"
              ? v.date.startsWith(month)
              : v.category.toLowerCase().includes(kind.toLowerCase()),
      )
      .map((v) => ({
        "Beneficiary ID": people.find((p) => p.name === v.person)?.id || "New",
        "Beneficiary Name": v.person,
        "Household ID": v.household,
        Category: v.category,
        "Visit Date": v.date,
        Observations: v.observation,
        Intervention: v.intervention,
        Quantity: v.quantity,
        "Immunisation Status": "",
        "Follow-up Date": v.followup,
        Notes: v.notes,
      }));
    return rows;
  };
  const exportExcel = async (kind = "all") => {
    const rows = exportRows(kind);
    const { default: ExcelJS } = await import("exceljs");
    const wb = new ExcelJS.Workbook();
    wb.creator = "SwarRegister";
    wb.created = new Date();
    const ws = wb.addWorksheet(
      kind === "This month" ? "Monthly Register" : "Visit Register",
      {
        views: [{ state: "frozen", ySplit: 1 }],
      },
    );
    const headers = [
      "Beneficiary ID",
      "Beneficiary Name",
      "Household ID",
      "Category",
      "Visit Date",
      "Observations",
      "Intervention",
      "Quantity",
      "Immunisation Status",
      "Follow-up Date",
      "Notes",
    ];
    ws.addRow(headers);
    rows.forEach((r: any) => ws.addRow(headers.map((h) => r[h] ?? "")));
    ws.columns = [
      { width: 16 },
      { width: 24 },
      { width: 16 },
      { width: 20 },
      { width: 15 },
      { width: 42 },
      { width: 26 },
      { width: 12 },
      { width: 25 },
      { width: 16 },
      { width: 40 },
    ];
    const h = ws.getRow(1);
    h.font = { bold: true, color: { argb: "FFFFFFFF" } };
    h.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF4669D5" },
    };
    const bytes = await wb.xlsx.writeBuffer();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(
      new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }),
    );
    a.download = `SwarRegister-${kind === "This month" ? "monthly" : kind === "all" ? "all-records" : kind.toLowerCase().replaceAll(" ", "-")}-${new Date().toISOString().slice(0, 10)}.xlsx`;
    a.click();
    URL.revokeObjectURL(a.href);
    logActivity(
      `${kind === "This month" ? "Monthly" : kind === "all" ? "All-records" : kind} Excel register downloaded`,
      "↓",
    );
    refreshActivity();
    setNotification("Your Excel register is ready to download.");
  };
  const exportCSV = (kind = "all") => {
    const rows = exportRows(kind);
    const keys = [
      "Beneficiary ID",
      "Beneficiary Name",
      "Household ID",
      "Category",
      "Visit Date",
      "Observations",
      "Intervention",
      "Quantity",
      "Immunisation Status",
      "Follow-up Date",
      "Notes",
    ];
    const esc = (x: any) => `"${String(x ?? "").replaceAll('"', '""')}"`;
    const csv = [
      keys.map(esc).join(","),
      ...rows.map((r: any) => keys.map((k) => esc(r[k])).join(",")),
    ].join("\r\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(
      new Blob([csv], { type: "text/csv;charset=utf-8" }),
    );
    a.download = `SwarRegister-${kind.toLowerCase().replaceAll(" ", "-")}-register.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
    logActivity("CSV register downloaded", "↓");
    refreshActivity();
    setNotification("Your CSV register is ready.");
  };
  const goDemo = () => {
    setSession(login());
    navigate("/dashboard");
    setNotification("Welcome to the live demo, Priya.");
  };
  const loginUser = () => {
    setSession(login());
    navigate("/dashboard");
  };
  const route =
    path === "/"
      ? "Landing"
      : path === "/login"
        ? "Login"
        : path === "/signup"
          ? "Signup"
          : path === "/how-it-works"
            ? "How it works"
            : path === "/privacy"
              ? "Privacy"
              : path.includes("/assistant")
                ? "My Assistant"
                : path.includes("/my-work")
                  ? "My Work"
                  : path.includes("/assignments")
                    ? "Assignments"
                    : path.includes("/visits")
                      ? "Household Visits"
                      : path.includes("/beneficiaries")
                        ? "Beneficiaries"
                        : path.includes("/registers")
                          ? "Digital Registers"
                          : path.includes("/reports")
                            ? "Reports & Analytics"
                            : path.includes("/learning")
                              ? "Learning Centre"
                              : path.includes("/history")
                                ? "Activity History"
                                : path.includes("/settings")
                                  ? "Settings"
                                  : "Overview";
  const protectedPage = nav.some((n) => n.name === route);
  useEffect(() => {
    if (protectedPage && !session) {
      navigate("/login");
    }
  }, [protectedPage, session]);
  const common = {
    navigate,
    session,
    recordActivity: (what: string, icon = "•") => {
      logActivity(what, icon);
      refreshActivity();
    },
    people,
    setPeople: (p: Person[]) => {
      savePeople(p);
      setPeopleState(p);
    },
    visits,
    setVisits: (v: Visit[]) => {
      saveVisits(v);
      setVisitsState(v);
    },
    addVisit,
    tasks,
    patchTasks,
    activities,
    exportExcel,
    exportCSV,
    language,
    setLanguage,
    notify: setNotification,
    search,
  };
  if (route === "Landing")
    return <Landing goDemo={goDemo} navigate={navigate} />;
  if (route === "Login" || route === "Signup")
    return <Auth page={route} loginUser={loginUser} navigate={navigate} />;
  if (route === "How it works" || route === "Privacy")
    return <PublicPage page={route} navigate={navigate} goDemo={goDemo} />;
  if (!session) return null;
  return (
    <div className="app-shell">
      <aside className={`sidebar ${sidebarOpen ? "sidebar-open" : ""}`}>
        <div className="brand" onClick={() => navigate("/dashboard")}>
          <div className="brand-mark">
            <AudioLines size={19} />
          </div>
          <span>
            Swar<span className="brand-light">Register</span>
          </span>
        </div>
        <div className="sidebar-eyebrow">YOUR WORKSPACE</div>
        <nav>
          {nav.map(({ name, icon: Icon, href }) => (
            <button
              key={name}
              onClick={() => navigate(href)}
              className={`nav-link ${route === name ? "nav-active" : ""}`}
            >
              <Icon size={18} strokeWidth={1.75} />
              <span>{name}</span>
              {name === "My Assistant" && <i className="nav-dot" />}
            </button>
          ))}
        </nav>
        <div className="sidebar-bottom">
          <button
            className={`nav-link ${route === "Settings" ? "nav-active" : ""}`}
            onClick={() => navigate("/dashboard/settings")}
          >
            <Settings size={18} />
            <span>Settings</span>
          </button>
          <button
            className="profile-mini"
            onClick={() => navigate("/dashboard/settings")}
          >
            <span className="avatar">P</span>
            <span className="profile-info">
              <b>Priya Sharma</b>
              <small>ASHA Worker · Rampur</small>
            </span>
            <MoreHorizontal size={18} />
          </button>
        </div>
        <div className="sidebar-note">
          <ShieldCheck size={15} />
          <span>Your field notes stay on this device</span>
        </div>
      </aside>
      {sidebarOpen && (
        <div className="scrim" onClick={() => setSidebarOpen(false)} />
      )}
      <main className="main-area">
        <header className="topbar">
          <button
            className="mobile-menu"
            onClick={() => setSidebarOpen(!sidebarOpen)}
          >
            <MoreHorizontal size={21} />
          </button>
          <div className="crumb">
            <span>Workspace</span>
            <ChevronRight size={14} />
            <b>{route}</b>
          </div>
          <div className="top-actions">
            <span className="date-chip">
              <CalendarDays size={15} />
              {dateLabel}
            </span>
            <div className="language-wrap">
              <button
                className="top-icon language-btn"
                onClick={() => setLangOpen(!langOpen)}
              >
                <Languages size={17} />
                <span>{language}</span>
                <ChevronDown size={13} />
              </button>
              {langOpen && (
                <div className="language-menu">
                  {languages.map((l) => (
                    <button
                      key={l}
                      className={l === language ? "selected" : ""}
                      onClick={() => {
                        setLanguage(l);
                        setLangOpen(false);
                      }}
                    >
                      {l}
                      {l === language && <Check size={14} />}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <button
              className="top-icon notification-btn"
              onClick={() => setNotification("You’re all caught up.")}
            >
              <span className="bell">♧</span>
              <i />
            </button>
            <button
              className="avatar top-avatar"
              onClick={() => navigate("/dashboard/settings")}
            >
              P
            </button>
          </div>
        </header>
        <div className="page-content">
          {route === "Overview" && (
            <Dashboard {...common} tasks={tasks} visits={visits} />
          )}
          {route === "My Assistant" && (
            <Assistant
              {...common}
              addVisit={addVisit}
              exportExcel={exportExcel}
            />
          )}
          {route === "My Work" && <TasksPage {...common} onlyOpen />}
          {route === "Assignments" && <TasksPage {...common} />}
          {route === "Household Visits" && <VisitsPage {...common} />}
          {route === "Beneficiaries" && <Beneficiaries {...common} />}
          {route === "Digital Registers" && (
            <Registers
              {...common}
              exportExcel={exportExcel}
              exportCSV={exportCSV}
            />
          )}
          {route === "Reports & Analytics" && <Reports {...common} />}
          {route === "Learning Centre" && <Learning {...common} />}
          {route === "Activity History" && <History {...common} />}
          {route === "Settings" && (
            <SettingsPage
              {...common}
              signOut={() => {
                logout();
                setSession(null);
                navigate("/login");
              }}
            />
          )}
        </div>
      </main>
      {notification && (
        <div className="toast">
          <CheckCircle2 size={17} />
          {notification}
          <button onClick={() => setNotification("")}>
            <X size={14} />
          </button>
        </div>
      )}
    </div>
  );
}
function Landing({ goDemo, navigate }: any) {
  const [heard, setHeard] = useState(false);
  return (
    <div className="landing">
      <header className="landing-nav">
        <div className="brand">
          <div className="brand-mark">
            <AudioLines size={19} />
          </div>
          <span>
            Swar<span className="brand-light">Register</span>
          </span>
        </div>
        <nav>
          <button onClick={() => navigate("/how-it-works")}>
            How it works
          </button>
          <a href="#experience">The experience</a>
          <a href="#privacy">Privacy</a>
        </nav>
        <div className="landing-actions">
          <button className="text-btn" onClick={() => navigate("/login")}>
            Log in
          </button>
          <button className="btn btn-dark" onClick={goDemo}>
            Explore live demo <ArrowRight size={16} />
          </button>
        </div>
      </header>
      <section className="hero">
        <div className="hero-copy">
          <span className="eyebrow">
            <span className="live-dot" /> VOICE-FIRST COMMUNITY HEALTHCARE
          </span>
          <h1>
            Your voice can do
            <br />
            more than you <span className="serif-accent">think.</span>
          </h1>
          <p>
            From household visits to complete healthcare registers, SwarRegister
            turns everyday conversations into organised fieldwork.
          </p>
          <div className="hero-buttons">
            <button className="btn btn-primary" onClick={goDemo}>
              Explore SwarRegister <ArrowRight size={16} />
            </button>
            <button
              className="btn btn-outline"
              onClick={() => navigate("/how-it-works")}
            >
              See how it works <ArrowUpRight size={15} />
            </button>
          </div>
          <div className="hero-trust">
            <div className="trust-faces">
              <span>P</span>
              <span>S</span>
              <span>A</span>
              <span>+</span>
            </div>
            <span>Made for the people who care for us.</span>
          </div>
        </div>
        <div className="hero-visual">
          <div className="hero-orb-wrap">
            <div className="hero-arc hero-arc-a" />
            <div className="hero-arc hero-arc-b" />
            <div className="orbit orbit-a" />
            <div className="orbit orbit-b" />
            <Orb size="lg" onClick={() => setHeard(!heard)} />
            <span className="hero-spark spark-a">✳</span>
            <span className="hero-spark spark-b">✦</span>
          </div>
          <div className="voice-card">
            <div className="voice-card-top">
              <span className="mini-signal">
                <AudioLines size={14} />
              </span>
              <span>FIELD NOTE · TODAY</span>
              <span className="recording-pill">
                <i /> {heard ? "READY" : "LIVE DEMO"}
              </span>
            </div>
            <p>
              “Visited Sunita. Six months pregnant. Thirty iron tablets given.
              Next checkup on December twelve.”
            </p>
            <div className="voice-card-bottom">
              <span>
                <span className="wispr-mark">w</span> Dictated with Wispr Flow
              </span>
              <span className="voice-duration">0:08</span>
            </div>
            <div className="voice-card-rule" />
            <div className="voice-parsed">
              <span className="parsed-label">
                SwarRegister organised this into
              </span>
              <div className="parsed-row">
                <span className="parsed-icon">✓</span>
                <b>Sunita Devi</b>
                <span>Maternal visit</span>
              </div>
              <div className="parsed-row">
                <span className="parsed-icon">✓</span>
                <b>30 iron tablets</b>
                <span>Intervention</span>
              </div>
              <div className="parsed-row">
                <span className="parsed-icon">✓</span>
                <b>12 Dec</b>
                <span>Follow-up</span>
              </div>
            </div>
          </div>
          <div className="hero-tag tag-left">
            <span className="tag-icon">
              <Mic size={14} />
            </span>
            <span>
              <b>Just speak</b>
              <small>In your own language</small>
            </span>
          </div>
          <div className="hero-tag tag-right">
            <span className="tag-icon tag-icon-mint">
              <FileSpreadsheet size={14} />
            </span>
            <span>
              <b>Ready to register</b>
              <small>Export when you’re ready</small>
            </span>
          </div>
        </div>
      </section>
      <div className="hero-foot">
        <span>
          <span className="blue-dot" /> A gentler way to do important work.
        </span>
        <a href="#experience">
          Scroll to explore <ArrowDown size={13} />
        </a>
        <span>01 — 04</span>
      </div>
      <section className="problem-section section-wrap" id="experience">
        <div className="section-kicker">THE WORK IS ALREADY MEANINGFUL</div>
        <div className="section-heading-row">
          <h2>
            Paperwork shouldn’t
            <br />
            come between you <em>and people.</em>
          </h2>
          <p>
            Every household visit matters. The reporting that follows should
            feel simpler, too.
          </p>
        </div>
        <div className="pain-strip">
          {[
            ["01", "The same details, again and again."],
            ["02", "Household context lost in notebooks."],
            ["03", "Hours spent preparing a single register."],
            ["04", "A follow-up that slips through the cracks."],
          ].map((x) => (
            <div className="pain-item" key={x[0]}>
              <span>{x[0]}</span>
              <p>{x[1]}</p>
              <ArrowUpRight size={14} />
            </div>
          ))}
        </div>
      </section>
      <section className="journey-section">
        <div className="journey-intro">
          <div className="section-kicker">
            SAY IT ONCE. WE’LL HELP FROM HERE.
          </div>
          <h2>
            From a conversation
            <br />
            to <em>complete records.</em>
          </h2>
          <p>
            Keep your attention on the person in front of you. We’ll help with
            what comes next.
          </p>
        </div>
        <div className="journey-steps">
          {[
            [
              "01",
              "Speak naturally",
              "Use Wispr Flow to dictate in the language that feels right.",
              "◌",
            ],
            [
              "02",
              "Review together",
              "Your notes become individual, structured records to review.",
              "✳",
            ],
            [
              "03",
              "Keep everything connected",
              "Manage visits, beneficiaries, follow-ups and assignments.",
              "⌘",
            ],
            [
              "04",
              "Export when ready",
              "Download the real records as a polished Excel register.",
              "↗",
            ],
          ].map((x, i) => (
            <div className="journey-step" key={x[0]}>
              <span className="step-num">{x[0]}</span>
              <span className="step-icon">{x[3]}</span>
              <div>
                <h3>{x[1]}</h3>
                <p>{x[2]}</p>
              </div>
              {i < 3 && <span className="step-connector" />}
            </div>
          ))}
        </div>
      </section>
      <section className="inside-section">
        <div className="inside-copy">
          <div className="section-kicker">YOUR DAY, IN ONE QUIETER PLACE</div>
          <h2>
            Less looking for things.
            <br />
            <em>More getting them done.</em>
          </h2>
          <p>
            Assignments, household notes and follow-ups live together. Your
            workspace starts with what matters today.
          </p>
          <button className="btn btn-primary" onClick={goDemo}>
            Step inside SwarRegister <ArrowRight size={15} />
          </button>
          <div className="inside-checks">
            <span>
              <Check size={14} /> Browser-based demo
            </span>
            <span>
              <Check size={14} /> No setup needed
            </span>
          </div>
        </div>
        <div className="preview-window">
          <div className="preview-top">
            <div className="preview-dots">
              <i />
              <i />
              <i />
            </div>
            <span>swarregister / workspace</span>
            <span className="preview-time">TODAY · RAMPUR</span>
          </div>
          <div className="preview-layout">
            <div className="preview-side">
              <span>◉</span>
              <i />
              <i />
              <i />
              <i />
              <i />
            </div>
            <div className="preview-main">
              <div className="preview-welcome">
                <small>MONDAY, 30 NOVEMBER</small>
                <h3>Good morning, Priya.</h3>
                <p>Let’s make today’s fieldwork simpler.</p>
              </div>
              <div className="preview-orb-row">
                <Orb size="sm" />
                <span>
                  <b>How can I help you today?</b>
                  <small>Tell me what you need, in your own words.</small>
                </span>
                <button>
                  Start speaking <AudioLines size={14} />
                </button>
              </div>
              <div className="preview-metrics">
                <div>
                  <small>VISITS TODAY</small>
                  <b>
                    03 <i>+1</i>
                  </b>
                  <span>of 6 assigned</span>
                </div>
                <div>
                  <small>FOLLOW-UPS</small>
                  <b>
                    02 <i className="amber">due</i>
                  </b>
                  <span>need your attention</span>
                </div>
                <div>
                  <small>THIS WEEK</small>
                  <b>18</b>
                  <span>visits completed</span>
                </div>
              </div>
              <div className="preview-task">
                <span className="preview-task-dot" />
                <div>
                  <b>Maternal health household visits</b>
                  <small>2 of 5 households complete</small>
                </div>
                <span className="preview-progress">
                  <i />
                </span>
              </div>
            </div>
          </div>
        </div>
      </section>
      <section className="promise-section" id="privacy">
        <div>
          <span className="promise-icon">
            <ShieldCheck size={21} />
          </span>
          <div>
            <div className="section-kicker">BUILT WITH CARE</div>
            <h2>
              Your notes belong
              <br />
              in your <em>hands.</em>
            </h2>
          </div>
        </div>
        <p>
          This demo keeps your records in your browser. Wispr Flow handles
          dictation according to your own settings. No household photos or visit
          notes are sent to an external AI service in this demo.
        </p>
        <button className="text-link" onClick={() => navigate("/privacy")}>
          Read about privacy <ArrowRight size={15} />
        </button>
      </section>
      <section className="final-cta">
        <span className="section-kicker">A LITTLE MORE ROOM TO CARE</span>
        <h2>
          Less paperwork.
          <br />
          <em>More time for people.</em>
        </h2>
        <p>Let your voice take it from here.</p>
        <button className="btn btn-white" onClick={goDemo}>
          Explore the live demo <ArrowRight size={16} />
        </button>
        <div className="cta-orb">
          <Orb size="lg" onClick={goDemo} />
        </div>
      </section>
      <footer className="landing-footer">
        <div className="brand">
          <div className="brand-mark">
            <AudioLines size={19} />
          </div>
          <span>
            Swar<span className="brand-light">Register</span>
          </span>
        </div>
        <span>VOICE FIRST. WORK SIMPLIFIED. PEOPLE CONNECTED.</span>
        <div>
          <button onClick={() => navigate("/how-it-works")}>
            How it works
          </button>
          <button onClick={() => navigate("/privacy")}>Privacy</button>
          <button onClick={() => navigate("/login")}>Log in</button>
        </div>
        <small>© 2026 SwarRegister · A hackathon demo made with care.</small>
      </footer>
    </div>
  );
}
function Auth({ page, loginUser, navigate }: any) {
  return (
    <div className="auth-page">
      <div className="auth-top">
        <button className="brand" onClick={() => navigate("/")}>
          <div className="brand-mark">
            <AudioLines size={19} />
          </div>
          <span>
            Swar<span className="brand-light">Register</span>
          </span>
        </button>
        <button className="text-btn" onClick={() => navigate("/")}>
          ← Back to home
        </button>
      </div>
      <div className="auth-card">
        <span className="eyebrow">
          <span className="live-dot" /> YOUR FIELDWORK, THOUGHTFULLY ORGANISED
        </span>
        <h1>
          {page === "Signup" ? "A simpler start to" : "Welcome back to"}
          <br />
          <em>your workspace.</em>
        </h1>
        <p>
          Explore the complete SwarRegister workspace with a fictional demo
          profile.
        </p>
        <div className="demo-profile">
          <span className="avatar avatar-large">P</span>
          <div>
            <b>Priya Sharma</b>
            <small>ASHA Worker · Rampur Community Health Centre</small>
          </div>
          <span className="demo-badge">LIVE DEMO</span>
        </div>
        <button className="btn btn-primary auth-primary" onClick={loginUser}>
          Explore the live demo <ArrowRight size={16} />
        </button>
        <div className="auth-limitation">
          <ShieldCheck size={15} />
          <p>
            Email authentication is not connected in this prototype. No password
            is requested or stored. Demo records remain in this browser.
          </p>
        </div>
        <div className="auth-privacy">
          <ShieldCheck size={14} /> Synthetic demo profile. Your data stays in
          this browser.
        </div>
      </div>
      <div className="auth-art">
        <Orb size="lg" />
        <span>YOUR VOICE. YOUR WORK. ALL ORGANISED.</span>
      </div>
    </div>
  );
}
function PublicPage({ page, navigate, goDemo }: any) {
  return (
    <div className="public-page">
      <header className="landing-nav">
        <button className="brand" onClick={() => navigate("/")}>
          <div className="brand-mark">
            <AudioLines size={19} />
          </div>
          <span>
            Swar<span className="brand-light">Register</span>
          </span>
        </button>
        <button className="btn btn-dark" onClick={goDemo}>
          Explore live demo <ArrowRight size={16} />
        </button>
      </header>
      <div className="public-content">
        <button className="back-link" onClick={() => navigate("/")}>
          <ArrowLeft size={14} /> Back home
        </button>
        <span className="eyebrow">
          <span className="live-dot" /> SWARREGISTER · {page.toUpperCase()}
        </span>
        {page === "How it works" ? (
          <>
            <h1>
              Speak naturally.
              <br />
              Stay <em>organised.</em>
            </h1>
            <p className="public-lead">
              SwarRegister brings voice dictation and the everyday parts of
              community fieldwork into one calm workspace.
            </p>
            <div className="public-step-list">
              {[
                [
                  "01",
                  "Dictate with Wispr Flow",
                  "Focus any narration field and use Wispr Flow with its configured shortcut. Your words appear in the field for you to review.",
                ],
                [
                  "02",
                  "Organise your notes",
                  "Enter a narration into the assistant or register workspace. Review suggested records before anything is saved.",
                ],
                [
                  "03",
                  "Keep fieldwork connected",
                  "Save visits, update assignments, manage follow-ups and build activity history from real demo records.",
                ],
                [
                  "04",
                  "Export a register",
                  "Download actual saved visit rows as an Excel workbook, CSV or print-ready PDF.",
                ],
              ].map((x) => (
                <div key={x[0]}>
                  <span>{x[0]}</span>
                  <section>
                    <h3>{x[1]}</h3>
                    <p>{x[2]}</p>
                  </section>
                </div>
              ))}
            </div>
            <div className="info-callout">
              <Sparkles size={17} />
              <p>
                Browser microphone support depends on your browser and device.
                Wispr Flow dictation works through ordinary text inputs; this
                app does not claim a direct Wispr Flow API integration.
              </p>
            </div>
          </>
        ) : (
          <>
            <h1>
              Privacy, in plain
              <br />
              <em>language.</em>
            </h1>
            <p className="public-lead">
              This hackathon demo uses fictional records. Here’s what the demo
              does with information you enter.
            </p>
            <div className="privacy-list">
              {[
                [
                  "Browser storage",
                  "Demo profile, records, tasks, and activity are stored in local browser storage on this device. Clearing browser data removes them.",
                ],
                [
                  "Voice dictation",
                  "Wispr Flow fills standard text inputs according to the configuration you choose in Wispr Flow. This app does not connect to an official Wispr Flow API.",
                ],
                [
                  "Microphone",
                  "Optional browser speech recognition requires your permission and may send audio to the browser provider. It is only used when you start microphone capture.",
                ],
                [
                  "Photos",
                  "Camera access requires your explicit permission. Photos are previewed and stored locally with the visit. No photo is sent to an AI service by this demo.",
                ],
                [
                  "Health guidance",
                  "Sakhi provides general educational demo content. Follow official local health protocols and your supervisor’s guidance for care decisions.",
                ],
              ].map((x) => (
                <div key={x[0]}>
                  <h3>{x[0]}</h3>
                  <p>{x[1]}</p>
                </div>
              ))}
            </div>
          </>
        )}
      </div>
      <footer className="public-footer">
        SwarRegister · A fictional, local-first hackathon demo.
      </footer>
    </div>
  );
}
function PageTitle({ eyebrow, title, sub, action }: any) {
  return (
    <div className="page-heading">
      <div>
        <div className="section-kicker">{eyebrow}</div>
        <h1>{title}</h1>
        {sub && <p>{sub}</p>}
      </div>
      {action}
    </div>
  );
}
function Dashboard({
  navigate,
  session,
  visits,
  tasks,
  people,
  exportExcel,
  notify,
}: any) {
  const completed = tasks.filter((t: Task) => t.status === "Completed").length;
  const week = Array.from({ length: 7 }, (_, i) => {
    const d = new Date(Date.now() - (6 - i) * 86400000);
    const key = d.toISOString().slice(0, 10);
    return {
      d: d.toLocaleDateString("en-IN", { weekday: "short" }),
      v: visits.filter((x: Visit) => x.date === key).length,
    };
  });
  return (
    <>
      <div className="greeting-line">
        <div>
          <div className="section-kicker">
            MONDAY · RAMPUR COMMUNITY HEALTH CENTRE
          </div>
          <h1>
            Good morning, {session.name.split(" ")[0]}
            <span className="greeting-period">.</span>
          </h1>
          <p>Let’s make today’s fieldwork simpler.</p>
        </div>
        <button
          className="btn btn-outline desktop-only"
          onClick={() => navigate("/dashboard/assignments")}
        >
          See all assignments <ArrowRight size={15} />
        </button>
      </div>
      <section className="assistant-banner">
        <div className="assistant-banner-orb">
          <Orb size="sm" onClick={() => navigate("/dashboard/assistant")} />
        </div>
        <div className="assistant-banner-copy">
          <span className="assistant-overline">
            <span className="live-dot" /> YOUR FIELDWORK COMPANION
          </span>
          <h2>What’s on your mind?</h2>
          <p>
            Ask me to organise a visit, find a follow-up or prepare a register.
          </p>
        </div>
        <button
          className="btn btn-dark"
          onClick={() => navigate("/dashboard/assistant")}
        >
          Talk to Sakhi <ArrowRight size={15} />
        </button>
        <span className="banner-watermark">◌</span>
      </section>
      <div className="content-section-head">
        <div>
          <span className="section-kicker">A GOOD PLACE TO BEGIN</span>
          <h2>Today at a glance</h2>
        </div>
        <span className="glance-date">
          {new Date().toLocaleDateString("en-IN", {
            day: "numeric",
            month: "long",
            year: "numeric",
          })}
        </span>
      </div>
      <div className="glance-grid">
        <div className="glance-card">
          <div className="glance-top">
            <span>FIELD VISITS</span>
            <span className="glance-symbol">
              <Heart size={15} />
            </span>
          </div>
          <strong>
            {visits.length + 1}
            <small>/ 8</small>
          </strong>
          <div className="glance-bottom">
            <div className="progress-line">
              <i
                style={{
                  width: `${Math.min(85, ((visits.length + 1) / 8) * 100)}%`,
                }}
              />
            </div>
            <span>one step at a time</span>
          </div>
        </div>
        <div className="glance-card">
          <div className="glance-top">
            <span>FOLLOW-UPS DUE</span>
            <span className="glance-symbol symbol-lilac">
              <CalendarDays size={15} />
            </span>
          </div>
          <strong>3</strong>
          <button
            className="glance-link"
            onClick={() => navigate("/dashboard/beneficiaries")}
          >
            A little care goes a long way <ArrowRight size={12} />
          </button>
        </div>
        <div className="glance-card">
          <div className="glance-top">
            <span>TASKS COMPLETE</span>
            <span className="glance-symbol symbol-mint">
              <CheckCircle2 size={15} />
            </span>
          </div>
          <strong>
            {tasks.reduce((n: number, t: Task) => n + t.done, 0)}
            <small>
              of {tasks.reduce((n: number, t: Task) => n + t.total, 0)}
            </small>
          </strong>
          <div className="glance-bottom">
            <div className="progress-line">
              <i className="progress-mint" style={{ width: "43%" }} />
            </div>
            <span>
              {completed} assignment{completed === 1 ? "" : "s"} wrapped up
            </span>
          </div>
        </div>
        <button
          className="glance-card glance-cta"
          onClick={() => navigate("/dashboard/registers")}
        >
          <div className="glance-top">
            <span>READY WHEN YOU ARE</span>
            <span className="glance-symbol">
              <FileSpreadsheet size={15} />
            </span>
          </div>
          <strong className="cta-strong">
            Your register,
            <br />
            one tap away.
          </strong>
          <span className="export-link">
            Open digital register <ArrowRight size={13} />
          </span>
        </button>
      </div>
      <div className="dashboard-columns">
        <section className="work-panel">
          <div className="panel-head">
            <div>
              <span className="section-kicker">YOUR NEXT STEPS</span>
              <h2>Today’s work</h2>
            </div>
            <button
              className="text-link"
              onClick={() => navigate("/dashboard/my-work")}
            >
              All tasks <ArrowRight size={13} />
            </button>
          </div>
          <div className="task-list">
            {tasks.slice(0, 4).map((t: Task, i: number) => (
              <div className="task-row" key={t.id}>
                <span className={`task-index index-${i}`}>
                  {t.status === "Completed" ? <Check size={15} /> : `0${i + 1}`}
                </span>
                <div className="task-copy">
                  <b>{t.title}</b>
                  <span>
                    {t.done} of {t.total}{" "}
                    {t.total === 1 ? "report" : "households"} · Due{" "}
                    {t.due.toLowerCase()}
                  </span>
                </div>
                <span
                  className={`status-pill ${t.status === "Completed" ? "status-complete" : t.status === "Pending" ? "status-pending" : ""}`}
                >
                  {t.status}
                </span>
                <ChevronRight size={16} />
              </div>
            ))}
          </div>
        </section>
        <section className="activity-panel">
          <div className="panel-head">
            <div>
              <span className="section-kicker">LITTLE THINGS, DONE</span>
              <h2>Recent activity</h2>
            </div>
            <button
              className="text-link"
              onClick={() => navigate("/dashboard/history")}
            >
              View all <ArrowRight size={13} />
            </button>
          </div>
          {(getActivity().slice(0, 3).length
            ? getActivity().slice(0, 3)
            : [
                {
                  id: "a",
                  what: "SwarRegister is ready for today’s fieldwork",
                  when: new Date().toISOString(),
                  icon: "✳",
                },
              ]
          ).map((a: any, i: number) => (
            <div className="activity-row" key={a.id}>
              <span className={`activity-bubble ab-${i}`}>{a.icon}</span>
              <div>
                <b>{a.what}</b>
                <small>{relative(a.when)}</small>
              </div>
            </div>
          ))}
        </section>
      </div>
      <section className="chart-panel">
        <div className="panel-head">
          <div>
            <span className="section-kicker">A STEADY RHYTHM</span>
            <h2>Household visits this week</h2>
          </div>
          <span className="chart-legend">
            <i /> Completed visits
          </span>
        </div>
        <ResponsiveContainer width="100%" height={200}>
          <AreaChart
            data={week}
            margin={{ top: 10, right: 10, left: -28, bottom: 0 }}
          >
            <defs>
              <linearGradient id="blueFill" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#7293f5" stopOpacity={0.23} />
                <stop offset="95%" stopColor="#7293f5" stopOpacity={0.01} />
              </linearGradient>
            </defs>
            <CartesianGrid stroke="#edf0f5" vertical={false} />
            <XAxis
              dataKey="d"
              tickLine={false}
              axisLine={false}
              tick={{ fill: "#98a0b0", fontSize: 12 }}
              dy={10}
            />
            <YAxis
              tickLine={false}
              axisLine={false}
              tick={{ fill: "#98a0b0", fontSize: 11 }}
            />
            <Tooltip
              contentStyle={{
                border: "1px solid #eef0f5",
                borderRadius: 10,
                fontSize: 12,
              }}
            />
            <Area
              type="monotone"
              dataKey="v"
              name="Household visits"
              stroke="#5478e8"
              strokeWidth={2.5}
              fill="url(#blueFill)"
            />
          </AreaChart>
        </ResponsiveContainer>
      </section>
      <div className="dashboard-bottom">
        <section className="people-panel">
          <div className="panel-head">
            <div>
              <span className="section-kicker">A FAMILIAR FACE</span>
              <h2>People to check in on</h2>
            </div>
            <button
              className="text-link"
              onClick={() => navigate("/dashboard/beneficiaries")}
            >
              Directory <ArrowRight size={13} />
            </button>
          </div>
          {people.slice(0, 3).map((p: Person, i: number) => (
            <div className="person-row" key={p.id}>
              <span className={`person-initial person-${i}`}>
                {p.name.charAt(0)}
              </span>
              <div>
                <b>{p.name}</b>
                <small>
                  {p.category} · {p.household}
                </small>
              </div>
              <span className="followup-chip">
                Follow-up{" "}
                <b>
                  {new Date(p.followup).toLocaleDateString("en-IN", {
                    day: "numeric",
                    month: "short",
                  })}
                </b>
              </span>
            </div>
          ))}
        </section>
        <section className="quick-panel">
          <div className="panel-head">
            <div>
              <span className="section-kicker">PICK UP WHERE YOU NEED</span>
              <h2>Quick actions</h2>
            </div>
          </div>
          <div className="quick-grid">
            {[
              [Mic, "Start a visit", "/dashboard/visits"],
              [Users, "Beneficiaries", "/dashboard/beneficiaries"],
              [FileSpreadsheet, "Make a register", "/dashboard/registers"],
              [BookOpen, "Ask Sakhi", "/dashboard/learning"],
            ].map(([I, label, href]: any) => (
              <button
                className="quick-action"
                onClick={() => navigate(href)}
                key={label}
              >
                <span>
                  <I size={16} />
                </span>
                {label}
                <ArrowUpRight size={13} />
              </button>
            ))}
          </div>
        </section>
      </div>
      <button className="dashboard-export-link" onClick={exportExcel}>
        Download today’s Excel register <Download size={13} />
      </button>
    </>
  );
}
function Assistant({
  navigate,
  session,
  people,
  addVisit,
  exportExcel,
  notify,
  language,
}: any) {
  const [text, setText] = useState("");
  const [orbState, setOrbState] = useState("idle");
  const [messages, setMessages] = useState<{ who: string; text: string }[]>([
    {
      who: "sakhi",
      text: `Hello ${session.name.split(" ")[0]}. I’m here to make today’s fieldwork feel a little lighter. Tell me what you need, or use a Wispr Flow shortcut in the note area.`,
    },
  ]);
  const [recognition, setRecognition] = useState<any>(null);
  const [recAvailable, setRecAvailable] = useState(false);
  const [showGuide, setShowGuide] = useState(false);
  useEffect(() => {
    const C =
      (window as any).SpeechRecognition ||
      (window as any).webkitSpeechRecognition;
    if (C) {
      setRecAvailable(true);
      const r = new C();
      r.continuous = false;
      r.interimResults = false;
      r.lang = "en-IN";
      let recognitionFailed = false;
      r.onresult = (e: any) => {
        recognitionFailed = false;
        setText((prev: string) =>
          `${prev} ${e.results[0][0].transcript}`.trim(),
        );
        setOrbState("idle");
      };
      r.onerror = () => {
        recognitionFailed = true;
        setOrbState("error");
      };
      r.onend = () => {
        if (!recognitionFailed) setOrbState("idle");
      };
      setRecognition(r);
    }
  }, []);
  const respond = (input: string) => {
    const s = input.toLowerCase();
    let reply =
      "I can help with that. Could you tell me a little more, such as the person’s name or which date you have in mind?";
    if (/assignment|today's work|today work|my work/.test(s)) {
      reply =
        "You have maternal health visits for 5 households (2 complete), 3 child immunisation follow-ups (1 complete), 4 nutrition updates (all complete), and your daily report to submit. I’ve opened your assignments.";
      navigate("/dashboard/assignments");
    } else if (/follow.?up|due/.test(s)) {
      reply = `There are 3 follow-ups to keep in view. ${people
        .slice(0, 3)
        .map((p: Person) => p.name)
        .join(
          ", ",
        )} are coming up next. You can review the beneficiary directory for dates.`;
      navigate("/dashboard/beneficiaries");
    } else if (/excel|register|spreadsheet|report/.test(s)) {
      reply =
        "Your saved visit records are ready to review in Digital Registers. You can export them as Excel or CSV from there.";
      navigate("/dashboard/registers");
    } else if (
      /mentor|nutrition|pregnan|iron|vaccin|teach|maternal|sakhi|child/.test(s)
    ) {
      reply = mentorReply(s, language);
    } else if (/visit|record|sunita|household/.test(s)) {
      const p = people.find((x: Person) =>
        s.includes(x.name.toLowerCase().split(" ")[0]),
      );
      if (p) {
        const parsed = parseNarration(input, people)[0];
        const visit: Visit = {
          id: `V-${Date.now().toString().slice(-6)}`,
          person: p.name,
          household: p.household,
          category: p.category,
          date: new Date().toISOString().slice(0, 10),
          observation: input,
          intervention: parsed?.intervention || "Field visit recorded",
          quantity: parsed?.quantity || "",
          followup: parsed?.followup || "",
          notes: "Please review the narration and confirm any details before submitting.",
        };
        addVisit(visit);
        reply = `I drafted a visit for ${p.name}. The original narration is saved in observations, with the known household and category filled in. Please review the details in Household Visits before treating this as complete.`;
        navigate("/dashboard/visits");
      } else {
        reply =
          "I can start a visit for you. I don’t see that name in your directory yet. Open Household Visits to add a new beneficiary or choose someone from the list.";
        navigate("/dashboard/visits");
      }
    } else if (/open|show/.test(s)) {
      reply =
        "I can take you to assignments, follow-ups, visits, registers or your reports. Try asking for one of those.";
    }
    setMessages((m: any) => [
      ...m,
      { who: "you", text: input },
      { who: "sakhi", text: reply },
    ]);
    setText("");
  };
  const submit = () => {
    if (!text.trim()) return;
    setOrbState("processing");
    const value = text.trim();
    setTimeout(() => {
      respond(value);
      setOrbState("success");
      setTimeout(() => setOrbState("idle"), 1200);
    }, 450);
  };
  const startMic = () => {
    if (recognition) {
      try {
        recognition.start();
        setOrbState("listening");
      } catch {
        setOrbState("error");
      }
    }
  };
  return (
    <>
      <div className="assistant-title-row">
        <button className="back-link" onClick={() => navigate("/dashboard")}>
          <ArrowLeft size={14} /> Back to overview
        </button>
        <span className="wispr-badge">
          <span className="wispr-mark">w</span> Works with Wispr Flow
        </span>
      </div>
      <div className="assistant-workspace">
        <div className="assistant-left">
          <div className="section-kicker">YOUR FIELDWORK COMPANION · SAKHI</div>
          <h1>
            Tell me what
            <br />
            you <em>need.</em>
          </h1>
          <p className="assistant-intro">
            Speak naturally. I’ll help organise your fieldwork, one small thing
            at a time.
          </p>
          <div className="assistant-orb-stage">
            <span className="orb-stage-caption">
              {orbState === "idle"
                ? "READY WHEN YOU ARE"
                : orbState === "listening"
                  ? "I’M LISTENING"
                  : orbState === "processing"
                    ? "ORGANISING YOUR FIELD NOTES"
                    : orbState === "success"
                      ? "YOUR RECORDS ARE READY"
                      : "LET’S TRY AGAIN"}
            </span>
            <Orb state={orbState} size="lg" onClick={startMic} />
            <span className="orb-undertext">
              {orbState === "listening"
                ? "Say a little more…"
                : "A quiet moment, whenever you need it."}
            </span>
            <span className="orb-decor deco-1">✦</span>
            <span className="orb-decor deco-2">·</span>
          </div>
          <div className="wispr-how">
            <span className="wispr-mark">w</span>
            <p>
              <b>Already use Wispr Flow?</b>
              <span>
                Focus the box below and dictate with your usual shortcut.
              </span>
            </p>
            <button onClick={() => setShowGuide(!showGuide)}>
              How it works <ArrowUpRight size={13} />
            </button>
          </div>
          {showGuide && (
            <div className="guide-panel">
              <b>Using Wispr Flow here</b>
              <p>
                Open Wispr Flow, set up your preferred language and shortcut,
                then focus the narration box and speak. Your dictated words will
                appear here to review before you send. No direct Wispr Flow API
                is used.
              </p>
            </div>
          )}
        </div>
        <div className="assistant-right">
          <div className="chat-shell">
            <div className="chat-header">
              <span className="chat-avatar">
                <Orb size="xs" />
              </span>
              <div>
                <b>Sakhi</b>
                <small>
                  <i className="live-dot" /> Your fieldwork companion
                </small>
              </div>
              <span className="chat-lang">
                {language} <Languages size={14} />
              </span>
            </div>
            <div className="chat-messages">
              {messages.map((m, i) => (
                <div key={i} className={`message message-${m.who}`}>
                  <span className="message-avatar">
                    {m.who === "sakhi" ? (
                      <AudioLines size={15} />
                    ) : (
                      session.name[0]
                    )}
                  </span>
                  <div className="message-body">
                    <small>{m.who === "sakhi" ? "Sakhi" : "You"}</small>
                    <p>{m.text}</p>
                    {m.who === "sakhi" && (
                      <button
                        className="speak-reply"
                        onClick={() => {
                          if (!speak(m.text, language))
                            notify("Speech playback isn’t supported in this browser. You can still read Sakhi’s reply.");
                        }}
                      >
                        <Volume2 size={13} /> Listen
                      </button>
                    )}
                  </div>
                </div>
              ))}
              <div className="suggestion-title">A few things you can say</div>
              <div className="suggestion-chips">
                {[
                  "What’s on my work list?",
                  "Who needs a follow-up?",
                  "Make today’s Excel register",
                ].map((x) => (
                  <button key={x} onClick={() => respond(x)}>
                    {x}
                    <ArrowUpRight size={12} />
                  </button>
                ))}
              </div>
            </div>
            <div className="composer">
              <div className="composer-label">
                <span>YOUR NOTE</span>
                <span>
                  <span className="wispr-mark">w</span> Wispr Flow ready
                </span>
              </div>
              <textarea
                value={text}
                onChange={(e) => setText(e.target.value)}
                placeholder="Tell me what you need…"
                rows={3}
                onKeyDown={(e) => {
                  if (e.key === "Enter" && !e.shiftKey) {
                    e.preventDefault();
                    submit();
                  }
                }}
              />
              <div className="composer-bottom">
                <span>Dictate with your usual Wispr Flow shortcut</span>
                <div>
                  {recAvailable && (
                    <button
                      className={`mic-btn ${orbState === "listening" ? "mic-active" : ""}`}
                      onClick={startMic}
                      aria-label="Start browser dictation"
                    >
                      <Mic size={16} />
                    </button>
                  )}
                  <button
                    className="send-btn"
                    onClick={submit}
                    disabled={!text.trim()}
                  >
                    <Send size={15} />
                  </button>
                </div>
              </div>
              {!recAvailable && (
                <small className="browser-voice-note">
                  Browser microphone commands aren’t available here. Text and
                  Wispr Flow dictation still work.
                </small>
              )}
            </div>
          </div>
          <p className="assistant-disclaimer">
            <ShieldCheck size={14} /> Your notes are stored on this device.
            Sakhi’s health guidance is general education; follow local
            protocols.
          </p>
        </div>
      </div>
    </>
  );
}
function mentorReply(s: string, language: string) {
  const hindi = language === "Hindi",
    telugu = language === "Telugu",
    tamil = language === "Tamil";
  if (/iron|maternal|pregnan|supplement/.test(s))
    return hindi
      ? "आयरन सप्लीमेंट पर बात करते समय स्थानीय स्वास्थ्य प्रोटोकॉल का पालन करें। माँ से पूछें कि वह कैसा महसूस कर रही हैं, निर्धारित जानकारी साझा करें और अगली जाँच दर्ज करें। व्यक्तिगत उपचार के लिए पर्यवेक्षक से सलाह लें।"
      : telugu
        ? "ఐరన్ సప్లిమెంటేషన్ గురించి మాట్లాడేటప్పుడు స్థానిక ఆరోగ్య నియమాలను పాటించండి. తల్లి ఎలా ఉన్నారో అడగండి, ఆమోదించిన సమాచారాన్ని పంచుకోండి, తదుపరి సందర్శనను నమోదు చేయండి. వ్యక్తిగత సలహా కోసం మీ పర్యవేక్షకుడిని సంప్రదించండి."
        : tamil
          ? "இரும்புச் சத்து குறித்து பேசும்போது உள்ளூர் சுகாதார வழிகாட்டுதல்களைப் பின்பற்றுங்கள். தாயின் நலனை விசாரித்து, அங்கீகரிக்கப்பட்ட தகவலைப் பகிர்ந்து, அடுத்த சந்திப்பைப் பதிவு செய்யுங்கள். தனிப்பட்ட ஆலோசனைக்கு மேற்பார்வையாளரை அணுகுங்கள்."
          : "During a maternal health visit, begin by asking how she is feeling and if she has any concerns. Share only the iron supplementation guidance approved by your local health team, confirm the next check-up date, and record what was discussed. For personal medical concerns, refer her to a qualified provider and follow your supervisor’s protocol.";
  if (/vaccin|immun/.test(s))
    return hindi
      ? "टीकाकरण फॉलो-अप में टीकाकरण कार्ड साथ देखने की अनुमति लें। स्थानीय समय-सारणी के अनुसार अगली तारीख सत्यापित करें, परिवार को उसकी जानकारी दें और तारीख दर्ज करें। अनिश्चितता होने पर पर्यवेक्षक से पूछें।"
      : telugu
        ? "టీకా ఫాలో-అప్‌లో టీకా కార్డును చూడటానికి అనుమతి తీసుకోండి. స్థానిక షెడ్యూల్ ప్రకారం తదుపరి తేదీని నిర్ధారించి కుటుంబానికి తెలియజేసి నమోదు చేయండి. సందేహం ఉంటే పర్యవేక్షకుడిని అడగండి."
        : "For an immunisation follow-up, ask to review the child’s vaccination card with the caregiver. Confirm the next date against your local schedule, share it with the family, and note it for follow-up. Ask your supervisor when a record is unclear.";
  if (/nutrition|child/.test(s))
    return hindi
      ? "बच्चे के पोषण की मुलाक़ात में देखभाल करने वाले से भोजन के बारे में पूछें। स्थानीय वृद्धि-जाँच और रेफ़रल नियमों का पालन करें, परिवार की बात दर्ज करें और अगली मुलाक़ात तय करें। चिंता होने पर पर्यवेक्षक से सलाह लें।"
      : telugu
        ? "పిల్లల పోషణ సందర్శనలో సంరక్షకుడిని భోజనం గురించి అడగండి. స్థానిక ఎదుగుదల పరిశీలన, రిఫరల్ నియమాలను అనుసరించి కుటుంబం చెప్పినదాన్ని నమోదు చేసి తదుపరి సందర్శనను నిర్ణయించండి. ఆందోళన ఉంటే పర్యవేక్షకుడిని సంప్రదించండి."
        : tamil
          ? "குழந்தை ஊட்டச்சத்து சந்திப்பில் உணவு பற்றி பராமரிப்பாளரிடம் கேளுங்கள். உள்ளூர் வளர்ச்சி கண்காணிப்பு மற்றும் பரிந்துரை நடைமுறைகளைப் பின்பற்றி, குடும்பம் பகிர்ந்ததைப் பதிவு செய்து அடுத்த சந்திப்பைத் திட்டமிடுங்கள். கவலை இருந்தால் மேற்பார்வையாளரை அணுகுங்கள்."
          : "For a child nutrition visit, start by asking the caregiver how meals have been going. Follow your local growth-monitoring and referral protocol, record what the family shares, and agree on a follow-up. Your supervisor can advise on concerns that need escalation.";
  return "Let’s make the visit feel clear and comfortable. Introduce yourself, ask permission to talk, listen to the household’s concerns, and follow the approved local checklist. Record only what is needed. If a health concern comes up, follow your supervisor’s referral guidance.";
}
function speak(t: string, l: string): boolean {
  if (!("speechSynthesis" in window)) return false;
  const u = new SpeechSynthesisUtterance(t);
  const map: any = {
    Hindi: "hi-IN",
    Telugu: "te-IN",
    Tamil: "ta-IN",
    Punjabi: "pa-IN",
    Bengali: "bn-IN",
    Marathi: "mr-IN",
    English: "en-IN",
  };
  u.lang = map[l] || "en-IN";
  const voice = speechSynthesis
    .getVoices()
    .find((v) => v.lang.toLowerCase().startsWith(u.lang.slice(0, 2)));
  if (voice) u.voice = voice;
  speechSynthesis.cancel();
  speechSynthesis.speak(u);
  return true;
}
function relative(x: string) {
  const d = Date.now() - new Date(x).getTime();
  if (d < 60000) return "just now";
  if (d < 3600000) return `${Math.floor(d / 60000)} min ago`;
  if (d < 86400000) return `${Math.floor(d / 3600000)} hr ago`;
  return new Date(x).toLocaleDateString("en-IN", {
    day: "numeric",
    month: "short",
  });
}
function TasksPage({
  tasks,
  patchTasks,
  notify,
  onlyOpen,
  recordActivity,
}: any) {
  const list = onlyOpen
    ? tasks.filter((t: Task) => t.status !== "Completed")
    : tasks;
  return (
    <>
      <PageTitle
        eyebrow={
          onlyOpen
            ? "A LITTLE PROGRESS GOES A LONG WAY"
            : "ASSIGNMENTS · RAMPUR"
        }
        title={onlyOpen ? "My work" : "Assignments"}
        sub="A clear view of what needs your care today."
        action={
          <span className="date-chip">
            <CalendarDays size={15} />
            {dateLabel}
          </span>
        }
      />
      <div className="task-summary-strip">
        <div>
          <span>TO DO TODAY</span>
          <b>
            {tasks.filter((t: Task) => t.status !== "Completed").length}
            <small>tasks</small>
          </b>
        </div>
        <div>
          <span>HOUSEHOLDS</span>
          <b>
            {tasks.reduce((a: number, t: Task) => a + t.total, 0)}
            <small>assigned</small>
          </b>
        </div>
        <div>
          <span>COMPLETED</span>
          <b>
            {tasks.reduce((a: number, t: Task) => a + t.done, 0)}
            <small>visits & updates</small>
          </b>
        </div>
        <div className="task-summary-progress">
          <span>YOU’RE MAKING PROGRESS</span>
          <div className="progress-line">
            <i
              style={{
                width: `${Math.min(100, (tasks.reduce((a: number, t: Task) => a + t.done, 0) / tasks.reduce((a: number, t: Task) => a + t.total, 0)) * 100)}%`,
              }}
            />
          </div>
          <small>Every completed visit makes a difference.</small>
        </div>
      </div>
      <div className="task-cards">
        {list.map((t: Task, i: number) => (
          <article className="task-card" key={t.id}>
            <div className="task-card-top">
              <span className={`task-card-num tcn-${i}`}>0{i + 1}</span>
              <span
                className={`status-pill ${t.status === "Completed" ? "status-complete" : t.status === "Pending" ? "status-pending" : ""}`}
              >
                {t.status}
              </span>
            </div>
            <h3>{t.title}</h3>
            <p>{t.description}</p>
            <div className="task-card-meta">
              <span>
                <CalendarDays size={13} />
                {t.due} · Rampur
              </span>
              <span className={t.priority === "High" ? "priority-high" : ""}>
                ◈ {t.priority} priority
              </span>
            </div>
            <div className="task-card-progress">
              <div className="progress-line">
                <i style={{ width: `${(t.done / t.total) * 100}%` }} />
              </div>
              <span>
                {t.done}/{t.total} {t.total === 1 ? "report" : "households"}
              </span>
            </div>
            <div className="task-card-actions">
              {t.status !== "Completed" ? (
                <button
                  className="btn btn-primary btn-small"
                  onClick={() => {
                    const next = tasks.map((x: Task) =>
                      x.id === t.id
                        ? { ...x, done: x.total, status: "Completed" }
                        : x,
                    );
                    patchTasks(next);
                    recordActivity(`Completed assignment: ${t.title}`, "✓");
                    notify("Assignment marked complete.");
                  }}
                >
                  <Check size={14} /> Mark complete
                </button>
              ) : (
                <button
                  className="btn btn-soft btn-small"
                  onClick={() => notify(`${t.title} is complete. Nice work.`)}
                >
                  <CheckCircle2 size={14} /> Completed
                </button>
              )}
              <button
                className="text-link"
                onClick={() => {
                  const note = prompt(
                    `Add a note for ${t.title}`,
                    t.notes || "",
                  );
                  if (note !== null) {
                    patchTasks(
                      tasks.map((x: Task) =>
                        x.id === t.id ? { ...x, notes: note } : x,
                      ),
                    );
                    recordActivity(`Added a note to ${t.title}`, "•");
                    notify("Task note saved.");
                  }
                }}
              >
                Add a note <ArrowRight size={13} />
              </button>
            </div>
          </article>
        ))}
      </div>
      <div className="timeline-panel">
        <div className="panel-head">
          <div>
            <span className="section-kicker">A GENTLE PLAN FOR TODAY</span>
            <h2>Your day at a glance</h2>
          </div>
        </div>
        <div className="timeline">
          <div className="timeline-line" />
          {[
            [
              "09:00",
              "Morning check-in",
              "Review the day’s household visits",
              "done",
            ],
            [
              "10:30",
              "Maternal health visits",
              "Three households in Rampur East",
              "now",
            ],
            [
              "13:00",
              "Child follow-ups",
              "Two families to check in with",
              "later",
            ],
            [
              "16:00",
              "Daily report",
              "Wrap up and prepare your register",
              "later",
            ],
          ].map((x: any, i) => (
            <div className="timeline-event" key={i}>
              <span>{x[0]}</span>
              <i className={`timeline-dot dot-${x[3]}`} />
              <div>
                <b>{x[1]}</b>
                <small>{x[2]}</small>
              </div>
              <span className={`timeline-label label-${x[3]}`}>
                {x[3] === "now" ? "UP NEXT" : x[3].toUpperCase()}
              </span>
            </div>
          ))}
        </div>
      </div>
    </>
  );
}
function VisitsPage({
  visits,
  people,
  setVisits,
  addVisit,
  navigate,
  notify,
  recordActivity,
}: any) {
  const [cameraOpen, setCameraOpen] = useState(false);
  const videoRef = useRef<HTMLVideoElement>(null);
  const cameraStream = useRef<MediaStream | null>(null);
  const [form, setForm] = useState(false),
    [editingVisit, setEditingVisit] = useState<Visit | null>(null),
    [photo, setPhoto] = useState(""),
    [filter, setFilter] = useState("All visits"),
    [query, setQuery] = useState(""),
    [person, setPerson] = useState(""),
    [category, setCategory] = useState("Maternal health"),
    [narration, setNarration] = useState(""),
    [followup, setFollowup] = useState(""),
    [intervention, setIntervention] = useState(""),
    [quantity, setQuantity] = useState("");
  useEffect(() => {
    if (!cameraOpen) {
      cameraStream.current?.getTracks().forEach((track) => track.stop());
      cameraStream.current = null;
      return;
    }
    let cancelled = false;
    const openCamera = async () => {
      try {
        if (!navigator.mediaDevices?.getUserMedia) throw new Error("unavailable");
        const stream = await navigator.mediaDevices.getUserMedia({
          video: { facingMode: { ideal: "environment" } },
          audio: false,
        });
        if (cancelled) {
          stream.getTracks().forEach((track) => track.stop());
          return;
        }
        cameraStream.current = stream;
        if (videoRef.current) videoRef.current.srcObject = stream;
      } catch {
        setCameraOpen(false);
        notify("Live camera is unavailable or permission was denied. You can still choose a photo from your device.");
      }
    };
    void openCamera();
    return () => {
      cancelled = true;
      cameraStream.current?.getTracks().forEach((track) => track.stop());
      cameraStream.current = null;
    };
  }, [cameraOpen]);
  const filtered = visits.filter(
    (v: Visit) =>
      (filter === "All visits" || v.category === filter) &&
      `${v.person} ${v.household} ${v.observation}`
        .toLowerCase()
        .includes(query.toLowerCase()),
  );
  const makeVisit = () => {
    if (!person || !narration.trim()) {
      notify("Choose a beneficiary and add a note before saving.");
      return;
    }
    const p = people.find((x: Person) => x.name === person);
    const value: Visit = {
      id: editingVisit?.id || `V-${Date.now().toString().slice(-6)}`,
      person,
      household: p?.household || "New",
      category,
      date: editingVisit?.date || new Date().toISOString().slice(0, 10),
      observation: narration,
      intervention,
      quantity,
      followup,
      notes:
        "Review the original narration; confirm details with the household.",
      photo: photo || undefined,
    };
    if (editingVisit) {
      setVisits(
        visits.map((v: Visit) => (v.id === editingVisit.id ? value : v)),
      );
      recordActivity(`Updated household visit for ${person}`, "•");
    } else addVisit(value);
    setForm(false);
    setPhoto("");
    setPerson("");
    setNarration("");
    setIntervention("");
    setFollowup("");
    setQuantity("");
    setEditingVisit(null);
    notify(editingVisit ? "Visit updated." : "Visit saved to this device.");
  };
  const photoInput = (e: any) => {
    const f = e.target.files?.[0];
    if (!f) return;
    if (f.size > 2_000_000) {
      notify(
        "Please use an image under 2 MB so it can be safely stored on this device.",
      );
      return;
    }
    const r = new FileReader();
    r.onload = () => setPhoto(String(r.result));
    r.readAsDataURL(f);
  };
  return (
    <>
      <PageTitle
        eyebrow="HOUSEHOLD VISITS · FIELD NOTES"
        title="Every visit, remembered."
        sub="Keep household notes, next steps and care connected in one place."
        action={
          <button
            className="btn btn-primary"
            onClick={() => {
              setEditingVisit(null);
              setForm(true);
            }}
          >
            <Plus size={16} /> Record a visit
          </button>
        }
      />
      <section className="visit-feature">
        <span className="feature-orb">
          <Orb size="sm" onClick={() => setForm(true)} />
        </span>
        <div>
          <span className="section-kicker">A MOMENT TO LISTEN</span>
          <h2>A visit starts with a conversation.</h2>
          <p>
            Capture your observations with Wispr Flow, then review each detail
            before you save.
          </p>
        </div>
        <button
          className="btn btn-dark"
          onClick={() => {
            setEditingVisit(null);
            setForm(true);
          }}
        >
          <Mic size={15} /> Start a visit <ArrowRight size={14} />
        </button>
      </section>
      <div className="table-toolbar">
        <div className="table-search">
          <Search size={16} />
          <input
            placeholder="Find a visit or household…"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>
        <select value={filter} onChange={(e) => setFilter(e.target.value)}>
          <option>All visits</option>
          {["Maternal health", "Child health", "Nutrition", "Immunisation"].map(
            (x) => (
              <option key={x}>{x}</option>
            ),
          )}
        </select>
        <span className="table-count">{filtered.length} visits saved</span>
      </div>
      <div className="visit-list">
        {filtered.map((v: Visit) => (
          <article className="visit-row" key={v.id}>
            <span className="visit-marker">
              <Heart size={15} />
            </span>
            <div className="visit-main">
              <div className="visit-person-line">
                <b>{v.person}</b>
                <span className="category-tag">{v.category}</span>
              </div>
              <p>{v.observation}</p>
              <div className="visit-meta">
                <span>
                  <Home size={13} />
                  {v.household}
                </span>
                <span>
                  <CheckCircle2 size={13} />
                  {v.intervention} {v.quantity}
                </span>
                <span>
                  <CalendarDays size={13} />
                  {v.date}
                </span>
              </div>
            </div>
            {v.photo && <img className="visit-thumb" src={v.photo} />}
            <div className="visit-followup">
              <small>FOLLOW-UP</small>
              <b>{v.followup || "Not set"}</b>
            </div>
            <div className="visit-actions">
              <button
                onClick={() => {
                  setEditingVisit(v);
                  setPerson(v.person);
                  setCategory(v.category);
                  setNarration(v.observation);
                  setIntervention(v.intervention);
                  setQuantity(v.quantity);
                  setFollowup(v.followup);
                  setPhoto(v.photo || "");
                  setForm(true);
                }}
              >
                Edit
              </button>
              <button
                onClick={() => {
                  if (confirm(`Delete the visit for ${v.person}?`)) {
                    setVisits(visits.filter((x: Visit) => x.id !== v.id));
                    recordActivity(
                      `Deleted household visit for ${v.person}`,
                      "×",
                    );
                    notify("Visit deleted.");
                  }
                }}
              >
                Delete
              </button>
            </div>
          </article>
        ))}
      </div>
      {filtered.length === 0 && (
        <Empty
          title="No visits here yet"
          text="Record a household visit to start building your field history."
        />
      )}
      {form && (
        <div className="modal-scrim" onClick={() => setForm(false)}>
          <div
            className="modal visit-modal"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="modal-heading">
              <div>
                <span className="section-kicker">A NEW HOUSEHOLD NOTE</span>
                <h2>{editingVisit ? "Edit visit" : "Record a visit"}</h2>
              </div>
              <button className="close-btn" onClick={() => setForm(false)}>
                <X size={17} />
              </button>
            </div>
            <label>
              Beneficiary
              <select
                value={person}
                onChange={(e) => setPerson(e.target.value)}
              >
                <option value="">Choose a person…</option>
                {people.map((p: Person) => (
                  <option key={p.id} value={p.name}>
                    {p.name} · {p.household}
                  </option>
                ))}
              </select>
            </label>
            <label>
              Visit category
              <select
                value={category}
                onChange={(e) => setCategory(e.target.value)}
              >
                {[
                  "Maternal health",
                  "Child health",
                  "Nutrition",
                  "Immunisation",
                ].map((x) => (
                  <option key={x}>{x}</option>
                ))}
              </select>
            </label>
            <label>
              What happened during the visit?
              <textarea
                value={narration}
                onChange={(e) => setNarration(e.target.value)}
                rows={4}
                placeholder="Focus here and dictate with Wispr Flow. For example: Visited Sunita for a routine check-in…"
              />
            </label>
            <div className="form-two">
              <label>
                Intervention
                <input
                  value={intervention}
                  onChange={(e) => setIntervention(e.target.value)}
                  placeholder="e.g. Iron tablets"
                />
              </label>
              <label>
                Quantity
                <input
                  value={quantity}
                  onChange={(e) => setQuantity(e.target.value)}
                  placeholder="If applicable"
                />
              </label>
            </div>
            <label>
              Follow-up date
              <input
                type="date"
                value={followup}
                onChange={(e) => setFollowup(e.target.value)}
              />
            </label>
            <div className="photo-picker">
              <span>
                <Camera size={16} /> Attach a household photo
              </span>
              <small>
                Use your camera or choose an existing photo.
              </small>
              <button type="button" className="btn btn-outline" onClick={() => setCameraOpen(true)}>Open camera</button>
              <button type="button" className="btn btn-outline" onClick={() => document.getElementById("visit-photo-input")?.click()}>Choose photo</button>
              <input
                id="visit-photo-input"
                type="file"
                accept="image/*"
                capture="environment"
                onChange={photoInput}
              />
            </div>
            {photo && (
              <div className="photo-preview">
                <img src={photo} />
                <button onClick={() => setPhoto("")}>
                  <X size={13} /> Remove
                </button>
              </div>
            )}
            <div className="modal-actions">
              <button
                className="btn btn-outline"
                onClick={() => setForm(false)}
              >
                Cancel
              </button>
              <button className="btn btn-primary" onClick={makeVisit}>
                <Check size={15} />{" "}
                {editingVisit ? "Save changes" : "Save visit"}
              </button>
            </div>
          </div>
        </div>
      )}
      {cameraOpen && (
        <div className="modal-scrim" onClick={() => setCameraOpen(false)}>
          <div className="modal visit-modal" role="dialog" aria-modal="true" aria-label="Take a household photo" onClick={(e) => e.stopPropagation()}>
            <div className="modal-heading"><h2>Take a household photo</h2><button className="close-btn" onClick={() => setCameraOpen(false)}><X size={17} /></button></div>
            <video ref={videoRef} autoPlay playsInline className="camera-preview" />
            <div className="modal-actions">
              <button className="btn btn-outline" onClick={() => setCameraOpen(false)}>Cancel</button>
              <button className="btn btn-primary" onClick={() => {
                const video = videoRef.current;
                if (!video?.videoWidth || !video.videoHeight) { notify("Camera is still starting. Try again in a moment."); return; }
                const canvas = document.createElement("canvas");
                const scale = Math.min(1, 1280 / video.videoWidth);
                canvas.width = Math.round(video.videoWidth * scale);
                canvas.height = Math.round(video.videoHeight * scale);
                canvas.getContext("2d")?.drawImage(video, 0, 0, canvas.width, canvas.height);
                setPhoto(canvas.toDataURL("image/jpeg", 0.78));
                setCameraOpen(false);
              }}><Camera size={15} /> Capture photo</button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}
function Beneficiaries({
  people,
  setPeople,
  visits,
  notify,
  recordActivity,
}: any) {
  const [q, setQ] = useState("");
  const [cat, setCat] = useState("All categories");
  const [editing, setEditing] = useState<Person | null>(null);
  const [show, setShow] = useState(false);
  const filtered = people.filter(
    (p: Person) =>
      (cat === "All categories" || p.category === cat) &&
      `${p.name} ${p.household} ${p.area}`
        .toLowerCase()
        .includes(q.toLowerCase()),
  );
  const save = () => {
    if (!editing?.name.trim()) {
      notify("Add a name to save this record.");
      return;
    }
    const exists = people.some((p: Person) => p.id === editing.id);
    setPeople(
      exists
        ? people.map((p: Person) => (p.id === editing.id ? editing : p))
        : [
            { ...editing, id: `SR-${Date.now().toString().slice(-4)}` },
            ...people,
          ],
    );
    recordActivity(
      `${exists ? "Updated" : "Added"} beneficiary: ${editing.name}`,
      "•",
    );
    setEditing(null);
    notify("Beneficiary record saved.");
  };
  return (
    <>
      <PageTitle
        eyebrow="BENEFICIARIES · FICTIONAL DEMO RECORDS"
        title="People in your care."
        sub="Household context, upcoming follow-ups and visit history."
        action={
          <button
            className="btn btn-primary"
            onClick={() => {
              setEditing({
                id: "",
                name: "",
                household: "",
                category: "Maternal health",
                age: "",
                phone: "",
                area: "Rampur",
                followup: "",
                notes: "",
              });
              setShow(true);
            }}
          >
            <Plus size={16} /> Add beneficiary
          </button>
        }
      />
      <div className="directory-summary">
        <span>
          <Users size={17} />
          {people.length} people
        </span>
        <span>
          <CalendarDays size={16} />
          {people.filter((p: Person) => p.followup).length} upcoming follow-ups
        </span>
        <span className="synthetic-note">
          <ShieldCheck size={14} /> Fictional demo information
        </span>
      </div>
      <div className="table-toolbar">
        <div className="table-search">
          <Search size={16} />
          <input
            placeholder="Search name, household or area…"
            value={q}
            onChange={(e) => setQ(e.target.value)}
          />
        </div>
        <select value={cat} onChange={(e) => setCat(e.target.value)}>
          <option>All categories</option>
          {["Maternal health", "Child health", "Nutrition", "Immunisation"].map(
            (x) => (
              <option key={x}>{x}</option>
            ),
          )}
        </select>
        <span className="table-count">{filtered.length} records</span>
      </div>
      <div className="beneficiary-table">
        <div className="table-header">
          <span>PERSON</span>
          <span>HOUSEHOLD</span>
          <span>AREA</span>
          <span>FOLLOW-UP</span>
          <span>VISITS</span>
          <span />
        </div>
        {filtered.map((p: Person, i: number) => (
          <div className="beneficiary-row" key={p.id}>
            <span className="beneficiary-name">
              <i className={`person-initial person-${i % 3}`}>{p.name[0]}</i>
              <span>
                <b>{p.name}</b>
                <small>
                  {p.category} · {p.id}
                </small>
              </span>
            </span>
            <span>
              {p.household}
              <small>{p.age}</small>
            </span>
            <span>{p.area}</span>
            <span className="follow-date">
              {p.followup
                ? new Date(p.followup).toLocaleDateString("en-IN", {
                    day: "numeric",
                    month: "short",
                  })
                : "Not set"}
            </span>
            <span>
              {visits.filter((v: Visit) => v.person === p.name).length} visits
            </span>
            <button
              className="row-more"
              onClick={() => {
                setEditing({ ...p });
                setShow(true);
              }}
              aria-label={`Edit ${p.name}`}
            >
              <MoreHorizontal size={18} />
            </button>
          </div>
        ))}
      </div>
      <div className="privacy-foot">
        <ShieldCheck size={14} /> Demo records are fictional and saved only on
        this device.
      </div>
      {show && editing && (
        <div className="modal-scrim" onClick={() => setShow(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <div className="modal-heading">
              <div>
                <span className="section-kicker">DIRECTORY · RECORD</span>
                <h2>{editing.id ? "Edit beneficiary" : "Add a beneficiary"}</h2>
              </div>
              <button className="close-btn" onClick={() => setShow(false)}>
                <X size={17} />
              </button>
            </div>
            {[
              ["Name", "name"],
              ["Household ID", "household"],
              ["Age / life stage", "age"],
              ["Area", "area"],
              ["Phone (optional)", "phone"],
              ["Follow-up date", "followup"],
              ["Notes", "notes"],
            ].map(([label, key]) => (
              <label key={key}>
                {label}
                <input
                  type={key === "followup" ? "date" : "text"}
                  value={(editing as any)[key]}
                  onChange={(e) =>
                    setEditing({ ...editing, [key]: e.target.value })
                  }
                />
              </label>
            ))}
            <label>
              Category
              <select
                value={editing.category}
                onChange={(e) =>
                  setEditing({ ...editing, category: e.target.value })
                }
              >
                {[
                  "Maternal health",
                  "Child health",
                  "Nutrition",
                  "Immunisation",
                ].map((x) => (
                  <option key={x}>{x}</option>
                ))}
              </select>
            </label>
            <div className="modal-actions">
              <button
                className="btn btn-outline"
                onClick={() => setShow(false)}
              >
                Cancel
              </button>
              <button
                className="btn btn-primary"
                onClick={() => {
                  save();
                  setShow(false);
                }}
              >
                Save record <ArrowRight size={15} />
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}
function Empty({ title, text }: any) {
  return (
    <div className="empty-state">
      <span>◌</span>
      <h3>{title}</h3>
      <p>{text}</p>
    </div>
  );
}
function Registers({
  visits,
  people,
  addVisit,
  exportExcel,
  exportCSV,
  notify,
  recordActivity,
}: any) {
  const [narration, setNarration] = useState("");
  const [drafts, setDrafts] = useState<Visit[]>([]);
  const [active, setActive] = useState("All records");
  const [review, setReview] = useState(false);
  const [working, setWorking] = useState(false);
  const tabs = [
    "All records",
    "Today",
    "This month",
    "Maternal health",
    "Child health",
    "Nutrition",
    "Immunisation",
  ];
  const visible = visits.filter((v: Visit) =>
    active === "All records"
      ? true
      : active === "Today"
        ? v.date === new Date().toISOString().slice(0, 10)
        : active === "This month"
          ? v.date.startsWith(new Date().toISOString().slice(0, 7))
          : v.category === active,
  );
  const parse = () => {
    if (!narration.trim()) {
      notify("Add a narration before organising it.");
      return;
    }
    setWorking(true);
    setTimeout(() => {
      const parsed = parseNarration(narration, people);
      setDrafts(parsed);
      setReview(true);
      setWorking(false);
    }, 500);
  };
  const saveAll = () => {
    if (drafts.some((d: Visit) => !d.person.trim())) {
      notify("Choose a beneficiary for every unmatched row before saving.");
      return;
    }
    drafts.forEach((v: Visit) =>
      addVisit({
        ...v,
        id: `V-${Date.now().toString().slice(-6)}-${Math.random().toString(36).slice(2, 4)}`,
      }),
    );
    setReview(false);
    setNarration("");
    setDrafts([]);
    notify("All reviewed rows saved to your register.");
  };
  const edit = (i: number, k: keyof Visit, val: string) =>
    setDrafts(
      drafts.map((d: Visit, n: number) => (n === i ? { ...d, [k]: val } : d)),
    );
  const pdf = async () => {
    const { jsPDF } = await import("jspdf");
    const d = new jsPDF({ orientation: "landscape" });
    d.setFontSize(17);
    d.text("SwarRegister · Field Visit Register", 14, 16);
    d.setFontSize(9);
    d.text(
      `Generated ${new Date().toLocaleDateString("en-IN")} · ${visible.length} records`,
      14,
      23,
    );
    let y = 34;
    const headers = [
      "ID · NAME",
      "HOUSEHOLD",
      "CATEGORY",
      "DATE",
      "OBSERVATION",
      "INTERVENTION",
      "FOLLOW-UP",
    ];
    d.setFontSize(8);
    d.setFont("helvetica", "bold");
    const columnX = [14, 58, 86, 116, 137, 169, 236];
    headers.forEach((header, i) => d.text(header, columnX[i], y));
    y += 7;
    d.setFont("helvetica", "normal");
    visible.forEach((v: Visit) => {
      if (y > 188) {
        d.addPage();
        y = 18;
      }
      const line = [
        `${people.find((p: Person) => p.name === v.person)?.id || ""} · ${v.person}`,
        v.household,
        v.category,
        v.date,
        v.observation.slice(0, 53),
        `${v.intervention} ${v.quantity}`,
        v.followup || "—",
      ];
      line.forEach((cell, i) => d.text(String(cell || "—").slice(0, i === 4 ? 40 : 22), columnX[i], y));
      y += 8;
    });
    d.save("SwarRegister-visits.pdf");
    recordActivity("PDF register downloaded", "↓");
    notify("Your PDF register is ready.");
  };
  return (
    <>
      <PageTitle
        eyebrow="VOICE TO EXCEL · DIGITAL REGISTERS"
        title="Your notes, in order."
        sub="Speak once, review every row, then save or export your real visit records."
        action={
          <button
            className="btn btn-primary"
            onClick={() =>
              document.getElementById("register-narration")?.focus()
            }
          >
            <Mic size={15} /> Speak a register
          </button>
        }
      />
      <div className="register-explainer">
        <div className="register-orb">
          <Orb size="sm" state={working ? "processing" : "idle"} />
        </div>
        <div className="register-explain-copy">
          <span className="section-kicker">THE SIGNATURE JOURNEY</span>
          <h2>One narration. A whole register.</h2>
          <p>
            Dictate with Wispr Flow, organise notes into individual rows, and
            check each detail together before saving.
          </p>
        </div>
        <div className="register-steps">
          <span className="active-step">
            01 <i>Speak</i>
          </span>
          <i>→</i>
          <span className={review ? "active-step" : ""}>
            02 <i>Review</i>
          </span>
          <i>→</i>
          <span>
            03 <i>Export</i>
          </span>
        </div>
      </div>
      <div className="register-composer">
        <div className="register-composer-head">
          <div>
            <span className="section-kicker">YOUR FIELD NOTES</span>
            <h2>What happened today?</h2>
          </div>
          <span className="wispr-badge">
            <span className="wispr-mark">w</span> Wispr Flow ready
          </span>
        </div>
        <textarea
          id="register-narration"
          value={narration}
          onChange={(e) => setNarration(e.target.value)}
          placeholder={
            "“Sunita received thirty iron tablets. Ravi’s child needs vaccination follow-up next week. Lakshmi’s nutrition visit completed.”"
          }
          rows={4}
        />
        <div className="register-composer-foot">
          <span>
            One household per sentence works well. New details are flagged for
            review.
          </span>
          <button
            className="btn btn-primary"
            onClick={parse}
            disabled={working}
          >
            {working ? (
              <>
                <span className="small-spinner" /> Organising…
              </>
            ) : (
              <>
                <Sparkles size={15} /> Organise my notes{" "}
                <ArrowRight size={14} />
              </>
            )}
          </button>
        </div>
      </div>
      {review && (
        <section className="draft-review">
          <div className="panel-head">
            <div>
              <span className="section-kicker">
                PLEASE REVIEW BEFORE SAVING
              </span>
              <h2>
                {drafts.length} suggested row{drafts.length === 1 ? "" : "s"}{" "}
                <small className="review-sub">Nothing is saved yet.</small>
              </h2>
            </div>
            <button className="btn btn-primary btn-small" onClick={saveAll}>
              <Check size={14} /> Save reviewed rows
            </button>
          </div>
          {drafts.map((d: Visit, i: number) => (
            <div
              className={`draft-row ${!d.person ? "draft-warning" : ""}`}
              key={d.id}
            >
              <span className="draft-count">0{i + 1}</span>
              <div className="draft-fields">
                <label>
                  Beneficiary
                  <select
                    value={d.person}
                    onChange={(e) => {
                      const p = people.find(
                        (x: Person) => x.name === e.target.value,
                      );
                      edit(i, "person", e.target.value);
                      if (p) edit(i, "household", p.household);
                    }}
                  >
                    <option value="">Select a person…</option>
                    {people.map((p: Person) => (
                      <option key={p.id}>{p.name}</option>
                    ))}
                  </select>
                </label>
                <label>
                  Category
                  <select
                    value={d.category}
                    onChange={(e) => edit(i, "category", e.target.value)}
                  >
                    {[
                      "Maternal health",
                      "Child health",
                      "Nutrition",
                      "Immunisation",
                      "Household visit",
                    ].map((x) => (
                      <option key={x}>{x}</option>
                    ))}
                  </select>
                </label>
                <label className="wide-field">
                  Observation
                  <input
                    value={d.observation}
                    onChange={(e) => edit(i, "observation", e.target.value)}
                  />
                </label>
                <label>
                  Intervention
                  <input
                    value={d.intervention}
                    onChange={(e) => edit(i, "intervention", e.target.value)}
                  />
                </label>
                <label>
                  Quantity
                  <input
                    value={d.quantity}
                    onChange={(e) => edit(i, "quantity", e.target.value)}
                  />
                </label>
                <label>
                  Follow-up
                  <input
                    type="date"
                    value={d.followup}
                    onChange={(e) => edit(i, "followup", e.target.value)}
                  />
                </label>
              </div>
              {!d.person && (
                <span className="missing-note">Select beneficiary</span>
              )}
              <button
                className="close-btn"
                onClick={() =>
                  setDrafts(drafts.filter((_: any, n: number) => n !== i))
                }
              >
                <X size={14} />
              </button>
            </div>
          ))}
        </section>
      )}
      <section className="register-table-section">
        <div className="register-table-head">
          <div>
            <span className="section-kicker">YOUR SAVED RECORDS</span>
            <h2>A register that stays current.</h2>
          </div>
          <div className="export-buttons">
            <button
              className="btn btn-outline btn-small"
              onClick={() => exportCSV(active)}
            >
              <Download size={14} /> CSV
            </button>
            <button className="btn btn-outline btn-small" onClick={pdf}>
              <Download size={14} /> PDF
            </button>
            <button
              className="btn btn-primary btn-small"
              onClick={() => exportExcel(active)}
            >
              <FileSpreadsheet size={14} /> Export Excel
            </button>
          </div>
        </div>
        <div className="register-tabs">
          {tabs.map((t) => (
            <button
              className={active === t ? "tab-active" : ""}
              key={t}
              onClick={() => setActive(t)}
            >
              {t}
            </button>
          ))}
          <span>{visible.length} saved rows</span>
        </div>
        {visible.length === 0 ? (
          <Empty
            title="Your register is ready"
            text="Record a visit or organise a voice note. Saved records will appear here for review and export."
          />
        ) : (
          <div className="register-table-wrap">
            <table>
              <thead>
                <tr>
                  <th>BENEFICIARY</th>
                  <th>CATEGORY</th>
                  <th>VISIT DATE</th>
                  <th>OBSERVATIONS</th>
                  <th>INTERVENTION</th>
                  <th>QUANTITY</th>
                  <th>FOLLOW-UP</th>
                </tr>
              </thead>
              <tbody>
                {visible.map((v: Visit) => (
                  <tr key={v.id}>
                    <td>
                      <b>{v.person}</b>
                      <small>{v.household}</small>
                    </td>
                    <td>
                      <span className="category-tag">{v.category}</span>
                    </td>
                    <td>
                      {new Date(v.date).toLocaleDateString("en-IN", {
                        day: "numeric",
                        month: "short",
                      })}
                    </td>
                    <td>{v.observation}</td>
                    <td>{v.intervention || "—"}</td>
                    <td>{v.quantity || "—"}</td>
                    <td>
                      {v.followup
                        ? new Date(v.followup).toLocaleDateString("en-IN", {
                            day: "numeric",
                            month: "short",
                          })
                        : "—"}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
      <div className="register-trust">
        <ShieldCheck size={15} /> Only the records you choose to save become
        part of your local register.
      </div>
    </>
  );
}
function Reports({ visits, tasks, exportExcel, notify }: any) {
  const [range, setRange] = useState("This week");
  const cutoff = new Date();
  if (range === "This week") cutoff.setDate(cutoff.getDate() - 6);
  else if (range === "This month") cutoff.setDate(1);
  else cutoff.setTime(0);
  const periodVisits = visits.filter(
    (v: Visit) =>
      range === "All time" ||
      new Date(v.date) >= new Date(cutoff.toISOString().slice(0, 10)),
  );
  const weekly = Array.from({ length: 7 }, (_, i) => {
    const d = new Date(Date.now() - (6 - i) * 86400000);
    const key = d.toISOString().slice(0, 10);
    return {
      d: d.toLocaleDateString("en-IN", { weekday: "short" }),
      n: periodVisits.filter((v: Visit) => v.date === key).length,
    };
  });
  const cats = ["Maternal health", "Child health", "Nutrition", "Other"].map(
    (name) => ({
      name,
      value: periodVisits.filter((v: Visit) =>
        name === "Other"
          ? !["Maternal health", "Child health", "Nutrition"].includes(
              v.category,
            )
          : v.category === name,
      ).length,
    }),
  );
  const colors = ["#5f7fe6", "#a58de5", "#79b7a4", "#e6be7b"];
  const total = tasks.reduce((a: number, t: Task) => a + t.total, 0),
    done = tasks.reduce((a: number, t: Task) => a + t.done, 0);
  const monthData = Array.from({ length: 6 }, (_, i) => {
    const d = new Date();
    d.setDate(1);
    d.setMonth(d.getMonth() - (5 - i));
    const key = d.toISOString().slice(0, 7);
    return {
      d: d.toLocaleDateString("en-IN", { month: "short" }),
      n: periodVisits.filter((v: Visit) => v.date.startsWith(key)).length,
    };
  });
  return (
    <>
      <PageTitle
        eyebrow="REPORTS · FIELD ACTIVITY"
        title="A week of meaningful work."
        sub="A clearer picture of the people, visits and follow-ups you’ve looked after."
        action={
          <div className="report-actions">
            <select value={range} onChange={(e) => setRange(e.target.value)}>
              <option>This week</option>
              <option>This month</option>
              <option>All time</option>
            </select>
            <button className="btn btn-primary" onClick={exportExcel}>
              <Download size={15} /> Download report
            </button>
          </div>
        }
      />
      <div className="report-kpis">
        <div>
          <span>HOUSEHOLD VISITS</span>
          <b>{visits.length}</b>
          <small>saved visit records</small>
        </div>
        <div>
          <span>PEOPLE REACHED</span>
          <b>{new Set(periodVisits.map((v: Visit) => v.person)).size}</b>
          <small>people with visits</small>
        </div>
        <div>
          <span>FOLLOW-UPS KEPT</span>
          <b>{periodVisits.filter((v: Visit) => v.followup).length}</b>
          <small>saved follow-up dates</small>
        </div>
        <div>
          <span>ASSIGNMENTS DONE</span>
          <b>
            {done}
            <small> / {total}</small>
          </b>
          <small>{Math.round((done / total) * 100)}% progress</small>
        </div>
      </div>
      <div className="reports-grid">
        <section className="report-chart-card">
          <div className="panel-head">
            <div>
              <span className="section-kicker">STEADY WORK, DAY BY DAY</span>
              <h2>Household visits</h2>
            </div>
            <span className="chart-legend">
              <i /> Visits
            </span>
          </div>
          <ResponsiveContainer width="100%" height={240}>
            <BarChart
              data={weekly}
              margin={{ top: 10, right: 8, left: -24, bottom: 0 }}
            >
              <CartesianGrid stroke="#edf0f5" vertical={false} />
              <XAxis
                dataKey="d"
                axisLine={false}
                tickLine={false}
                tick={{ fill: "#99a2b1", fontSize: 12 }}
                dy={10}
              />
              <YAxis
                axisLine={false}
                tickLine={false}
                tick={{ fill: "#99a2b1", fontSize: 11 }}
              />
              <Tooltip
                contentStyle={{
                  border: "1px solid #eef0f5",
                  borderRadius: 10,
                  fontSize: 12,
                }}
              />
              <Bar
                dataKey="n"
                name="Household visits"
                fill="#6481e8"
                radius={[5, 5, 1, 1]}
                barSize={22}
              />
            </BarChart>
          </ResponsiveContainer>
        </section>
        <section className="report-chart-card donut-card">
          <div className="panel-head">
            <div>
              <span className="section-kicker">A LOT ALREADY DONE</span>
              <h2>Assignment progress</h2>
            </div>
          </div>
          <div className="donut-wrap">
            <ResponsiveContainer width="100%" height={190}>
              <PieChart>
                <Pie
                  data={[
                    { name: "Completed", value: done },
                    { name: "To do", value: Math.max(1, total - done) },
                  ]}
                  dataKey="value"
                  innerRadius={61}
                  outerRadius={82}
                  paddingAngle={5}
                  stroke="none"
                >
                  <Cell fill="#6884e8" />
                  <Cell fill="#edf0f7" />
                </Pie>
                <Tooltip />
              </PieChart>
            </ResponsiveContainer>
            <div className="donut-label">
              <b>{Math.round((done / total) * 100)}%</b>
              <small>complete</small>
            </div>
          </div>
          <div className="donut-legend">
            <span>
              <i /> Completed <b>{done}</b>
            </span>
            <span>
              <i /> Still to do <b>{total - done}</b>
            </span>
          </div>
        </section>
        <section className="report-chart-card trend-card">
          <div className="panel-head">
            <div>
              <span className="section-kicker">SMALL STEPS ADD UP</span>
              <h2>Monthly visit rhythm</h2>
            </div>
            <span className="chart-legend">
              <i /> Visits
            </span>
          </div>
          <ResponsiveContainer width="100%" height={210}>
            <LineChart
              data={[...monthData]}
              margin={{ top: 18, right: 12, left: -24, bottom: 0 }}
            >
              <CartesianGrid stroke="#edf0f5" vertical={false} />
              <XAxis
                dataKey="d"
                axisLine={false}
                tickLine={false}
                tick={{ fill: "#99a2b1", fontSize: 12 }}
                dy={8}
              />
              <YAxis
                axisLine={false}
                tickLine={false}
                tick={{ fill: "#99a2b1", fontSize: 11 }}
              />
              <Tooltip />
              <Line
                type="monotone"
                dataKey="n"
                name="Visits"
                stroke="#a18ce2"
                strokeWidth={2.5}
                dot={{ fill: "#fff", stroke: "#a18ce2", strokeWidth: 2, r: 4 }}
              />
            </LineChart>
          </ResponsiveContainer>
        </section>
        <section className="report-chart-card category-card">
          <div className="panel-head">
            <div>
              <span className="section-kicker">CARE ACROSS LIFE STAGES</span>
              <h2>Visit categories</h2>
            </div>
          </div>
          {cats.map((c, i) => (
            <div className="category-meter" key={c.name}>
              <div>
                <span>
                  <i style={{ background: colors[i] }} />
                  {c.name}
                </span>
                <b>{c.value}</b>
              </div>
              <div className="progress-line">
                <i
                  style={{
                    width: `${(c.value / Math.max(...cats.map((x) => x.value))) * 100}%`,
                    background: colors[i],
                  }}
                />
              </div>
            </div>
          ))}
        </section>
      </div>
      <section className="report-summary">
        <span className="summary-icon">
          <Stethoscope size={18} />
        </span>
        <div>
          <b>Your work is building continuity.</b>
          <p>
            Each visit and follow-up keeps a little more context within reach
            for the next conversation.
          </p>
        </div>
        <button
          className="text-link"
          onClick={() =>
            notify(
              "Report summary is based on your saved visits and demo activity.",
            )
          }
        >
          About this report <ArrowUpRight size={13} />
        </button>
      </section>
    </>
  );
}
function Learning({ language, setLanguage, notify, recordActivity }: any) {
  const [question, setQuestion] = useState("");
  const [chat, setChat] = useState<{ q: string; a: string }[]>([]);
  const [topic, setTopic] = useState("Maternal health");
  const [progress, setProgress] = useState<string[]>([
    "Household visit basics",
  ]);
  const topics = [
    "Maternal health",
    "Child nutrition",
    "Immunisation",
    "Household visits",
    "Digital register training",
  ];
  const modules = [
    [
      "Maternal health",
      "Antenatal visits · respectful conversations",
      "6 min",
      "3 steps",
    ],
    ["Child nutrition", "Listening and growth monitoring", "8 min", "4 steps"],
    ["Immunisation", "Cards, dates and gentle reminders", "5 min", "3 steps"],
    [
      "Household visit basics",
      "A thoughtful, useful household check-in",
      "4 min",
      "3 steps",
    ],
    [
      "Digital register training",
      "From field note to a saved register",
      "6 min",
      "4 steps",
    ],
  ];
  const ask = (q = question) => {
    if (!q.trim()) return;
    setTopic(
      /nutrition|child/i.test(q)
        ? "Child nutrition"
        : /vaccin|immun/i.test(q)
          ? "Immunisation"
          : /register|excel|digital/i.test(q)
            ? "Digital register training"
            : /household|visit/i.test(q)
              ? "Household visits"
              : "Maternal health",
    );
    const a = mentorReply(q.toLowerCase(), language);
    setChat([...chat, { q, a }]);
    setQuestion("");
  };
  return (
    <>
      <PageTitle
        eyebrow="SAKHI · YOUR FIELDWORK COMPANION"
        title="A little guidance, when you need it."
        sub="Practical learning for the conversations and records that make up your day."
        action={
          <span className="language-chip">
            <Languages size={15} />
            {language}
          </span>
        }
      />
      <div className="mentor-welcome">
        <div className="mentor-orb">
          <Orb size="sm" />
        </div>
        <div>
          <span className="section-kicker">
            HERE WITH YOU · {language.toUpperCase()}
          </span>
          <h2>Small steps. Shared understanding.</h2>
          <p>
            Ask a question, explore a topic, or hear a step-by-step reminder.
            Choose the language that feels comfortable.
          </p>
          <div className="mentor-lang">
            {languages.map((l) => (
              <button
                className={language === l ? "language-active" : ""}
                onClick={() => setLanguage(l)}
                key={l}
              >
                {l}
              </button>
            ))}
          </div>
        </div>
      </div>
      <div className="learning-layout">
        <section className="learning-main">
          <div className="panel-head">
            <div>
              <span className="section-kicker">A FRIENDLY PLACE TO ASK</span>
              <h2>Your conversation with Sakhi</h2>
            </div>
            <span className="chat-status">
              <i className="live-dot" /> Here for you
            </span>
          </div>
          <div className="mentor-chat-area">
            <div className="mentor-greeting">
              <span className="mentor-face">
                <AudioLines size={20} />
              </span>
              <div>
                <small>SAKHI · YOUR FIELDWORK COMPANION</small>
                <p>
                  Namaste. I can help you think through a household visit, a
                  follow-up or a register. What would be useful today?
                </p>
              </div>
            </div>
            {chat.map((x, i) => (
              <React.Fragment key={i}>
                <div className="mentor-user-bubble">{x.q}</div>
                <div className="mentor-greeting">
                  <span className="mentor-face">
                    <AudioLines size={20} />
                  </span>
                  <div>
                    <small>SAKHI · {language.toUpperCase()}</small>
                    <p>{x.a}</p>
                    <button
                      className="speak-reply"
                      onClick={() => speak(x.a, language)}
                    >
                      <Volume2 size={13} /> Listen
                    </button>
                  </div>
                </div>
              </React.Fragment>
            ))}
            <span className="suggested-label">A question to get started</span>
            <div className="mentor-suggestions">
              {[
                "How can I make a maternal health visit feel supportive?",
                "What should I check during a child nutrition visit?",
                "How do I complete today’s register?",
              ].map((x) => (
                <button onClick={() => ask(x)} key={x}>
                  {x}
                  <ArrowRight size={13} />
                </button>
              ))}
            </div>
          </div>
          <div className="mentor-composer">
            <span className="wispr-mark">w</span>
            <input
              value={question}
              onChange={(e) => setQuestion(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && ask()}
              placeholder="Ask Sakhi a question. Dictate with Wispr Flow, too."
            />
            <button
              onClick={() => ask()}
              disabled={!question.trim()}
              aria-label="Send question"
            >
              <Send size={16} />
            </button>
          </div>
          <div className="mentor-safety">
            <ShieldCheck size={14} /> Educational guidance only. Follow official
            local health protocols and supervisor instructions.
          </div>
        </section>
        <aside className="learning-sidebar">
          <div className="learning-progress">
            <div className="panel-head">
              <div>
                <span className="section-kicker">YOUR LEARNING</span>
                <h3>Growing at your pace.</h3>
              </div>
              <span className="learning-mark">
                <BookOpen size={16} />
              </span>
            </div>
            <div className="learning-progress-line">
              <i
                style={{
                  width: `${Math.min((progress.length / 5) * 100, 100)}%`,
                }}
              />
            </div>
            <p>{progress.length} of 5 topics explored</p>
          </div>
          <div className="module-list">
            <span className="section-kicker">QUICK LEARNING MODULES</span>
            {modules.map(([title, desc, time, steps], i) => (
              <button
                key={title}
                className={`module-row ${topic === title ? "module-active" : ""}`}
                onClick={() => {
                  setTopic(title);
                  if (!progress.includes(title)) {
                    setProgress([...progress, title]);
                    recordActivity(
                      `Started Sakhi learning module: ${title}`,
                      "✳",
                    );
                  }
                }}
              >
                <span className={`module-number mn-${i}`}>
                  {progress.includes(title) ? <Check size={13} /> : `0${i + 1}`}
                </span>
                <span>
                  <b>{title}</b>
                  <small>{desc}</small>
                  <i>
                    {time} · {steps}
                  </i>
                </span>
                <ChevronRight size={15} />
              </button>
            ))}
          </div>
          <div className="module-note">
            <Sparkles size={15} />
            <p>
              Sakhi’s learning notes are educational. They aren’t a substitute
              for clinical advice or your local programme guidance.
            </p>
          </div>
        </aside>
      </div>
    </>
  );
}
function History({ activities }: any) {
  const [filter, setFilter] = useState("Everything");
  const [day, setDay] = useState("Any time");
  const seeded = [
    {
      id: "s1",
      what: "Household visit with Sunita Devi",
      when: new Date(Date.now() - 3600000 * 2).toISOString(),
      icon: "♡",
      type: "Visits",
    },
    {
      id: "s2",
      what: "Nutrition register updated for Lakshmi Rao",
      when: new Date(Date.now() - 3600000 * 5).toISOString(),
      icon: "✓",
      type: "Registers",
    },
    {
      id: "s3",
      what: "Checked today’s child immunisation assignment",
      when: new Date(Date.now() - 86400000).toISOString(),
      icon: "⌂",
      type: "Assignments",
    },
    {
      id: "s4",
      what: "Sakhi learning · Household visit basics",
      when: new Date(Date.now() - 86400000 * 2).toISOString(),
      icon: "✳",
      type: "Learning",
    },
  ];
  const all = [
    ...activities.map((a: any) => ({
      ...a,
      type: /visit/i.test(a.what)
        ? "Visits"
        : /register|excel|csv|pdf/i.test(a.what)
          ? "Registers"
          : /assignment/i.test(a.what)
            ? "Assignments"
            : "Learning",
    })),
    ...seeded,
  ];
  const filtered = all
    .filter((x: any) => filter === "Everything" || x.type === filter)
    .filter(
      (x: any) =>
        day === "Any time" ||
        (day === "Today" &&
          Date.now() - new Date(x.when).getTime() < 86400000) ||
        (day === "This week" &&
          Date.now() - new Date(x.when).getTime() < 604800000),
    );
  const groups = filtered.reduce((a: any, x: any) => {
    const k = new Date(x.when).toLocaleDateString("en-IN", {
      weekday: "long",
      day: "numeric",
      month: "long",
    });
    (a[k] ??= []).push(x);
    return a;
  }, {});
  return (
    <>
      <PageTitle
        eyebrow="A QUIET RECORD OF PROGRESS"
        title="The things you’ve taken care of."
        sub="A connected history of your visits, notes, learning and reports."
      />
      <div className="history-toolbar">
        <span>{filtered.length} activities</span>
        <select value={filter} onChange={(e) => setFilter(e.target.value)}>
          {["Everything", "Visits", "Registers", "Assignments", "Learning"].map(
            (x) => (
              <option key={x}>{x}</option>
            ),
          )}
        </select>
        <select value={day} onChange={(e) => setDay(e.target.value)}>
          {["Any time", "Today", "This week"].map((x) => (
            <option key={x}>{x}</option>
          ))}
        </select>
      </div>
      <div className="history-stream">
        {Object.entries(groups).map(([date, items]: any) => (
          <section key={date} className="history-day">
            <span className="history-date">{date}</span>
            <div className="history-events">
              {items.map((x: any, i: number) => (
                <div className="history-event" key={x.id}>
                  <span className={`history-icon hi-${i % 4}`}>{x.icon}</span>
                  <div>
                    <b>{x.what}</b>
                    <small>
                      {new Date(x.when).toLocaleTimeString("en-IN", {
                        hour: "numeric",
                        minute: "2-digit",
                      })}{" "}
                      · {x.type}
                    </small>
                  </div>
                  <span className="history-type">{x.type}</span>
                </div>
              ))}
            </div>
          </section>
        ))}
      </div>
      {filtered.length === 0 && (
        <Empty
          title="A fresh page"
          text="New visits, registers and learning will appear here as they happen."
        />
      )}
      <div className="history-foot">
        <ShieldCheck size={14} /> Your activity history is stored on this
        device.
      </div>
    </>
  );
}
function SettingsPage({
  session,
  signOut,
  language,
  setLanguage,
  notify,
}: any) {
  const [tab, setTab] = useState("Profile");
  const [setup, setSetup] = useState(false);
  return (
    <>
      <PageTitle
        eyebrow="YOUR SPACE · YOUR PREFERENCES"
        title="Settings that feel like yours."
        sub="A few small details to make your workspace more comfortable."
      />
      <div className="settings-layout">
        <nav className="settings-nav">
          {[
            "Profile",
            "Voice & language",
            "Privacy & data",
            "About SwarRegister",
          ].map((x) => (
            <button
              className={tab === x ? "settings-active" : ""}
              onClick={() => setTab(x)}
              key={x}
            >
              {x}
              <ChevronRight size={14} />
            </button>
          ))}
        </nav>
        <section className="settings-content">
          {tab === "Profile" && (
            <>
              <span className="section-kicker">YOUR PROFILE</span>
              <h2>A familiar starting point.</h2>
              <p>Demo profile details for this device.</p>
              <div className="settings-profile">
                <span className="avatar avatar-large">P</span>
                <div>
                  <b>{session.name}</b>
                  <small>{session.role}</small>
                </div>
                <span className="demo-badge">DEMO PROFILE</span>
              </div>
              <div className="setting-item">
                <div>
                  <b>Assigned health centre</b>
                  <small>Your current fieldwork location</small>
                </div>
                <span>{session.place}</span>
              </div>
              <div className="setting-item">
                <div>
                  <b>Role</b>
                  <small>Shown in your workspace</small>
                </div>
                <span>{session.role}</span>
              </div>
              <button className="btn btn-outline signout-btn" onClick={signOut}>
                <LogOut size={15} /> Sign out of this device
              </button>
            </>
          )}
          {tab === "Voice & language" && (
            <>
              <span className="section-kicker">
                SPEAK IN THE WAY THAT FEELS RIGHT
              </span>
              <h2>Voice & language</h2>
              <p>
                Choose a language for the assistant and Sakhi voice responses.
                Available voices depend on your browser and device.
              </p>
              <div className="setting-item">
                <div>
                  <b>Preferred language</b>
                  <small>Used for Sakhi replies and spoken playback</small>
                </div>
                <select
                  value={language}
                  onChange={(e) => setLanguage(e.target.value)}
                >
                  {languages.map((x) => (
                    <option key={x}>{x}</option>
                  ))}
                </select>
              </div>
              <div className="setting-guide">
                <span className="wispr-mark">w</span>
                <div>
                  <b>Using Wispr Flow</b>
                  <p>
                    Set your preferred language and shortcut in Wispr Flow.
                    Focus any narration field in SwarRegister and use your
                    shortcut to dictate. Dictation support depends on your Wispr
                    Flow setup.
                  </p>
                  <button
                    className="text-link"
                    onClick={() => setSetup(!setup)}
                  >
                    View quick setup <ArrowRight size={13} />
                  </button>
                  {setup && (
                    <ol>
                      <li>Open Wispr Flow on your device.</li>
                      <li>
                        Choose the language you plan to speak and your keyboard
                        shortcut.
                      </li>
                      <li>
                        Focus a SwarRegister note field, activate the shortcut,
                        and speak.
                      </li>
                      <li>Review the dictated text before saving anything.</li>
                    </ol>
                  )}
                </div>
              </div>
              <div className="setting-item">
                <div>
                  <b>Browser voice commands</b>
                  <small>
                    Optional microphone input when supported by your browser
                  </small>
                </div>
                <span className="status-pill status-pending">
                  Permission requested when used
                </span>
              </div>
              <button
                className="btn btn-outline"
                onClick={() =>
                  speak(
                    "Your voice matters. Speak naturally and review every detail.",
                    "" + language,
                  )
                }
              >
                <Volume2 size={15} /> Preview spoken response
              </button>
            </>
          )}
          {tab === "Privacy & data" && (
            <>
              <span className="section-kicker">A LITTLE CLARITY</span>
              <h2>Your notes stay close.</h2>
              <p>
                The demo is local-first. Here’s what that means in practice.
              </p>
              {[
                [
                  "Browser storage",
                  "Your records, task progress, and profile are stored in browser local storage on this device.",
                ],
                [
                  "Photos",
                  "Photos you attach stay in your local visit record. They are not sent to any AI service by this demo.",
                ],
                [
                  "Wispr Flow",
                  "Dictation follows the settings you choose in the Wispr Flow application. This app does not claim a direct API integration.",
                ],
                [
                  "Sakhi and health guidance",
                  "Sakhi uses an offline demonstration response engine. Content is general education; follow local protocols and supervisor instructions.",
                ],
              ].map((x) => (
                <div className="setting-info" key={x[0]}>
                  <ShieldCheck size={16} />
                  <div>
                    <b>{x[0]}</b>
                    <p>{x[1]}</p>
                  </div>
                </div>
              ))}
              <button
                className="btn btn-outline"
                onClick={() => {
                  if (
                    confirm(
                      "This will remove demo profile, saved visits, tasks, and activity from this browser. Continue?",
                    )
                  ) {
                    localStorage.clear();
                    location.reload();
                  }
                }}
              >
                <X size={15} /> Clear demo data
              </button>
            </>
          )}
          {tab === "About SwarRegister" && (
            <>
              <span className="section-kicker">
                VOICE FIRST · WORK SIMPLIFIED · PEOPLE CONNECTED
              </span>
              <h2>A little more room to care.</h2>
              <p>
                SwarRegister is a voice-first community fieldwork demonstration
                built for the Scaler × Wispr Flow Hackathon 2026.
              </p>
              <div className="about-brand">
                <div className="brand-mark">
                  <AudioLines size={19} />
                </div>
                <b>SwarRegister</b>
                <span>Version 1.0 · Hackathon demo</span>
              </div>
              <div className="setting-info">
                <CircleHelp size={16} />
                <div>
                  <b>Designed around real workflows</b>
                  <p>
                    Dictate with Wispr Flow, review and save field visits,
                    manage assignments and download a genuine Excel register.
                  </p>
                </div>
              </div>
              <div className="setting-info">
                <ShieldCheck size={16} />
                <div>
                  <b>Not a government or medical product</b>
                  <p>
                    This prototype is not government-approved, medically
                    certified, or intended for production health records.
                  </p>
                </div>
              </div>
            </>
          )}
        </section>
      </div>
    </>
  );
}

export default App;
