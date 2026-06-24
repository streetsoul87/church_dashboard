import { useState, useEffect, useRef, useMemo } from "react";
import {
  Activity, Calendar, Clock, Users, Utensils, Bed, Bus, Megaphone, Phone,
  BarChart3, Settings, ClipboardList, Grid3x3, Download, Plus, Trash2,
  Pencil, X, Check, MapPin, Pin, Search, LayoutDashboard, Shield, Radio,
  ChevronLeft, ChevronRight, AlertCircle, Filter, CheckCircle2, Circle, UserCog
} from "lucide-react";
import {
  BarChart, Bar, AreaChart, Area, XAxis, YAxis, Tooltip, ResponsiveContainer,
  Cell, CartesianGrid, PieChart, Pie
} from "recharts";
import * as XLSX from "xlsx";

/* ============================ TOKENS ============================ */
const C = {
  bg: "#EEF1F6", surface: "#FFFFFF", alt: "#F8FAFC",
  ink: "#0F172A", sub: "#64748B", faint: "#94A3B8", line: "#E2E8F0",
  primary: "#4F46E5", primaryDeep: "#312E81", primarySoft: "#EEF2FF",
  live: "#F97316", liveSoft: "#FFF7ED",
  ok: "#10B981", okSoft: "#ECFDF5", warn: "#F59E0B", danger: "#EF4444",
};
const TEAM_COLORS = [
  { bg: "#4F46E5", fg: "#3730A3", soft: "#EEF2FF" },
  { bg: "#8B5CF6", fg: "#6D28D9", soft: "#F5F3FF" },
  { bg: "#10B981", fg: "#047857", soft: "#ECFDF5" },
  { bg: "#F43F5E", fg: "#BE123C", soft: "#FFF1F2" },
  { bg: "#06B6D4", fg: "#0E7490", soft: "#ECFEFF" },
  { bg: "#F59E0B", fg: "#B45309", soft: "#FFFBEB" },
  { bg: "#64748B", fg: "#475569", soft: "#F1F5F9" },
];
const TYPE_META = {
  meal: { label: "식사", c: "#F59E0B", soft: "#FFFBEB" },
  program: { label: "프로그램", c: "#4F46E5", soft: "#EEF2FF" },
  worship: { label: "집회", c: "#F43F5E", soft: "#FFF1F2" },
  rest: { label: "휴식", c: "#64748B", soft: "#F1F5F9" },
  free: { label: "자유", c: "#10B981", soft: "#ECFDF5" },
};
const pad = (n) => String(n).padStart(2, "0");
const uid = () => Math.random().toString(36).slice(2, 9);

/* ============================ TIME MODEL ============================ */
const DEFAULT_CONFIG = {
  name: "고등부 여름수련회",
  subtitle: "오늘보다 더 좋은 내일",
  days: ["목", "금", "토"],
  weekdays: [4, 5, 6],
  startDayIdx: 0, startHour: 12,
  endDayIdx: 2, endHour: 12,
  adminPassword: "1234",
};
function buildSlots(cfg) {
  const slots = []; let gi = 0;
  for (let d = cfg.startDayIdx; d <= cfg.endDayIdx; d++) {
    const hs = d === cfg.startDayIdx ? cfg.startHour : 0;
    const he = d === cfg.endDayIdx ? cfg.endHour : 24;
    for (let h = hs; h < he; h++) {
      slots.push({ key: `${d}-${h}`, gi: gi++, dayIdx: d, hour: h, dayLabel: cfg.days[d], label: `${cfg.days[d]} ${pad(h)}:00` });
    }
  }
  return slots;
}
function summarize(keys, slots) {
  const set = new Set(keys);
  const present = slots.filter((s) => set.has(s.key));
  const ranges = []; let run = null;
  for (const s of present) {
    if (run && s.dayIdx === run.dayIdx && s.hour === run.endHour) run.endHour = s.hour + 1;
    else { if (run) ranges.push(run); run = { dayLabel: s.dayLabel, startHour: s.hour, endHour: s.hour + 1 }; }
  }
  if (run) ranges.push(run);
  return ranges.map((r) => `${r.dayLabel} ${pad(r.startHour)}:00~${pad(r.endHour)}:00`);
}

/* ============================ DEMO DATA ============================ */
function seed() {
  const teams = [
    { id: "t1", name: "운영팀", color: 0 }, { id: "t2", name: "프로그램팀", color: 1 },
    { id: "t3", name: "GBS팀", color: 2 }, { id: "t4", name: "찬양팀", color: 3 },
    { id: "t5", name: "미디어팀", color: 4 }, { id: "t6", name: "환대팀", color: 5 },
  ];
  const P = (name, role, teamIds, opt = {}) => ({ id: uid(), name, role, teamIds, phone: opt.phone || "", isLeader: !!opt.leader, leaderRole: opt.leaderRole || "", notes: opt.notes || "", dietary: opt.dietary || "" });
  const participants = [
    P("김요셉", "admin", ["t1"], { leader: true, leaderRole: "총괄 디렉터", phone: "010-1234-5678" }),
    P("이은혜", "teacher", ["t2"], { leader: true, leaderRole: "프로그램 리더", phone: "010-2222-1111" }),
    P("박지훈", "teacher", ["t3"], { leader: true, leaderRole: "GBS 리더", phone: "010-3333-2222" }),
    P("최서연", "teacher", ["t4"], { leader: true, leaderRole: "찬양 인도", phone: "010-4444-3333" }),
    P("정민수", "teacher", ["t5"], { phone: "010-5555-4444", notes: "금요일 오후 합류" }),
    P("한지영", "teacher", ["t6"], { leader: true, leaderRole: "환대 리더", phone: "010-6666-5555" }),
    P("강도현", "teacher", ["t1", "t5"], { notes: "차량 운전 가능" }),
    P("윤채원", "student", ["t3"], { dietary: "땅콩 알레르기" }),
    P("임시우", "student", ["t2"]), P("오하준", "student", ["t4"]),
    P("배수빈", "student", ["t3"]), P("신예준", "student", ["t2"]),
    P("문아린", "student", ["t6"], { dietary: "채식" }), P("조유나", "student", ["t3"]),
    P("권태민", "student", ["t4"]), P("홍지아", "student", ["t6"]),
    P("서준호", "student", ["t5"]), P("나하은", "student", ["t3"]),
  ];
  const cfg = DEFAULT_CONFIG;
  const slots = buildSlots(cfg);
  const allKeys = slots.map((s) => s.key);
  const availability = {};
  participants.forEach((p) => { if (p.role === "student") availability[p.id] = allKeys; });
  // teachers: partial with gaps
  const range = (d, h1, h2) => { const out = []; for (let h = h1; h < h2; h++) out.push(`${d}-${h}`); return out; };
  availability[participants[0].id] = allKeys;
  availability[participants[1].id] = [...range(0, 12, 24), ...range(1, 0, 24), ...range(2, 0, 12)];
  availability[participants[2].id] = [...range(0, 14, 24), ...range(1, 0, 24), ...range(2, 0, 12)];
  availability[participants[3].id] = [...range(0, 12, 24), ...range(1, 0, 24), ...range(2, 0, 10)];
  availability[participants[4].id] = [...range(1, 13, 24), ...range(2, 0, 12)]; // 금 오후 합류
  availability[participants[5].id] = allKeys;
  availability[participants[6].id] = [...range(0, 12, 22), ...range(1, 7, 24), ...range(2, 0, 12)];

  const S = (dayIdx, sh, eh, title, type, teamId) => ({ id: uid(), dayIdx, startHour: sh, endHour: eh, title, type, teamId: teamId || "" });
  const schedule = [
    S(0, 12, 13, "점심", "meal", "t6"), S(0, 13, 14, "오리엔테이션", "program", "t1"),
    S(0, 14, 16, "레크리에이션", "program", "t2"), S(0, 16, 17, "휴식", "rest"),
    S(0, 17, 18, "GBS 모임 1", "program", "t3"), S(0, 18, 19, "저녁", "meal", "t6"),
    S(0, 19, 20, "자유시간", "free"), S(0, 20, 22, "저녁집회", "worship", "t4"),
    S(0, 22, 23, "팀별 모임", "program", "t1"),
    S(1, 7, 8, "기상·QT", "program"), S(1, 8, 9, "아침", "meal", "t6"),
    S(1, 9, 10, "오전집회", "worship", "t4"), S(1, 10, 12, "GBS 모임 2", "program", "t3"),
    S(1, 12, 13, "점심", "meal", "t6"), S(1, 13, 15, "야외 활동", "program", "t2"),
    S(1, 15, 17, "자유시간", "free"), S(1, 17, 18, "저녁", "meal", "t6"),
    S(1, 18, 19, "집회 준비", "program", "t5"), S(1, 19, 22, "은혜의 밤", "worship", "t4"),
    S(1, 22, 23, "조별 나눔", "program", "t3"),
    S(2, 7, 8, "기상·QT", "program"), S(2, 8, 9, "아침", "meal", "t6"),
    S(2, 9, 10, "파송집회", "worship", "t4"), S(2, 10, 11, "정리·청소", "program", "t1"),
    S(2, 11, 12, "해산", "program"),
  ];
  const stud = participants.filter((p) => p.role === "student").map((p) => p.id);
  const rooms = [
    { id: uid(), name: "남학생방 A", capacity: 6, occupantIds: stud.slice(0, 3) },
    { id: uid(), name: "여학생방 A", capacity: 6, occupantIds: stud.slice(3, 7) },
    { id: uid(), name: "혼성 정리방", capacity: 4, occupantIds: stud.slice(7) },
    { id: uid(), name: "교사방", capacity: 4, occupantIds: participants.filter((p) => p.role !== "student").slice(0, 4).map((p) => p.id) },
  ];
  const transport = [
    { id: uid(), name: "1호차 (45인승 버스)", driver: "전세버스", departDay: 0, departHour: 9, capacity: 45, occupantIds: participants.slice(0, 10).map((p) => p.id) },
    { id: uid(), name: "2호차 (강도현 카니발)", driver: "강도현", departDay: 0, departHour: 10, capacity: 7, occupantIds: participants.slice(10).map((p) => p.id) },
  ];
  const tasks = {
    t1: [{ id: uid(), text: "현수막·안내판 설치", done: true }, { id: uid(), text: "비상연락망 점검", done: false }, { id: uid(), text: "구급함 확인", done: false }],
    t2: [{ id: uid(), text: "레크리에이션 PPT", done: true }, { id: uid(), text: "상품 준비", done: false }, { id: uid(), text: "음향 점검", done: false }],
    t4: [{ id: uid(), text: "찬양 콘티 확정", done: true }, { id: uid(), text: "마이크 세팅", done: false }, { id: uid(), text: "리허설", done: false }],
    t5: [{ id: uid(), text: "집회 영상 점검", done: false }, { id: uid(), text: "가사 슬라이드", done: false }],
    t6: [{ id: uid(), text: "간식 구입", done: true }, { id: uid(), text: "식수 준비", done: false }],
  };
  const announcements = [
    { id: uid(), text: "소등은 밤 11시입니다. 각 방 인솔교사 확인 부탁드려요.", ts: Date.now() - 3600000, pinned: true },
    { id: uid(), text: "금요일 야외활동은 우천 시 실내 체육관으로 변경됩니다.", ts: Date.now() - 7200000, pinned: false },
  ];
  return { config: cfg, teams, participants, availability, schedule, rooms, transport, tasks, announcements };
}

/* ============================ STORAGE ============================ */
const HAS = typeof window !== "undefined" && window.storage;
const K = {
  config: "retreat:config", teams: "retreat:teams", participants: "retreat:participants",
  availability: "retreat:availability", schedule: "retreat:schedule", rooms: "retreat:rooms",
  transport: "retreat:transport", tasks: "retreat:tasks", announcements: "retreat:announcements",
};
async function loadKey(key, def) {
  if (!HAS) return def;
  try { const r = await window.storage.get(key, true); return r ? JSON.parse(r.value) : def; }
  catch { return def; }
}
function saveKey(key, val) { if (HAS) window.storage.set(key, JSON.stringify(val), true).catch(() => {}); }

/* ============================ UI PRIMITIVES ============================ */
const card = { background: C.surface, borderRadius: 16, border: `1px solid ${C.line}`, boxShadow: "0 1px 2px rgba(15,23,42,.04)" };
function Badge({ children, bg, fg, style }) {
  return <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12, fontWeight: 700, padding: "3px 9px", borderRadius: 999, background: bg, color: fg, ...style }}>{children}</span>;
}
function Btn({ children, onClick, variant = "primary", size = "md", style, title }) {
  const base = { display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 6, border: "none", borderRadius: 11, cursor: "pointer", fontWeight: 700, fontFamily: "inherit", transition: "filter .15s, transform .05s" };
  const sizes = { sm: { fontSize: 12.5, padding: "6px 11px" }, md: { fontSize: 13.5, padding: "9px 15px" } };
  const variants = {
    primary: { background: C.primary, color: "#fff" },
    dark: { background: C.primaryDeep, color: "#fff" },
    live: { background: C.live, color: "#fff" },
    ghost: { background: C.alt, color: C.ink, border: `1px solid ${C.line}` },
    danger: { background: "#FEF2F2", color: C.danger, border: "1px solid #FECACA" },
  };
  return <button title={title} onClick={onClick} style={{ ...base, ...sizes[size], ...variants[variant], ...style }}
    onMouseDown={(e) => (e.currentTarget.style.transform = "scale(.97)")}
    onMouseUp={(e) => (e.currentTarget.style.transform = "scale(1)")}
    onMouseLeave={(e) => (e.currentTarget.style.transform = "scale(1)")}>{children}</button>;
}
function Modal({ open, onClose, title, children, wide }) {
  if (!open) return null;
  return (
    <div onClick={onClose} style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,.45)", zIndex: 100, display: "flex", alignItems: "flex-end", justifyContent: "center", padding: 0 }}>
      <div onClick={(e) => e.stopPropagation()} style={{ background: C.surface, borderRadius: "18px 18px 0 0", width: "100%", maxWidth: wide ? 640 : 480, maxHeight: "90vh", overflow: "auto", animation: "slideUp .22s ease" }}>
        <div style={{ position: "sticky", top: 0, background: C.surface, display: "flex", alignItems: "center", justifyContent: "space-between", padding: "16px 18px", borderBottom: `1px solid ${C.line}`, zIndex: 1 }}>
          <strong style={{ fontSize: 16, color: C.ink }}>{title}</strong>
          <button onClick={onClose} style={{ border: "none", background: C.alt, borderRadius: 9, width: 32, height: 32, cursor: "pointer", display: "grid", placeItems: "center" }}><X size={17} color={C.sub} /></button>
        </div>
        <div style={{ padding: 18 }}>{children}</div>
      </div>
    </div>
  );
}
function Field({ label, children }) {
  return <label style={{ display: "block", marginBottom: 13 }}>
    <span style={{ display: "block", fontSize: 12.5, fontWeight: 700, color: C.sub, marginBottom: 6 }}>{label}</span>
    {children}
  </label>;
}
const inputStyle = { width: "100%", boxSizing: "border-box", padding: "10px 12px", borderRadius: 10, border: `1px solid ${C.line}`, fontSize: 14, fontFamily: "inherit", background: C.alt, color: C.ink, outline: "none" };
function TextInput(props) { return <input {...props} style={{ ...inputStyle, ...props.style }} />; }
function Select({ children, ...p }) { return <select {...p} style={{ ...inputStyle, ...p.style }}>{children}</select>; }
function Empty({ icon: Icon, title, sub }) {
  return <div style={{ textAlign: "center", padding: "44px 20px", color: C.faint }}>
    <Icon size={34} style={{ marginBottom: 10, opacity: .5 }} />
    <div style={{ fontWeight: 700, color: C.sub, marginBottom: 4 }}>{title}</div>
    {sub && <div style={{ fontSize: 13 }}>{sub}</div>}
  </div>;
}

/* ============================ APP ============================ */
export default function App() {
  const [config, setConfig] = useState(DEFAULT_CONFIG);
  const [teams, setTeams] = useState([]);
  const [participants, setParticipants] = useState([]);
  const [availability, setAvailability] = useState({});
  const [schedule, setSchedule] = useState([]);
  const [rooms, setRooms] = useState([]);
  const [transport, setTransport] = useState([]);
  const [tasks, setTasks] = useState({});
  const [announcements, setAnnouncements] = useState([]);
  const [loaded, setLoaded] = useState(false);

  const [view, setView] = useState("home");
  const [role, setRole] = useState("teacher");
  const [meId, setMeId] = useState(null);
  const [width, setWidth] = useState(typeof window !== "undefined" ? window.innerWidth : 1200);
  const isMobile = width < 860;

  /* ---- load ---- */
  useEffect(() => {
    (async () => {
      const cfg = await loadKey(K.config, null);
      if (!cfg) {
        const s = seed();
        setConfig(s.config); setTeams(s.teams); setParticipants(s.participants);
        setAvailability(s.availability); setSchedule(s.schedule); setRooms(s.rooms);
        setTransport(s.transport); setTasks(s.tasks); setAnnouncements(s.announcements);
        saveKey(K.config, s.config); saveKey(K.teams, s.teams); saveKey(K.participants, s.participants);
        saveKey(K.availability, s.availability); saveKey(K.schedule, s.schedule); saveKey(K.rooms, s.rooms);
        saveKey(K.transport, s.transport); saveKey(K.tasks, s.tasks); saveKey(K.announcements, s.announcements);
        setMeId(s.participants[0].id);
      } else {
        setConfig(cfg);
        setTeams(await loadKey(K.teams, []));
        const ps = await loadKey(K.participants, []); setParticipants(ps);
        setAvailability(await loadKey(K.availability, {}));
        setSchedule(await loadKey(K.schedule, []));
        setRooms(await loadKey(K.rooms, []));
        setTransport(await loadKey(K.transport, []));
        setTasks(await loadKey(K.tasks, {}));
        setAnnouncements(await loadKey(K.announcements, []));
        if (ps[0]) setMeId(ps[0].id);
      }
      setLoaded(true);
    })();
  }, []);
  useEffect(() => { const r = () => setWidth(window.innerWidth); window.addEventListener("resize", r); return () => window.removeEventListener("resize", r); }, []);

  /* ---- persisting setters ---- */
  const upd = {
    config: (v) => { setConfig(v); saveKey(K.config, v); },
    teams: (v) => { setTeams(v); saveKey(K.teams, v); },
    participants: (v) => { setParticipants(v); saveKey(K.participants, v); },
    availability: (v) => { setAvailability(v); saveKey(K.availability, v); },
    schedule: (v) => { setSchedule(v); saveKey(K.schedule, v); },
    rooms: (v) => { setRooms(v); saveKey(K.rooms, v); },
    transport: (v) => { setTransport(v); saveKey(K.transport, v); },
    tasks: (v) => { setTasks(v); saveKey(K.tasks, v); },
    announcements: (v) => { setAnnouncements(v); saveKey(K.announcements, v); },
  };

  /* ---- derived ---- */
  const slots = useMemo(() => buildSlots(config), [config]);
  const allKeys = useMemo(() => slots.map((s) => s.key), [slots]);
  const teamById = useMemo(() => Object.fromEntries(teams.map((t) => [t.id, t])), [teams]);
  const tcolor = (t) => TEAM_COLORS[(t?.color ?? 6) % TEAM_COLORS.length];
  const getAvail = (p) => availability[p.id] ?? (p.role === "student" ? allKeys : []);
  const getSet = (p) => new Set(getAvail(p));

  const slotCounts = useMemo(() => {
    const m = {};
    for (const s of slots) m[s.key] = participants.reduce((a, p) => a + (getSet(p).has(s.key) ? 1 : 0), 0);
    return m;
  }, [slots, participants, availability]);

  const presenceAt = (key) => participants.filter((p) => getSet(p).has(key));
  const programAt = (dayIdx, hour) => schedule.find((s) => s.dayIdx === dayIdx && s.startHour <= hour && hour < s.endHour);

  /* ---- live clock ---- */
  const initIdx = Math.min(slots.findIndex((s) => s.key === "0-20"), slots.length - 1);
  const [nowIdx, setNowIdx] = useState(0);
  const [liveMode, setLiveMode] = useState(true);
  useEffect(() => { if (slots.length && nowIdx === 0) setNowIdx(initIdx >= 0 ? initIdx : 0); }, [slots]);
  useEffect(() => {
    const tick = () => {
      if (!liveMode || !slots.length) return;
      const d = new Date();
      const di = config.weekdays.indexOf(d.getDay());
      if (di >= 0) {
        const found = slots.findIndex((s) => s.dayIdx === di && s.hour === d.getHours());
        if (found >= 0) { setNowIdx(found); return; }
      }
    };
    tick(); const t = setInterval(tick, 30000); return () => clearInterval(t);
  }, [liveMode, slots, config]);
  const nowSlot = slots[nowIdx] || slots[0];

  const canEdit = role === "admin";
  const me = participants.find((p) => p.id === meId);

  if (!loaded) return <div style={{ display: "grid", placeItems: "center", height: 400, color: C.sub, fontFamily: "system-ui" }}><Radio className="pulse" /> 불러오는 중…</div>;

  const ctx = {
    config, teams, participants, availability, schedule, rooms, transport, tasks, announcements,
    upd, slots, allKeys, teamById, tcolor, getAvail, getSet, slotCounts, presenceAt, programAt,
    nowSlot, nowIdx, setNowIdx, liveMode, setLiveMode, canEdit, role, me, meId, isMobile, setView,
  };

  const NAV = [
    { id: "home", label: "현황", icon: Activity },
    { id: "schedule", label: "일정", icon: Calendar },
    { id: "avail", label: "가용시간", icon: Grid3x3 },
    { id: "dash", label: "대시보드", icon: LayoutDashboard },
    { id: "meals", label: "식사", icon: Utensils },
    { id: "people", label: "참가자", icon: Users },
    { id: "teams", label: "팀·업무", icon: ClipboardList },
    { id: "rooms", label: "방·차량", icon: Bed },
    { id: "notice", label: "공지", icon: Megaphone },
    { id: "contacts", label: "연락처", icon: Phone },
    { id: "stats", label: "통계", icon: BarChart3 },
    { id: "settings", label: "설정", icon: Settings },
  ];

  return (
    <div style={{ fontFamily: "system-ui, -apple-system, 'Apple SD Gothic Neo', sans-serif", background: C.bg, color: C.ink, minHeight: 600, display: "flex", flexDirection: isMobile ? "column" : "row" }}>
      <style>{`
        @keyframes slideUp{from{transform:translateY(24px);opacity:.6}to{transform:translateY(0);opacity:1}}
        @keyframes pulse{0%,100%{opacity:1}50%{opacity:.35}}
        @keyframes ring{0%{box-shadow:0 0 0 0 rgba(249,115,22,.5)}70%{box-shadow:0 0 0 9px rgba(249,115,22,0)}100%{box-shadow:0 0 0 0 rgba(249,115,22,0)}}
        .pulse{animation:pulse 1.4s ease-in-out infinite}
        .livedot{animation:ring 1.8s ease-out infinite}
        *::-webkit-scrollbar{height:7px;width:7px}*::-webkit-scrollbar-thumb{background:#CBD5E1;border-radius:9px}
        @media print{.no-print{display:none!important}}
      `}</style>

      {/* ---------- SIDEBAR (desktop) ---------- */}
      {!isMobile && (
        <aside className="no-print" style={{ width: 232, background: C.surface, borderRight: `1px solid ${C.line}`, padding: 14, position: "sticky", top: 0, height: "100vh", overflow: "auto", flexShrink: 0 }}>
          <Brand config={config} />
          <RoleSwitch ctx={ctx} setRole={setRole} setMeId={setMeId} />
          <nav style={{ marginTop: 14, display: "flex", flexDirection: "column", gap: 2 }}>
            {NAV.map((n) => {
              const on = view === n.id;
              return <button key={n.id} onClick={() => setView(n.id)} style={{ display: "flex", alignItems: "center", gap: 11, padding: "10px 12px", border: "none", borderRadius: 11, cursor: "pointer", background: on ? C.primarySoft : "transparent", color: on ? C.primary : C.sub, fontWeight: on ? 800 : 600, fontSize: 14, fontFamily: "inherit", textAlign: "left" }}>
                <n.icon size={18} /> {n.label}
              </button>;
            })}
          </nav>
        </aside>
      )}

      <main style={{ flex: 1, minWidth: 0, paddingBottom: isMobile ? 76 : 0 }}>
        {/* live strip */}
        <LiveStrip ctx={ctx} />
        {isMobile && <div className="no-print" style={{ padding: "10px 14px 0", display: "flex", gap: 8 }}><RoleSwitch ctx={ctx} setRole={setRole} setMeId={setMeId} compact /></div>}
        <div style={{ padding: isMobile ? "14px 14px 0" : "20px 26px" }}>
          {view === "home" && <HomeView ctx={ctx} />}
          {view === "schedule" && <ScheduleView ctx={ctx} />}
          {view === "avail" && <AvailView ctx={ctx} />}
          {view === "dash" && <DashView ctx={ctx} />}
          {view === "meals" && <MealsView ctx={ctx} />}
          {view === "people" && <PeopleView ctx={ctx} />}
          {view === "teams" && <TeamsView ctx={ctx} />}
          {view === "rooms" && <RoomsView ctx={ctx} />}
          {view === "notice" && <NoticeView ctx={ctx} />}
          {view === "contacts" && <ContactsView ctx={ctx} />}
          {view === "stats" && <StatsView ctx={ctx} />}
          {view === "settings" && <SettingsView ctx={ctx} setRole={setRole} />}
        </div>
      </main>

      {/* ---------- BOTTOM NAV (mobile) ---------- */}
      {isMobile && (
        <nav className="no-print" style={{ position: "fixed", bottom: 0, left: 0, right: 0, background: C.surface, borderTop: `1px solid ${C.line}`, display: "flex", overflowX: "auto", padding: "8px 6px", gap: 2, zIndex: 50, boxShadow: "0 -2px 10px rgba(15,23,42,.05)" }}>
          {NAV.map((n) => {
            const on = view === n.id;
            return <button key={n.id} onClick={() => setView(n.id)} style={{ flex: "0 0 auto", display: "flex", flexDirection: "column", alignItems: "center", gap: 3, padding: "4px 11px", border: "none", background: "transparent", color: on ? C.primary : C.faint, cursor: "pointer", fontFamily: "inherit" }}>
              <n.icon size={20} /><span style={{ fontSize: 10.5, fontWeight: on ? 800 : 600 }}>{n.label}</span>
            </button>;
          })}
        </nav>
      )}
    </div>
  );
}

/* ============================ HEADER PIECES ============================ */
function Brand({ config }) {
  return <div style={{ padding: "4px 6px 12px" }}>
    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <div style={{ width: 30, height: 30, borderRadius: 9, background: `linear-gradient(135deg,${C.primary},${C.primaryDeep})`, display: "grid", placeItems: "center" }}><Radio size={17} color="#fff" /></div>
      <div><div style={{ fontSize: 14.5, fontWeight: 900, lineHeight: 1.1 }}>{config.name}</div><div style={{ fontSize: 11, color: C.faint, fontWeight: 600 }}>운영 상황실</div></div>
    </div>
  </div>;
}
function RoleSwitch({ ctx, setRole, setMeId, compact }) {
  const { role, participants, me, config } = ctx;
  const [pw, setPw] = useState(false);
  const roles = [{ k: "admin", l: "관리자", i: Shield }, { k: "teacher", l: "교사", i: UserCog }, { k: "student", l: "학생", i: Users }];
  const pick = (k) => { if (k === "admin") { const v = prompt("관리자 비밀번호"); if (v === config.adminPassword) setRole("admin"); else if (v !== null) alert("비밀번호가 올바르지 않습니다."); } else setRole(k); };
  return <div style={{ display: "flex", gap: compact ? 8 : 6, flexDirection: compact ? "row" : "column", flex: 1 }}>
    <div style={{ display: "flex", gap: 4, background: C.alt, padding: 3, borderRadius: 11, flex: compact ? "0 0 auto" : "none" }}>
      {roles.map((r) => { const on = role === r.k; return <button key={r.k} onClick={() => pick(r.k)} style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 4, padding: "6px 8px", border: "none", borderRadius: 8, cursor: "pointer", background: on ? C.surface : "transparent", color: on ? C.primary : C.sub, fontWeight: 700, fontSize: 12, fontFamily: "inherit", boxShadow: on ? "0 1px 2px rgba(0,0,0,.06)" : "none" }}><r.i size={14} />{!compact && r.l}</button>; })}
    </div>
    <Select value={ctx.meId || ""} onChange={(e) => setMeId(e.target.value)} style={{ fontSize: 12.5, padding: "7px 9px", flex: 1 }}>
      <option value="">나는 누구? (선택)</option>
      {participants.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}
    </Select>
  </div>;
}
function LiveStrip({ ctx }) {
  const { nowSlot, slotCounts, programAt, liveMode, isMobile } = ctx;
  const prog = programAt(nowSlot.dayIdx, nowSlot.hour);
  const cnt = slotCounts[nowSlot.key] || 0;
  return <div className="no-print" style={{ background: `linear-gradient(100deg,${C.primaryDeep},${C.primary})`, color: "#fff", padding: isMobile ? "11px 14px" : "13px 26px", display: "flex", alignItems: "center", gap: isMobile ? 12 : 22, flexWrap: "wrap" }}>
    <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
      <span className="livedot" style={{ width: 9, height: 9, borderRadius: 999, background: liveMode ? C.live : "#94A3B8", flexShrink: 0 }} />
      <div><div style={{ fontSize: 11, opacity: .75, fontWeight: 600, lineHeight: 1 }}>{liveMode ? "실시간" : "시점 이동"}</div><div style={{ fontSize: 19, fontWeight: 900, lineHeight: 1.15 }}>{nowSlot.label}</div></div>
    </div>
    <div style={{ width: 1, height: 26, background: "rgba(255,255,255,.22)" }} />
    <div style={{ minWidth: 0 }}><div style={{ fontSize: 11, opacity: .75, fontWeight: 600, lineHeight: 1 }}>진행중</div><div style={{ fontSize: 15, fontWeight: 800, lineHeight: 1.3, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{prog ? prog.title : "예정된 일정 없음"}</div></div>
    <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 7 }}>
      <Users size={17} style={{ opacity: .85 }} /><span style={{ fontSize: 23, fontWeight: 900 }}>{cnt}</span><span style={{ fontSize: 12, opacity: .8, fontWeight: 600 }}>명 현재</span>
    </div>
  </div>;
}

/* ============================ HOME ============================ */
function PageTitle({ icon: Icon, title, sub, right }) {
  return <div style={{ display: "flex", alignItems: "center", marginBottom: 16, gap: 10 }}>
    <div style={{ width: 38, height: 38, borderRadius: 11, background: C.primarySoft, display: "grid", placeItems: "center", flexShrink: 0 }}><Icon size={20} color={C.primary} /></div>
    <div style={{ flex: 1, minWidth: 0 }}><h2 style={{ margin: 0, fontSize: 19, fontWeight: 900 }}>{title}</h2>{sub && <div style={{ fontSize: 12.5, color: C.sub, marginTop: 1 }}>{sub}</div>}</div>
    {right}
  </div>;
}
function Scrubber({ ctx }) {
  const { slots, nowIdx, setNowIdx, setLiveMode, liveMode } = ctx;
  return <div style={{ ...card, padding: 14, marginBottom: 16 }}>
    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
      <strong style={{ fontSize: 13.5, color: C.sub, display: "flex", alignItems: "center", gap: 6 }}><Clock size={15} /> 시점 이동</strong>
      <Btn size="sm" variant={liveMode ? "ghost" : "live"} onClick={() => setLiveMode(true)}><Radio size={13} /> 실시간으로</Btn>
    </div>
    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <button onClick={() => { setLiveMode(false); setNowIdx(Math.max(0, nowIdx - 1)); }} style={{ border: "none", background: C.alt, borderRadius: 9, width: 34, height: 34, cursor: "pointer" }}><ChevronLeft size={17} /></button>
      <input type="range" min={0} max={slots.length - 1} value={nowIdx} onChange={(e) => { setLiveMode(false); setNowIdx(+e.target.value); }} style={{ flex: 1, accentColor: C.primary }} />
      <button onClick={() => { setLiveMode(false); setNowIdx(Math.min(slots.length - 1, nowIdx + 1)); }} style={{ border: "none", background: C.alt, borderRadius: 9, width: 34, height: 34, cursor: "pointer" }}><ChevronRight size={17} /></button>
    </div>
  </div>;
}
function HomeView({ ctx }) {
  const { participants, teams, slotCounts, nowSlot, presenceAt, tcolor, slots, schedule, programAt, announcements } = ctx;
  const here = presenceAt(nowSlot.key);
  const byTeam = teams.map((t) => ({ t, n: here.filter((p) => p.teamIds.includes(t.id)).length })).filter((x) => x.n > 0);
  const total = participants.length;
  // next programs
  const upcoming = schedule.filter((s) => { const slotGi = nowSlot.gi; const st = slots.find((x) => x.dayIdx === s.dayIdx && x.hour === s.startHour); return st && st.gi > slotGi; }).slice(0, 4);
  const pinned = announcements.filter((a) => a.pinned);
  return <div>
    <PageTitle icon={Activity} title="현재 운영 현황" sub={`전체 ${total}명 등록 · 기준 시각 ${nowSlot.label}`} />
    <Scrubber ctx={ctx} />
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr 1fr" : "repeat(4,1fr)", gap: 12, marginBottom: 16 }}>
      <BigStat label="현재 인원" value={slotCounts[nowSlot.key] || 0} unit="명" accent={C.live} icon={Users} />
      <BigStat label="전체 등록" value={total} unit="명" accent={C.primary} icon={Users} />
      <BigStat label="현재 부재" value={total - (slotCounts[nowSlot.key] || 0)} unit="명" accent={C.warn} icon={AlertCircle} />
      <BigStat label="진행 프로그램" value={programAt(nowSlot.dayIdx, nowSlot.hour) ? 1 : 0} unit="건" accent={C.ok} icon={Calendar} />
    </div>

    {pinned.length > 0 && <div style={{ ...card, padding: 14, marginBottom: 16, background: C.liveSoft, borderColor: "#FED7AA" }}>
      {pinned.map((a) => <div key={a.id} style={{ display: "flex", gap: 9, alignItems: "flex-start" }}><Pin size={16} color={C.live} style={{ marginTop: 2, flexShrink: 0 }} /><div style={{ fontSize: 13.5, fontWeight: 600, color: "#9A3412" }}>{a.text}</div></div>)}
    </div>}

    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "1fr 1fr", gap: 16 }}>
      <div style={{ ...card, padding: 16 }}>
        <strong style={{ fontSize: 14.5, display: "flex", alignItems: "center", gap: 7, marginBottom: 12 }}><Users size={17} color={C.primary} /> 현재 팀별 인원</strong>
        {byTeam.length === 0 ? <Empty icon={Users} title="현재 시각 참석자 없음" /> :
          byTeam.map(({ t, n }) => { const tc = tcolor(t); return <div key={t.id} style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 9 }}>
            <Badge bg={tc.soft} fg={tc.fg} style={{ minWidth: 78, justifyContent: "center" }}>{t.name}</Badge>
            <div style={{ flex: 1, height: 9, background: C.alt, borderRadius: 999, overflow: "hidden" }}><div style={{ width: `${(n / Math.max(...byTeam.map((x) => x.n))) * 100}%`, height: "100%", background: tc.bg, borderRadius: 999 }} /></div>
            <strong style={{ fontSize: 14, minWidth: 28, textAlign: "right" }}>{n}</strong>
          </div>; })}
      </div>
      <div style={{ ...card, padding: 16 }}>
        <strong style={{ fontSize: 14.5, display: "flex", alignItems: "center", gap: 7, marginBottom: 12 }}><Calendar size={17} color={C.primary} /> 다가오는 일정</strong>
        {upcoming.length === 0 ? <Empty icon={Calendar} title="남은 일정 없음" /> :
          upcoming.map((s) => { const m = TYPE_META[s.type]; return <div key={s.id} style={{ display: "flex", alignItems: "center", gap: 11, padding: "8px 0", borderBottom: `1px solid ${C.alt}` }}>
            <div style={{ fontSize: 12.5, fontWeight: 800, color: C.sub, minWidth: 74 }}>{ctx.config.days[s.dayIdx]} {pad(s.startHour)}:00</div>
            <div style={{ width: 7, height: 7, borderRadius: 999, background: m.c }} />
            <div style={{ flex: 1, fontSize: 13.5, fontWeight: 700 }}>{s.title}</div>
          </div>; })}
      </div>
    </div>
  </div>;
}
function BigStat({ label, value, unit, accent, icon: Icon }) {
  return <div style={{ ...card, padding: 15, position: "relative", overflow: "hidden" }}>
    <div style={{ position: "absolute", right: -8, top: -8, opacity: .08 }}><Icon size={56} color={accent} /></div>
    <div style={{ fontSize: 12, color: C.sub, fontWeight: 700, marginBottom: 6 }}>{label}</div>
    <div style={{ display: "flex", alignItems: "baseline", gap: 3 }}><span style={{ fontSize: 30, fontWeight: 900, color: accent, lineHeight: 1 }}>{value}</span><span style={{ fontSize: 13, color: C.faint, fontWeight: 700 }}>{unit}</span></div>
  </div>;
}

/* ============================ SCHEDULE ============================ */
function ScheduleView({ ctx }) {
  const { schedule, config, canEdit, upd, teamById, tcolor, nowSlot } = ctx;
  const [edit, setEdit] = useState(null);
  const grouped = config.days.map((d, di) => ({ di, d, items: schedule.filter((s) => s.dayIdx === di).sort((a, b) => a.startHour - b.startHour) }));
  const blank = { dayIdx: 0, startHour: 12, endHour: 13, title: "", type: "program", teamId: "" };
  const save = (item) => {
    if (!item.title.trim()) return alert("일정 이름을 입력하세요.");
    upd.schedule(item.id ? schedule.map((s) => s.id === item.id ? item : s) : [...schedule, { ...item, id: uid() }]);
    setEdit(null);
  };
  return <div>
    <PageTitle icon={Calendar} title="수련회 일정" sub="공식 일정표 · 모든 참가자 열람 가능"
      right={canEdit && <Btn onClick={() => setEdit(blank)}><Plus size={15} /> 일정 추가</Btn>} />
    {grouped.map(({ di, d, items }) => <div key={di} style={{ marginBottom: 20 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
        <div style={{ width: 26, height: 26, borderRadius: 8, background: C.primaryDeep, color: "#fff", display: "grid", placeItems: "center", fontSize: 13, fontWeight: 900 }}>{d}</div>
        <strong style={{ fontSize: 15 }}>{d}요일</strong>
      </div>
      {items.length === 0 ? <div style={{ ...card, padding: 14, color: C.faint, fontSize: 13 }}>등록된 일정이 없습니다.</div> :
        <div style={{ ...card, overflow: "hidden" }}>
          {items.map((s, i) => { const m = TYPE_META[s.type]; const t = teamById[s.teamId]; const isNow = nowSlot.dayIdx === di && s.startHour <= nowSlot.hour && nowSlot.hour < s.endHour;
            return <div key={s.id} style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 15px", borderTop: i ? `1px solid ${C.alt}` : "none", background: isNow ? C.liveSoft : "transparent" }}>
              <div style={{ minWidth: 92, fontSize: 13, fontWeight: 800, color: C.ink }}>{pad(s.startHour)}:00<span style={{ color: C.faint }}> ~ {pad(s.endHour)}:00</span></div>
              <div style={{ width: 4, alignSelf: "stretch", borderRadius: 9, background: m.c }} />
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 14.5, fontWeight: 800, display: "flex", alignItems: "center", gap: 7, flexWrap: "wrap" }}>{s.title}{isNow && <Badge bg={C.live} fg="#fff" style={{ fontSize: 10 }}><span className="pulse">●</span> NOW</Badge>}</div>
                <div style={{ display: "flex", gap: 6, marginTop: 4 }}>
                  <Badge bg={m.soft} fg={m.c}>{m.label}</Badge>
                  {t && <Badge bg={tcolor(t).soft} fg={tcolor(t).fg}>{t.name} 담당</Badge>}
                </div>
              </div>
              {canEdit && <div style={{ display: "flex", gap: 4 }}>
                <IconBtn onClick={() => setEdit(s)}><Pencil size={14} /></IconBtn>
                <IconBtn danger onClick={() => upd.schedule(schedule.filter((x) => x.id !== s.id))}><Trash2 size={14} /></IconBtn>
              </div>}
            </div>; })}
        </div>}
    </div>)}
    <Modal open={!!edit} onClose={() => setEdit(null)} title={edit?.id ? "일정 수정" : "일정 추가"}>
      {edit && <ScheduleForm item={edit} config={config} teams={ctx.teams} onSave={save} onCancel={() => setEdit(null)} />}
    </Modal>
  </div>;
}
function ScheduleForm({ item, config, teams, onSave, onCancel }) {
  const [f, setF] = useState(item);
  const set = (k, v) => setF({ ...f, [k]: v });
  return <div>
    <Field label="일정 이름"><TextInput value={f.title} onChange={(e) => set("title", e.target.value)} placeholder="예: 저녁집회" /></Field>
    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 10 }}>
      <Field label="요일"><Select value={f.dayIdx} onChange={(e) => set("dayIdx", +e.target.value)}>{config.days.map((d, i) => <option key={i} value={i}>{d}</option>)}</Select></Field>
      <Field label="시작"><Select value={f.startHour} onChange={(e) => set("startHour", +e.target.value)}>{Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{pad(h)}:00</option>)}</Select></Field>
      <Field label="종료"><Select value={f.endHour} onChange={(e) => set("endHour", +e.target.value)}>{Array.from({ length: 24 }, (_, h) => <option key={h} value={h + 1}>{pad(h + 1)}:00</option>)}</Select></Field>
    </div>
    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
      <Field label="유형"><Select value={f.type} onChange={(e) => set("type", e.target.value)}>{Object.entries(TYPE_META).map(([k, m]) => <option key={k} value={k}>{m.label}</option>)}</Select></Field>
      <Field label="담당 팀"><Select value={f.teamId} onChange={(e) => set("teamId", e.target.value)}><option value="">없음</option>{teams.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}</Select></Field>
    </div>
    <FormActions onSave={() => onSave(f)} onCancel={onCancel} />
  </div>;
}

/* ============================ AVAILABILITY GRID ============================ */
function AvailView({ ctx }) {
  const { participants, me, meId, role, canEdit, availability, upd, config, slots, getAvail } = ctx;
  // who am I editing?
  const editableSelf = role === "teacher" || role === "admin";
  const [targetId, setTargetId] = useState(meId);
  useEffect(() => { setTargetId(meId); }, [meId]);
  const target = participants.find((p) => p.id === targetId);
  const canPaint = canEdit || (role === "teacher" && targetId === meId);

  const [sel, setSel] = useState(new Set());
  useEffect(() => { if (target) setSel(new Set(getAvail(target))); }, [targetId, availability]);

  const painting = useRef(false); const addMode = useRef(true);
  const commit = (next) => { if (!target) return; upd.availability({ ...availability, [target.id]: [...next] }); };
  useEffect(() => { const up = () => { if (painting.current) { painting.current = false; commit(sel); } }; window.addEventListener("pointerup", up); return () => window.removeEventListener("pointerup", up); }, [sel, target, availability]);

  if (role === "student") return <div><PageTitle icon={Grid3x3} title="가용시간" /><div style={{ ...card, padding: 24, textAlign: "center", color: C.sub }}><Users size={30} style={{ opacity: .4, marginBottom: 8 }} /><div style={{ fontWeight: 700 }}>학생은 가용시간을 입력하지 않습니다.</div><div style={{ fontSize: 13, marginTop: 4 }}>학생은 전 일정 참석으로 자동 집계됩니다.</div></div></div>;

  const dayCols = config.days.map((d, di) => ({ di, d, hours: slots.filter((s) => s.dayIdx === di) }));
  const start = (key, isSel) => { if (!canPaint) return; addMode.current = !isSel; painting.current = true; toggle(key); };
  const enter = (key) => { if (painting.current) toggle(key); };
  const toggle = (key) => setSel((prev) => { const n = new Set(prev); addMode.current ? n.add(key) : n.delete(key); return n; });
  const allKeysOf = (di) => slots.filter((s) => s.dayIdx === di).map((s) => s.key);
  const setDay = (di, on) => { const n = new Set(sel); allKeysOf(di).forEach((k) => on ? n.add(k) : n.delete(k)); setSel(n); commit(n); };
  const setAll = (on) => { const n = on ? new Set(slots.map((s) => s.key)) : new Set(); setSel(n); commit(n); };

  return <div>
    <PageTitle icon={Grid3x3} title="가용시간 입력" sub="칸을 누르거나 드래그해 참석 가능 시간을 칠하세요" />
    {canEdit && <div style={{ ...card, padding: 12, marginBottom: 14, display: "flex", alignItems: "center", gap: 9, flexWrap: "wrap" }}>
      <UserCog size={16} color={C.primary} /><span style={{ fontSize: 13, fontWeight: 700, color: C.sub }}>편집 대상</span>
      <Select value={targetId || ""} onChange={(e) => setTargetId(e.target.value)} style={{ width: "auto", flex: 1, minWidth: 160 }}>
        {participants.filter((p) => p.role !== "student").map((p) => <option key={p.id} value={p.id}>{p.name} ({p.role === "admin" ? "관리자" : "교사"})</option>)}
      </Select>
    </div>}
    {!target ? <Empty icon={Users} title="상단에서 '나는 누구?'를 선택하세요" /> : <>
      <div style={{ display: "flex", gap: 7, marginBottom: 12, flexWrap: "wrap" }}>
        <Btn size="sm" variant="ghost" onClick={() => setAll(true)} disabled={!canPaint}><Check size={13} /> 전체 참석</Btn>
        <Btn size="sm" variant="ghost" onClick={() => setAll(false)} disabled={!canPaint}><X size={13} /> 전체 해제</Btn>
        {config.days.map((d, di) => <Btn key={di} size="sm" variant="ghost" onClick={() => setDay(di, true)} disabled={!canPaint}>{d} 하루종일</Btn>)}
      </div>
      <div style={{ ...card, padding: 14, overflowX: "auto" }}>
        <div style={{ display: "flex", gap: 6, minWidth: 280, userSelect: "none" }}>
          <div style={{ flexShrink: 0 }}>
            <div style={{ height: 30 }} />
            {Array.from({ length: 24 }, (_, h) => <div key={h} style={{ height: 22, display: "flex", alignItems: "center", justifyContent: "flex-end", paddingRight: 6, fontSize: 10.5, color: C.faint, fontWeight: 600 }}>{pad(h)}</div>)}
          </div>
          {dayCols.map(({ di, d, hours }) => {
            const hourSet = new Set(hours.map((h) => h.hour));
            return <div key={di} style={{ flex: 1, minWidth: 56 }}>
              <div style={{ height: 30, display: "grid", placeItems: "center", fontSize: 12.5, fontWeight: 900, color: C.ink }}>{d}</div>
              {Array.from({ length: 24 }, (_, h) => {
                const key = `${di}-${h}`; const active = hourSet.has(h); const on = sel.has(key);
                return <div key={h} onPointerDown={() => active && start(key, on)} onPointerEnter={() => active && enter(key)}
                  style={{ height: 22, margin: "1px 0", borderRadius: 5, touchAction: "none", cursor: active && canPaint ? "pointer" : "default",
                    background: !active ? "#F1F5F9" : on ? C.primary : "#fff", border: `1px solid ${!active ? "transparent" : on ? C.primary : C.line}`, opacity: active ? 1 : .5 }} />;
              })}
            </div>;
          })}
        </div>
      </div>
      <div style={{ ...card, padding: 14, marginTop: 14 }}>
        <strong style={{ fontSize: 13.5, color: C.sub, display: "flex", alignItems: "center", gap: 6, marginBottom: 10 }}><Clock size={15} /> {target.name} 참석 요약 · 총 {sel.size}시간</strong>
        {sel.size === 0 ? <div style={{ color: C.faint, fontSize: 13 }}>선택된 시간이 없습니다.</div> :
          <div style={{ display: "flex", flexWrap: "wrap", gap: 7 }}>{summarize([...sel], slots).map((r, i) => <Badge key={i} bg={C.primarySoft} fg={C.primary} style={{ fontSize: 13, padding: "5px 11px" }}>{r}</Badge>)}</div>}
      </div>
    </>}
  </div>;
}

/* ============================ DASHBOARD ============================ */
function DashView({ ctx }) {
  const { slots, schedule, slotCounts, participants, teams, getSet, tcolor, config, nowSlot, isMobile } = ctx;
  const [team, setTeam] = useState("all");
  const filtered = team === "all" ? participants : participants.filter((p) => p.teamIds.includes(team));
  const countFor = (key) => team === "all" ? slotCounts[key] || 0 : filtered.reduce((a, p) => a + (getSet(p).has(key) ? 1 : 0), 0);
  const maxC = Math.max(1, ...slots.map((s) => countFor(s.key)));

  return <div>
    <PageTitle icon={LayoutDashboard} title="가용 인원 대시보드" sub="시간대별 참석 가능 인원 · 자동 집계" />
    <div className="no-print" style={{ display: "flex", gap: 6, marginBottom: 14, flexWrap: "wrap", alignItems: "center" }}>
      <Filter size={15} color={C.sub} />
      <TeamChip active={team === "all"} onClick={() => setTeam("all")} label="전체" />
      {teams.map((t) => <TeamChip key={t.id} active={team === t.id} onClick={() => setTeam(t.id)} label={t.name} c={tcolor(t)} />)}
    </div>

    {/* per-slot table */}
    <div style={{ ...card, overflow: "hidden", marginBottom: 18 }}>
      <div style={{ padding: "11px 15px", borderBottom: `1px solid ${C.line}`, fontWeight: 800, fontSize: 14 }}>시간 × 프로그램 × 가용 인원</div>
      <div style={{ maxHeight: 380, overflowY: "auto" }}>
        {slots.map((s) => { const prog = schedule.find((x) => x.dayIdx === s.dayIdx && x.startHour <= s.hour && s.hour < x.endHour); const n = countFor(s.key); const isNow = s.key === nowSlot.key;
          return <div key={s.key} style={{ display: "flex", alignItems: "center", gap: 10, padding: "7px 15px", borderTop: `1px solid ${C.alt}`, background: isNow ? C.liveSoft : "transparent" }}>
            <div style={{ minWidth: 70, fontSize: 12.5, fontWeight: 700, color: C.sub }}>{s.label}</div>
            <div style={{ flex: 1, minWidth: 0, fontSize: 13, color: prog ? C.ink : C.faint, fontWeight: prog ? 600 : 400, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{prog ? prog.title : "—"}</div>
            <div style={{ width: isMobile ? 70 : 130, height: 16, background: C.alt, borderRadius: 999, overflow: "hidden", flexShrink: 0 }}><div style={{ width: `${(n / maxC) * 100}%`, height: "100%", background: C.primary, borderRadius: 999 }} /></div>
            <strong style={{ minWidth: 30, textAlign: "right", fontSize: 14, color: C.primary }}>{n}</strong>
          </div>; })}
      </div>
    </div>

    {/* gantt timeline */}
    <div style={{ ...card, padding: 15 }}>
      <strong style={{ fontSize: 14, display: "flex", alignItems: "center", gap: 7, marginBottom: 12 }}><BarChart3 size={16} color={C.primary} /> 개인별 참석 타임라인</strong>
      <div style={{ overflowX: "auto" }}>
        <div style={{ minWidth: slots.length * 11 + 90 }}>
          <div style={{ display: "flex", marginBottom: 4, paddingLeft: 90 }}>
            {config.days.map((d, di) => { const w = slots.filter((s) => s.dayIdx === di).length; return <div key={di} style={{ width: w * 11, fontSize: 11, fontWeight: 800, color: C.sub, borderLeft: `1px solid ${C.line}`, paddingLeft: 4 }}>{d}</div>; })}
          </div>
          {filtered.map((p) => { const set = getSet(p); const tc = tcolor(teams.find((t) => p.teamIds.includes(t.id)));
            return <div key={p.id} style={{ display: "flex", alignItems: "center", marginBottom: 3 }}>
              <div style={{ width: 90, fontSize: 12, fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", paddingRight: 6, flexShrink: 0 }}>{p.name}</div>
              <div style={{ display: "flex", gap: 1 }}>{slots.map((s) => <div key={s.key} style={{ width: 10, height: 13, borderRadius: 2, background: set.has(s.key) ? tc.bg : "#EEF2F6" }} title={s.label} />)}</div>
            </div>; })}
        </div>
      </div>
    </div>
  </div>;
}
function TeamChip({ active, onClick, label, c }) {
  return <button onClick={onClick} style={{ border: "none", padding: "6px 13px", borderRadius: 999, cursor: "pointer", fontSize: 12.5, fontWeight: 700, fontFamily: "inherit", background: active ? (c ? c.bg : C.primary) : (c ? c.soft : C.alt), color: active ? "#fff" : (c ? c.fg : C.sub) }}>{label}</button>;
}

/* ============================ MEALS ============================ */
function MealsView({ ctx }) {
  const { schedule, slots, presenceAt, participants, config, teams, tcolor } = ctx;
  const meals = schedule.filter((s) => s.type === "meal").sort((a, b) => a.dayIdx - b.dayIdx || a.startHour - b.startHour);
  const dietary = participants.filter((p) => p.dietary);
  return <div>
    <PageTitle icon={Utensils} title="식사 인원 계획" sub="가용시간 기반 자동 집계 · 식사 준비의 단일 기준" />
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 13, marginBottom: 18 }}>
      {meals.map((m) => { const key = `${m.dayIdx}-${m.startHour}`; const here = presenceAt(key); const byTeam = teams.map((t) => ({ t, n: here.filter((p) => p.teamIds.includes(t.id)).length })).filter((x) => x.n);
        return <div key={m.id} style={{ ...card, padding: 16 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
            <div><div style={{ fontSize: 12.5, color: C.warn, fontWeight: 800 }}>{config.days[m.dayIdx]}요일 {pad(m.startHour)}:00</div><div style={{ fontSize: 16, fontWeight: 900 }}>{m.title}</div></div>
            <div style={{ textAlign: "right" }}><div style={{ fontSize: 30, fontWeight: 900, color: C.warn, lineHeight: 1 }}>{here.length}</div><div style={{ fontSize: 11, color: C.faint, fontWeight: 700 }}>식수</div></div>
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>{byTeam.map(({ t, n }) => <Badge key={t.id} bg={tcolor(t).soft} fg={tcolor(t).fg}>{t.name} {n}</Badge>)}</div>
        </div>; })}
    </div>
    <div style={{ ...card, padding: 16 }}>
      <strong style={{ fontSize: 14, display: "flex", alignItems: "center", gap: 7, marginBottom: 11 }}><AlertCircle size={16} color={C.danger} /> 식단 주의 ({dietary.length}명)</strong>
      {dietary.length === 0 ? <div style={{ color: C.faint, fontSize: 13 }}>등록된 알레르기·식단 정보가 없습니다.</div> :
        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>{dietary.map((p) => <div key={p.id} style={{ display: "flex", alignItems: "center", gap: 9 }}><strong style={{ fontSize: 13.5, minWidth: 70 }}>{p.name}</strong><Badge bg="#FEF2F2" fg={C.danger}>{p.dietary}</Badge></div>)}</div>}
    </div>
  </div>;
}

/* ============================ PEOPLE ============================ */
function PeopleView({ ctx }) {
  const { participants, teams, canEdit, upd, tcolor, slots, getAvail, role } = ctx;
  const [q, setQ] = useState(""); const [team, setTeam] = useState("all");
  const [detail, setDetail] = useState(null); const [edit, setEdit] = useState(null);
  const list = participants.filter((p) => (team === "all" || p.teamIds.includes(team)) && p.name.includes(q));
  const blank = { name: "", role: "student", teamIds: [], phone: "", isLeader: false, leaderRole: "", notes: "", dietary: "" };
  const save = (p) => { if (!p.name.trim()) return alert("이름을 입력하세요."); upd.participants(p.id ? participants.map((x) => x.id === p.id ? p : x) : [...participants, { ...p, id: uid() }]); setEdit(null); };
  const del = (id) => { if (!confirm("삭제하시겠어요?")) return; upd.participants(participants.filter((x) => x.id !== id)); setDetail(null); };
  const roleLabel = { admin: "관리자", teacher: "교사", student: "학생" };
  return <div>
    <PageTitle icon={Users} title="참가자 관리" sub={`전체 ${participants.length}명`}
      right={canEdit && <Btn onClick={() => setEdit(blank)}><Plus size={15} /> 추가</Btn>} />
    <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
      <div style={{ position: "relative", flex: 1, minWidth: 150 }}><Search size={15} color={C.faint} style={{ position: "absolute", left: 11, top: 11 }} /><TextInput value={q} onChange={(e) => setQ(e.target.value)} placeholder="이름 검색" style={{ paddingLeft: 32 }} /></div>
      <Select value={team} onChange={(e) => setTeam(e.target.value)} style={{ width: "auto" }}><option value="all">전체 팀</option>{teams.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}</Select>
    </div>
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 10 }}>
      {list.map((p) => <div key={p.id} onClick={() => setDetail(p)} style={{ ...card, padding: 13, cursor: "pointer", display: "flex", alignItems: "center", gap: 11 }}>
        <div style={{ width: 40, height: 40, borderRadius: 11, background: tcolor(teams.find((t) => p.teamIds.includes(t.id))).soft, color: tcolor(teams.find((t) => p.teamIds.includes(t.id))).fg, display: "grid", placeItems: "center", fontWeight: 900, fontSize: 15, flexShrink: 0 }}>{p.name[0]}</div>
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontWeight: 800, fontSize: 14.5, display: "flex", alignItems: "center", gap: 6 }}>{p.name}{p.isLeader && <Badge bg={C.primarySoft} fg={C.primary} style={{ fontSize: 10 }}>리더</Badge>}</div>
          <div style={{ display: "flex", gap: 4, marginTop: 4, flexWrap: "wrap" }}>
            <Badge bg={C.alt} fg={C.sub} style={{ fontSize: 10.5 }}>{roleLabel[p.role]}</Badge>
            {p.teamIds.map((tid) => { const t = teams.find((x) => x.id === tid); return t && <Badge key={tid} bg={tcolor(t).soft} fg={tcolor(t).fg} style={{ fontSize: 10.5 }}>{t.name}</Badge>; })}
          </div>
        </div>
        <ChevronRight size={17} color={C.faint} />
      </div>)}
    </div>

    <Modal open={!!detail} onClose={() => setDetail(null)} title="참가자 상세">
      {detail && (() => { const av = getAvail(detail); const roleL = roleLabel[detail.role];
        return <div>
          <div style={{ display: "flex", alignItems: "center", gap: 13, marginBottom: 16 }}>
            <div style={{ width: 54, height: 54, borderRadius: 15, background: tcolor(teams.find((t) => detail.teamIds.includes(t.id))).bg, color: "#fff", display: "grid", placeItems: "center", fontWeight: 900, fontSize: 22 }}>{detail.name[0]}</div>
            <div><div style={{ fontSize: 19, fontWeight: 900 }}>{detail.name}</div><div style={{ fontSize: 13, color: C.sub }}>{roleL}{detail.leaderRole && ` · ${detail.leaderRole}`}</div></div>
          </div>
          <DetailRow label="팀">{detail.teamIds.map((tid) => { const t = teams.find((x) => x.id === tid); return t && <Badge key={tid} bg={tcolor(t).soft} fg={tcolor(t).fg}>{t.name}</Badge>; })}</DetailRow>
          {detail.phone && <DetailRow label="연락처"><a href={`tel:${detail.phone}`} style={{ color: C.primary, fontWeight: 700, textDecoration: "none" }}>{detail.phone}</a></DetailRow>}
          {detail.dietary && <DetailRow label="식단"><Badge bg="#FEF2F2" fg={C.danger}>{detail.dietary}</Badge></DetailRow>}
          <DetailRow label="참석 시간"><div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>{summarize(av, slots).map((r, i) => <Badge key={i} bg={C.primarySoft} fg={C.primary}>{r}</Badge>)}</div></DetailRow>
          <DetailRow label="총 참석">{av.length}시간</DetailRow>
          {role === "admin" && detail.notes && <DetailRow label="내부 메모"><span style={{ fontSize: 13, color: C.sub }}>{detail.notes}</span></DetailRow>}
          {canEdit && <div style={{ display: "flex", gap: 8, marginTop: 14 }}><Btn variant="ghost" onClick={() => { setEdit(detail); setDetail(null); }} style={{ flex: 1 }}><Pencil size={14} /> 수정</Btn><Btn variant="danger" onClick={() => del(detail.id)}><Trash2 size={14} /></Btn></div>}
        </div>; })()}
    </Modal>
    <Modal open={!!edit} onClose={() => setEdit(null)} title={edit?.id ? "참가자 수정" : "참가자 추가"}>
      {edit && <PersonForm person={edit} teams={teams} onSave={save} onCancel={() => setEdit(null)} />}
    </Modal>
  </div>;
}
function DetailRow({ label, children }) { return <div style={{ display: "flex", gap: 12, padding: "9px 0", borderTop: `1px solid ${C.alt}` }}><span style={{ fontSize: 12.5, color: C.faint, fontWeight: 700, minWidth: 64, flexShrink: 0 }}>{label}</span><div style={{ display: "flex", flexWrap: "wrap", gap: 5, fontSize: 13.5 }}>{children}</div></div>; }
function PersonForm({ person, teams, onSave, onCancel }) {
  const [f, setF] = useState(person); const set = (k, v) => setF({ ...f, [k]: v });
  const toggleTeam = (id) => set("teamIds", f.teamIds.includes(id) ? f.teamIds.filter((x) => x !== id) : [...f.teamIds, id]);
  return <div>
    <Field label="이름"><TextInput value={f.name} onChange={(e) => set("name", e.target.value)} /></Field>
    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
      <Field label="구분"><Select value={f.role} onChange={(e) => set("role", e.target.value)}><option value="student">학생</option><option value="teacher">교사·스태프</option><option value="admin">관리자</option></Select></Field>
      <Field label="연락처"><TextInput value={f.phone} onChange={(e) => set("phone", e.target.value)} placeholder="010-..." /></Field>
    </div>
    <Field label="팀 (복수 선택)"><div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>{teams.map((t) => { const on = f.teamIds.includes(t.id); const tc = TEAM_COLORS[t.color % 7]; return <button key={t.id} onClick={() => toggleTeam(t.id)} style={{ border: `1px solid ${on ? tc.bg : C.line}`, background: on ? tc.bg : "#fff", color: on ? "#fff" : C.sub, padding: "6px 12px", borderRadius: 999, cursor: "pointer", fontSize: 12.5, fontWeight: 700, fontFamily: "inherit" }}>{t.name}</button>; })}</div></Field>
    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
      <Field label="리더 여부"><Select value={f.isLeader ? "1" : "0"} onChange={(e) => set("isLeader", e.target.value === "1")}><option value="0">일반</option><option value="1">리더</option></Select></Field>
      <Field label="역할/직책"><TextInput value={f.leaderRole} onChange={(e) => set("leaderRole", e.target.value)} placeholder="예: GBS 리더" /></Field>
    </div>
    <Field label="식단·알레르기"><TextInput value={f.dietary} onChange={(e) => set("dietary", e.target.value)} placeholder="예: 땅콩 알레르기" /></Field>
    <Field label="내부 메모 (관리자 전용)"><TextInput value={f.notes} onChange={(e) => set("notes", e.target.value)} placeholder="예: 차량 필요, 방 배정 대기" /></Field>
    <FormActions onSave={() => onSave(f)} onCancel={onCancel} />
  </div>;
}

/* ============================ TEAMS & TASKS ============================ */
function TeamsView({ ctx }) {
  const { teams, participants, tasks, upd, tcolor, canEdit } = ctx;
  const [newTask, setNewTask] = useState({});
  const addTask = (tid) => { const txt = (newTask[tid] || "").trim(); if (!txt) return; upd.tasks({ ...tasks, [tid]: [...(tasks[tid] || []), { id: uid(), text: txt, done: false }] }); setNewTask({ ...newTask, [tid]: "" }); };
  const toggle = (tid, id) => upd.tasks({ ...tasks, [tid]: tasks[tid].map((t) => t.id === id ? { ...t, done: !t.done } : t) });
  const delTask = (tid, id) => upd.tasks({ ...tasks, [tid]: tasks[tid].filter((t) => t.id !== id) });
  return <div>
    <PageTitle icon={ClipboardList} title="팀별 업무 보드" sub="각 팀의 준비 사항을 한눈에" />
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 14 }}>
      {teams.map((t) => { const tc = tcolor(t); const list = tasks[t.id] || []; const members = participants.filter((p) => p.teamIds.includes(t.id)); const done = list.filter((x) => x.done).length;
        return <div key={t.id} style={{ ...card, overflow: "hidden" }}>
          <div style={{ padding: "13px 15px", background: tc.soft, borderBottom: `1px solid ${C.line}` }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
              <strong style={{ fontSize: 15, color: tc.fg }}>{t.name}</strong>
              <Badge bg="#fff" fg={tc.fg}>{done}/{list.length} 완료</Badge>
            </div>
            <div style={{ fontSize: 12, color: C.sub, marginTop: 3 }}>{members.map((m) => m.name).join(", ") || "팀원 없음"}</div>
          </div>
          <div style={{ padding: 13 }}>
            {list.map((task) => <div key={task.id} style={{ display: "flex", alignItems: "center", gap: 9, padding: "6px 0" }}>
              <button onClick={() => canEdit && toggle(t.id, task.id)} style={{ border: "none", background: "transparent", cursor: canEdit ? "pointer" : "default", padding: 0, display: "grid", placeItems: "center" }}>{task.done ? <CheckCircle2 size={19} color={tc.bg} /> : <Circle size={19} color={C.line} />}</button>
              <span style={{ flex: 1, fontSize: 13.5, textDecoration: task.done ? "line-through" : "none", color: task.done ? C.faint : C.ink }}>{task.text}</span>
              {canEdit && <IconBtn danger onClick={() => delTask(t.id, task.id)}><Trash2 size={13} /></IconBtn>}
            </div>)}
            {list.length === 0 && <div style={{ fontSize: 12.5, color: C.faint, padding: "6px 0" }}>등록된 업무가 없습니다.</div>}
            {canEdit && <div style={{ display: "flex", gap: 6, marginTop: 9 }}>
              <TextInput value={newTask[t.id] || ""} onChange={(e) => setNewTask({ ...newTask, [t.id]: e.target.value })} onKeyDown={(e) => e.key === "Enter" && addTask(t.id)} placeholder="업무 추가" style={{ padding: "7px 10px", fontSize: 13 }} />
              <Btn size="sm" onClick={() => addTask(t.id)}><Plus size={14} /></Btn>
            </div>}
          </div>
        </div>; })}
    </div>
  </div>;
}

/* ============================ ROOMS & TRANSPORT ============================ */
function RoomsView({ ctx }) {
  const { rooms, transport, participants, upd, canEdit, config, tcolor, teams } = ctx;
  const [editRoom, setEditRoom] = useState(null); const [editVeh, setEditVeh] = useState(null);
  const nameOf = (id) => participants.find((p) => p.id === id)?.name || "?";
  const saveRoom = (r) => { if (!r.name.trim()) return; upd.rooms(r.id ? rooms.map((x) => x.id === r.id ? r : x) : [...rooms, { ...r, id: uid() }]); setEditRoom(null); };
  const saveVeh = (v) => { if (!v.name.trim()) return; upd.transport(v.id ? transport.map((x) => x.id === v.id ? v : x) : [...transport, { ...v, id: uid() }]); setEditVeh(null); };
  return <div>
    <PageTitle icon={Bed} title="방 배정 & 차량" sub="숙소·이동 정보의 단일 기준" />
    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 11 }}>
      <strong style={{ fontSize: 15, display: "flex", alignItems: "center", gap: 7 }}><Bed size={17} color={C.primary} /> 방 배정</strong>
      {canEdit && <Btn size="sm" onClick={() => setEditRoom({ name: "", capacity: 6, occupantIds: [] })}><Plus size={14} /> 방</Btn>}
    </div>
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 12, marginBottom: 22 }}>
      {rooms.map((r) => <div key={r.id} style={{ ...card, padding: 15 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 9 }}>
          <strong style={{ fontSize: 14.5 }}>{r.name}</strong>
          <div style={{ display: "flex", alignItems: "center", gap: 7 }}><Badge bg={r.occupantIds.length > r.capacity ? "#FEF2F2" : C.alt} fg={r.occupantIds.length > r.capacity ? C.danger : C.sub}>{r.occupantIds.length}/{r.capacity}</Badge>{canEdit && <IconBtn onClick={() => setEditRoom(r)}><Pencil size={13} /></IconBtn>}</div>
        </div>
        <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>{r.occupantIds.map((id) => <Badge key={id} bg={C.primarySoft} fg={C.primary}>{nameOf(id)}</Badge>)}{r.occupantIds.length === 0 && <span style={{ fontSize: 12.5, color: C.faint }}>배정 대기</span>}</div>
      </div>)}
    </div>

    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 11 }}>
      <strong style={{ fontSize: 15, display: "flex", alignItems: "center", gap: 7 }}><Bus size={17} color={C.primary} /> 차량 배정</strong>
      {canEdit && <Btn size="sm" onClick={() => setEditVeh({ name: "", driver: "", departDay: 0, departHour: 9, capacity: 7, occupantIds: [] })}><Plus size={14} /> 차량</Btn>}
    </div>
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 12 }}>
      {transport.map((v) => <div key={v.id} style={{ ...card, padding: 15 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6 }}>
          <strong style={{ fontSize: 14.5 }}>{v.name}</strong>
          {canEdit && <IconBtn onClick={() => setEditVeh(v)}><Pencil size={13} /></IconBtn>}
        </div>
        <div style={{ fontSize: 12.5, color: C.sub, marginBottom: 9, display: "flex", gap: 10, flexWrap: "wrap" }}><span>🚍 {v.driver || "운전자 미정"}</span><span>🕒 출발 {config.days[v.departDay]} {pad(v.departHour)}:00</span><span>{v.occupantIds.length}/{v.capacity}석</span></div>
        <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>{v.occupantIds.map((id) => <Badge key={id} bg={C.alt} fg={C.sub}>{nameOf(id)}</Badge>)}</div>
      </div>)}
    </div>

    <Modal open={!!editRoom} onClose={() => setEditRoom(null)} title={editRoom?.id ? "방 수정" : "방 추가"} wide>
      {editRoom && <AssignForm item={editRoom} participants={participants} onSave={saveRoom} onCancel={() => setEditRoom(null)} extra="room" />}
    </Modal>
    <Modal open={!!editVeh} onClose={() => setEditVeh(null)} title={editVeh?.id ? "차량 수정" : "차량 추가"} wide>
      {editVeh && <AssignForm item={editVeh} participants={participants} onSave={saveVeh} onCancel={() => setEditVeh(null)} extra="veh" config={config} />}
    </Modal>
  </div>;
}
function AssignForm({ item, participants, onSave, onCancel, extra, config }) {
  const [f, setF] = useState(item); const set = (k, v) => setF({ ...f, [k]: v });
  const toggle = (id) => set("occupantIds", f.occupantIds.includes(id) ? f.occupantIds.filter((x) => x !== id) : [...f.occupantIds, id]);
  return <div>
    <Field label="이름"><TextInput value={f.name} onChange={(e) => set("name", e.target.value)} /></Field>
    <div style={{ display: "grid", gridTemplateColumns: extra === "veh" ? "1fr 1fr" : "1fr 1fr", gap: 10 }}>
      {extra === "veh" && <Field label="운전자"><TextInput value={f.driver} onChange={(e) => set("driver", e.target.value)} /></Field>}
      <Field label="정원"><TextInput type="number" value={f.capacity} onChange={(e) => set("capacity", +e.target.value)} /></Field>
      {extra === "room" && <div />}
    </div>
    {extra === "veh" && <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
      <Field label="출발 요일"><Select value={f.departDay} onChange={(e) => set("departDay", +e.target.value)}>{config.days.map((d, i) => <option key={i} value={i}>{d}</option>)}</Select></Field>
      <Field label="출발 시각"><Select value={f.departHour} onChange={(e) => set("departHour", +e.target.value)}>{Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{pad(h)}:00</option>)}</Select></Field>
    </div>}
    <Field label={`배정 인원 (${f.occupantIds.length}명)`}>
      <div style={{ display: "flex", flexWrap: "wrap", gap: 6, maxHeight: 200, overflow: "auto", padding: 4 }}>
        {participants.map((p) => { const on = f.occupantIds.includes(p.id); return <button key={p.id} onClick={() => toggle(p.id)} style={{ border: `1px solid ${on ? C.primary : C.line}`, background: on ? C.primary : "#fff", color: on ? "#fff" : C.sub, padding: "6px 11px", borderRadius: 999, cursor: "pointer", fontSize: 12.5, fontWeight: 700, fontFamily: "inherit" }}>{p.name}</button>; })}
      </div>
    </Field>
    <FormActions onSave={() => onSave(f)} onCancel={onCancel} />
  </div>;
}

/* ============================ ANNOUNCEMENTS ============================ */
function NoticeView({ ctx }) {
  const { announcements, upd, canEdit } = ctx;
  const [text, setText] = useState("");
  const post = () => { if (!text.trim()) return; upd.announcements([{ id: uid(), text: text.trim(), ts: Date.now(), pinned: false }, ...announcements]); setText(""); };
  const pin = (id) => upd.announcements(announcements.map((a) => a.id === id ? { ...a, pinned: !a.pinned } : a));
  const del = (id) => upd.announcements(announcements.filter((a) => a.id !== id));
  const sorted = [...announcements].sort((a, b) => (b.pinned - a.pinned) || (b.ts - a.ts));
  const ago = (ts) => { const m = Math.floor((Date.now() - ts) / 60000); if (m < 1) return "방금"; if (m < 60) return `${m}분 전`; const h = Math.floor(m / 60); if (h < 24) return `${h}시간 전`; return `${Math.floor(h / 24)}일 전`; };
  return <div>
    <PageTitle icon={Megaphone} title="공지사항" sub="모든 참가자에게 표시됩니다" />
    {canEdit && <div style={{ ...card, padding: 13, marginBottom: 16 }}>
      <textarea value={text} onChange={(e) => setText(e.target.value)} placeholder="공지 내용을 입력하세요" rows={2} style={{ ...inputStyle, resize: "vertical", marginBottom: 9 }} />
      <div style={{ textAlign: "right" }}><Btn onClick={post}><Megaphone size={15} /> 공지 게시</Btn></div>
    </div>}
    <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
      {sorted.length === 0 ? <Empty icon={Megaphone} title="게시된 공지가 없습니다" /> :
        sorted.map((a) => <div key={a.id} style={{ ...card, padding: 14, borderColor: a.pinned ? "#FED7AA" : C.line, background: a.pinned ? C.liveSoft : C.surface, display: "flex", gap: 11 }}>
          {a.pinned && <Pin size={16} color={C.live} style={{ marginTop: 2, flexShrink: 0 }} />}
          <div style={{ flex: 1 }}><div style={{ fontSize: 14, fontWeight: 600, color: a.pinned ? "#9A3412" : C.ink, whiteSpace: "pre-wrap" }}>{a.text}</div><div style={{ fontSize: 11.5, color: C.faint, marginTop: 5 }}>{ago(a.ts)}</div></div>
          {canEdit && <div style={{ display: "flex", gap: 4 }}><IconBtn onClick={() => pin(a.id)}><Pin size={13} color={a.pinned ? C.live : C.faint} /></IconBtn><IconBtn danger onClick={() => del(a.id)}><Trash2 size={13} /></IconBtn></div>}
        </div>)}
    </div>
  </div>;
}

/* ============================ CONTACTS ============================ */
function ContactsView({ ctx }) {
  const { participants, teams, tcolor } = ctx;
  const leaders = participants.filter((p) => p.isLeader || p.role === "admin");
  return <div>
    <PageTitle icon={Phone} title="비상 연락망" sub="리더·담당자 빠른 연락" />
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "repeat(2,1fr)", gap: 11 }}>
      {leaders.map((p) => { const t = teams.find((x) => p.teamIds.includes(x.id)); const tc = tcolor(t);
        return <div key={p.id} style={{ ...card, padding: 14, display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 44, height: 44, borderRadius: 12, background: tc.bg, color: "#fff", display: "grid", placeItems: "center", fontWeight: 900, fontSize: 17, flexShrink: 0 }}>{p.name[0]}</div>
          <div style={{ flex: 1, minWidth: 0 }}>
            <div style={{ fontWeight: 800, fontSize: 15 }}>{p.name}</div>
            <div style={{ fontSize: 12.5, color: C.sub }}>{p.leaderRole || (t ? `${t.name}` : "리더")}</div>
          </div>
          {p.phone ? <a href={`tel:${p.phone}`} style={{ display: "inline-flex", alignItems: "center", gap: 6, background: C.ok, color: "#fff", padding: "9px 14px", borderRadius: 11, textDecoration: "none", fontWeight: 800, fontSize: 13 }}><Phone size={15} /> 전화</a>
            : <Badge bg={C.alt} fg={C.faint}>번호 없음</Badge>}
        </div>; })}
    </div>
  </div>;
}

/* ============================ STATS ============================ */
function StatsView({ ctx }) {
  const { slots, slotCounts, participants, teams, tcolor, config } = ctx;
  const counts = slots.map((s) => slotCounts[s.key] || 0);
  const max = Math.max(...counts), min = Math.min(...counts), avg = Math.round(counts.reduce((a, b) => a + b, 0) / counts.length);
  const area = slots.filter((s, i) => i % 2 === 0).map((s) => ({ t: s.label, n: slotCounts[s.key] || 0 }));
  const teamData = teams.map((t) => ({ name: t.name, value: participants.filter((p) => p.teamIds.includes(t.id)).length, c: tcolor(t).bg })).filter((x) => x.value);
  const roleData = [{ k: "학생", n: participants.filter((p) => p.role === "student").length }, { k: "교사", n: participants.filter((p) => p.role === "teacher").length }, { k: "관리자", n: participants.filter((p) => p.role === "admin").length }];
  return <div>
    <PageTitle icon={BarChart3} title="운영 통계" sub="참석·구성 자동 분석" />
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr 1fr" : "repeat(4,1fr)", gap: 12, marginBottom: 18 }}>
      <BigStat label="전체 참가자" value={participants.length} unit="명" accent={C.primary} icon={Users} />
      <BigStat label="최대 동시참석" value={max} unit="명" accent={C.ok} icon={Activity} />
      <BigStat label="최소 동시참석" value={min} unit="명" accent={C.warn} icon={Activity} />
      <BigStat label="평균 참석" value={avg} unit="명" accent={C.primaryDeep} icon={BarChart3} />
    </div>
    <div style={{ ...card, padding: 16, marginBottom: 16 }}>
      <strong style={{ fontSize: 14, marginBottom: 14, display: "block" }}>시간대별 참석 추이</strong>
      <ResponsiveContainer width="100%" height={210}>
        <AreaChart data={area} margin={{ left: -22, right: 6, top: 4 }}>
          <defs><linearGradient id="g1" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={C.primary} stopOpacity={.35} /><stop offset="100%" stopColor={C.primary} stopOpacity={0} /></linearGradient></defs>
          <CartesianGrid strokeDasharray="3 3" stroke="#EEF2F6" vertical={false} />
          <XAxis dataKey="t" tick={{ fontSize: 9, fill: C.faint }} interval={Math.ceil(area.length / 6)} />
          <YAxis tick={{ fontSize: 10, fill: C.faint }} allowDecimals={false} />
          <Tooltip />
          <Area type="monotone" dataKey="n" stroke={C.primary} strokeWidth={2} fill="url(#g1)" name="인원" />
        </AreaChart>
      </ResponsiveContainer>
    </div>
    <div style={{ display: "grid", gridTemplateColumns: ctx.isMobile ? "1fr" : "1fr 1fr", gap: 16 }}>
      <div style={{ ...card, padding: 16 }}>
        <strong style={{ fontSize: 14, marginBottom: 14, display: "block" }}>팀별 인원 분포</strong>
        <ResponsiveContainer width="100%" height={210}>
          <BarChart data={teamData} margin={{ left: -24, right: 6 }}>
            <CartesianGrid strokeDasharray="3 3" stroke="#EEF2F6" vertical={false} />
            <XAxis dataKey="name" tick={{ fontSize: 10, fill: C.sub }} /><YAxis tick={{ fontSize: 10, fill: C.faint }} allowDecimals={false} /><Tooltip />
            <Bar dataKey="value" radius={[6, 6, 0, 0]} name="인원">{teamData.map((d, i) => <Cell key={i} fill={d.c} />)}</Bar>
          </BarChart>
        </ResponsiveContainer>
      </div>
      <div style={{ ...card, padding: 16 }}>
        <strong style={{ fontSize: 14, marginBottom: 14, display: "block" }}>구성 비율</strong>
        <ResponsiveContainer width="100%" height={210}>
          <PieChart>
            <Pie data={roleData} dataKey="n" nameKey="k" innerRadius={50} outerRadius={80} paddingAngle={3}>
              {roleData.map((d, i) => <Cell key={i} fill={[C.primary, C.ok, C.primaryDeep][i]} />)}
            </Pie><Tooltip />
          </PieChart>
        </ResponsiveContainer>
        <div style={{ display: "flex", justifyContent: "center", gap: 14 }}>{roleData.map((d, i) => <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, fontWeight: 700 }}><span style={{ width: 9, height: 9, borderRadius: 999, background: [C.primary, C.ok, C.primaryDeep][i] }} />{d.k} {d.n}</div>)}</div>
      </div>
    </div>
  </div>;
}

/* ============================ SETTINGS ============================ */
function SettingsView({ ctx, setRole }) {
  const { config, upd, canEdit, participants, schedule, slots, presenceAt, teams, getAvail } = ctx;
  const [f, setF] = useState(config);
  if (!canEdit) return <div><PageTitle icon={Settings} title="설정" /><div style={{ ...card, padding: 24, textAlign: "center", color: C.sub }}><Shield size={30} style={{ opacity: .4, marginBottom: 8 }} /><div style={{ fontWeight: 700 }}>관리자만 접근할 수 있습니다.</div></div></div>;
  const exportExcel = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(participants.map((p) => ({ 이름: p.name, 구분: p.role, 팀: p.teamIds.map((id) => teams.find((t) => t.id === id)?.name).join(","), 연락처: p.phone, 식단: p.dietary, 참석시간: getAvail(p).length, 참석요약: summarize(getAvail(p), slots).join(" / ") }))), "참가자");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(schedule.map((s) => ({ 요일: config.days[s.dayIdx], 시작: pad(s.startHour) + ":00", 종료: pad(s.endHour) + ":00", 일정: s.title, 유형: TYPE_META[s.type].label }))), "일정");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(slots.map((s) => ({ 시간: s.label, 인원: presenceAt(s.key).length }))), "시간대별인원");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(schedule.filter((s) => s.type === "meal").map((m) => ({ 요일: config.days[m.dayIdx], 식사: m.title, 식수: presenceAt(`${m.dayIdx}-${m.startHour}`).length }))), "식사");
    XLSX.writeFile(wb, `${config.name}_운영자료.xlsx`);
  };
  const resetDemo = () => { if (!confirm("모든 데이터를 예시 데이터로 초기화할까요?")) return; const s = seed(); Object.entries({ config: s.config, teams: s.teams, participants: s.participants, availability: s.availability, schedule: s.schedule, rooms: s.rooms, transport: s.transport, tasks: s.tasks, announcements: s.announcements }).forEach(([k, v]) => upd[k](v)); alert("초기화되었습니다."); };
  const clearAll = () => { if (!confirm("정말 모든 데이터를 비우시겠어요? 되돌릴 수 없습니다.")) return; upd.participants([]); upd.availability({}); upd.schedule([]); upd.rooms([]); upd.transport([]); upd.tasks({}); upd.announcements([]); };
  return <div>
    <PageTitle icon={Settings} title="설정" sub="수련회 기본 정보 · 데이터 관리" />
    <div style={{ ...card, padding: 16, marginBottom: 16 }}>
      <strong style={{ fontSize: 14, display: "block", marginBottom: 13 }}>수련회 정보</strong>
      <Field label="수련회 이름"><TextInput value={f.name} onChange={(e) => setF({ ...f, name: e.target.value })} /></Field>
      <Field label="슬로건"><TextInput value={f.subtitle} onChange={(e) => setF({ ...f, subtitle: e.target.value })} /></Field>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
        <Field label="시작 (목 기준 시각)"><Select value={f.startHour} onChange={(e) => setF({ ...f, startHour: +e.target.value })}>{Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{pad(h)}:00</option>)}</Select></Field>
        <Field label="종료 (토 기준 시각)"><Select value={f.endHour} onChange={(e) => setF({ ...f, endHour: +e.target.value })}>{Array.from({ length: 25 }, (_, h) => <option key={h} value={h}>{pad(h)}:00</option>)}</Select></Field>
      </div>
      <Field label="관리자 비밀번호"><TextInput value={f.adminPassword} onChange={(e) => setF({ ...f, adminPassword: e.target.value })} /></Field>
      <Btn onClick={() => { upd.config(f); alert("저장되었습니다."); }}><Check size={15} /> 저장</Btn>
    </div>
    <div style={{ ...card, padding: 16, marginBottom: 16 }}>
      <strong style={{ fontSize: 14, display: "block", marginBottom: 13 }}>내보내기</strong>
      <div style={{ display: "flex", gap: 9, flexWrap: "wrap" }}>
        <Btn variant="dark" onClick={exportExcel}><Download size={15} /> Excel 내보내기</Btn>
        <Btn variant="ghost" onClick={() => window.print()}><Download size={15} /> 인쇄 / PDF</Btn>
      </div>
    </div>
    <div style={{ ...card, padding: 16, borderColor: "#FECACA" }}>
      <strong style={{ fontSize: 14, display: "block", marginBottom: 4, color: C.danger }}>데이터 관리</strong>
      <div style={{ fontSize: 12.5, color: C.sub, marginBottom: 13 }}>이 대시보드의 데이터는 링크를 공유한 모든 사용자에게 동일하게 보입니다.</div>
      <div style={{ display: "flex", gap: 9, flexWrap: "wrap" }}>
        <Btn variant="ghost" onClick={resetDemo}>예시 데이터로 초기화</Btn>
        <Btn variant="danger" onClick={clearAll}><Trash2 size={14} /> 전체 비우기</Btn>
      </div>
    </div>
  </div>;
}

/* ============================ SHARED SMALL ============================ */
function IconBtn({ children, onClick, danger }) {
  return <button onClick={onClick} style={{ border: "none", background: danger ? "#FEF2F2" : C.alt, color: danger ? C.danger : C.sub, borderRadius: 8, width: 30, height: 30, cursor: "pointer", display: "grid", placeItems: "center", flexShrink: 0 }}>{children}</button>;
}
function FormActions({ onSave, onCancel }) {
  return <div style={{ display: "flex", gap: 9, marginTop: 6 }}>
    <Btn variant="ghost" onClick={onCancel} style={{ flex: 1 }}>취소</Btn>
    <Btn onClick={onSave} style={{ flex: 2 }}><Check size={15} /> 저장</Btn>
  </div>;
}
