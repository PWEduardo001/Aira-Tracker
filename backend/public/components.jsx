/* global React */
// Shared components for WISER Goals.

const { useState, useMemo, useEffect, useRef } = React;

// ───────── Icons (hand-tuned, minimal stroke) ─────────
const Icon = ({ name, size = 16, stroke = 1.6 }) => {
  const paths = {
    home:    <><path d="M3 11.5 12 4l9 7.5"/><path d="M5 10v9h14v-9"/></>,
    calendar:<><rect x="3.5" y="5" width="17" height="15.5" rx="2"/><path d="M3.5 9.5h17"/><path d="M8 3v4M16 3v4"/></>,
    user:    <><circle cx="12" cy="8.5" r="3.5"/><path d="M5 20c1.5-3.5 4.2-5 7-5s5.5 1.5 7 5"/></>,
    flag:    <><path d="M5 21V4"/><path d="M5 4c5-2 7 2 12 0v9c-5 2-7-2-12 0"/></>,
    compass: <><circle cx="12" cy="12" r="9"/><path d="M14.5 9.5 13 13l-3.5 1.5L11 11z"/></>,
    bolt:    <><path d="M13 3 5 14h6l-1 7 8-11h-6l1-7z"/></>,
    trophy:  <><path d="M8 4h8v4a4 4 0 0 1-8 0V4z"/><path d="M16 5h3v2a3 3 0 0 1-3 3M8 5H5v2a3 3 0 0 0 3 3"/><path d="M10 13h4l-.5 4h-3z"/><path d="M8 20h8"/></>,
    refresh: <><path d="M3 12a9 9 0 0 1 16-5.5"/><path d="M21 4v4h-4"/><path d="M21 12a9 9 0 0 1-16 5.5"/><path d="M3 20v-4h4"/></>,
    plus:    <><path d="M12 5v14M5 12h14"/></>,
    edit:    <><path d="M4 20h4l10-10-4-4L4 16v4z"/><path d="M14 6l4 4"/></>,
    trash:   <><path d="M4 7h16"/><path d="M9 7V4h6v3"/><path d="M6 7v13h12V7"/></>,
    chevron: <path d="M9 6l6 6-6 6"/>,
    chevDown:<path d="M6 9l6 6 6-6"/>,
    check:   <path d="M5 12l5 5L20 7"/>,
    sparkle: <><path d="M12 3v6M12 15v6M3 12h6M15 12h6"/><path d="M7 7l3 3M14 14l3 3M7 17l3-3M14 10l3-3"/></>,
    heart:   <path d="M12 20s-7-4.5-7-10a4 4 0 0 1 7-2.6A4 4 0 0 1 19 10c0 5.5-7 10-7 10z"/>,
    book:    <><path d="M4 4h7v16H4z"/><path d="M11 4h7v16h-7z"/><path d="M11 4v16"/></>,
    arrow:   <><path d="M5 12h14"/><path d="M13 6l6 6-6 6"/></>,
    settings:<><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1A1.7 1.7 0 0 0 9 19.4a1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1A1.7 1.7 0 0 0 4.6 9a1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9c0 .6.3 1.2.9 1.4"/></>,
    dot:     <circle cx="12" cy="12" r="2"/>,
    quote:   <><path d="M7 7h4v4H7c0 3 1 4 3 5v2c-4-1-6-3-6-7V7zm9 0h4v4h-4c0 3 1 4 3 5v2c-4-1-6-3-6-7V7z"/></>,
  };
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={stroke} strokeLinecap="round" strokeLinejoin="round">{paths[name]}</svg>
  );
};

// ───────── Sidebar / Navigation ─────────
const NAV_ITEMS = [
  { id: "today",     label: "Today",       stage: null, icon: "home"     },
  { id: "cycle",     label: "Cycle",       stage: null, icon: "refresh"  },
  { id: "who",       label: "Who",         stage: "w",  letter: "W"      },
  { id: "goals",     label: "Inspiration", stage: "i",  letter: "I"      },
  { id: "strategy",  label: "Strategy",    stage: "s",  letter: "S"      },
  { id: "execution", label: "Execution",   stage: "e",  letter: "E"      },
  { id: "review",    label: "Review",      stage: "r",  letter: "R"      },
];

function Sidebar({ active, onNav }) {
  return (
    <aside className="sidebar">
      <div className="sb-brand">
        <img src="assets/wiser-logo-white.png" alt="WISER"
             style={{height: 44, width: "auto", display: "block", maxWidth: "none"}} />
      </div>

      <div>
        <div className="sb-section-label">Daily</div>
        <nav className="sb-nav">
          {NAV_ITEMS.slice(0, 2).map(n => (
            <button key={n.id} className={"sb-nav-item" + (active === n.id ? " active" : "")} onClick={() => onNav(n.id)}>
              <span className="sb-stage-mark muted"><Icon name={n.icon} size={14} /></span>
              <span>{n.label}</span>
              <span style={{opacity: 0.4}}><Icon name="chevron" size={12} /></span>
            </button>
          ))}
        </nav>
      </div>

      <div>
        <div className="sb-section-label">The WISER chain</div>
        <nav className="sb-nav">
          {NAV_ITEMS.slice(2).map(n => (
            <button key={n.id} className={"sb-nav-item" + (active === n.id ? " active" : "")} onClick={() => onNav(n.id)}>
              <span className={"sb-stage-mark " + n.stage}>{n.letter}</span>
              <span>{n.label}</span>
              <span style={{opacity: 0.4}}><Icon name="chevron" size={12} /></span>
            </button>
          ))}
        </nav>
      </div>

      <div className="sb-cycle-card">
        <div className="sb-cycle-label">Active cycle</div>
        <div className="sb-cycle-name">{CYCLE.name}</div>
        <div className="sb-cycle-bar"><span style={{width: CYCLE.progress + "%"}}></span></div>
        <div className="sb-cycle-meta"><span>{CYCLE.start}</span><span>{CYCLE.progress}% in</span><span>{CYCLE.end}</span></div>
      </div>
    </aside>
  );
}

// ───────── Page header ─────────
function PageHeader({ stage, eyebrow, title, sub, right }) {
  return (
    <div className="page-header-row">
      <div style={{maxWidth: "70ch"}}>
        <div className="page-eyebrow">
          <span className="dotline"></span>
          {stage && <span className={"sb-stage-mark " + stage} style={{width: 18, height: 18, fontSize: 11, borderRadius: 5}}>{stage.toUpperCase()}</span>}
          <span>{eyebrow}</span>
        </div>
        <h1 className="page-title" dangerouslySetInnerHTML={{__html: title}} />
        {sub && <p className="page-sub">{sub}</p>}
      </div>
      {right && <div>{right}</div>}
    </div>
  );
}

// ───────── Progress ring ─────────
function ProgressRing({ value, size = 56, stroke = 5, color = "var(--ink)", track = "var(--line)", label }) {
  const r = (size - stroke) / 2;
  const c = 2 * Math.PI * r;
  const dash = c * (value / 100);
  return (
    <div className="progress-ring-wrap" style={{width: size, height: size}}>
      <svg width={size} height={size} style={{transform: "rotate(-90deg)"}}>
        <circle cx={size/2} cy={size/2} r={r} stroke={track} strokeWidth={stroke} fill="none" />
        <circle cx={size/2} cy={size/2} r={r} stroke={color} strokeWidth={stroke} fill="none"
                strokeDasharray={`${dash} ${c}`} strokeLinecap="round" style={{transition: "stroke-dasharray 0.6s ease"}} />
      </svg>
      {label !== undefined && <span className="label" style={{fontSize: Math.max(12, size/4)}}>{label}</span>}
    </div>
  );
}

// ───────── Strength bar (1–10) ─────────
function StrengthBar({ value, color, max = 10 }) {
  return (
    <div className="strength-bar" style={{color}}>
      {Array.from({length: max}).map((_, i) => (
        <span key={i} className={i < value ? "on" : ""} />
      ))}
    </div>
  );
}

// ───────── Checkbox ─────────
function Checkbox({ checked, onChange, size }) {
  return (
    <button className={"check" + (checked ? " checked" : "")} onClick={() => onChange(!checked)} style={size ? {width: size, height: size, borderRadius: size / 3} : null}>
      <svg viewBox="0 0 16 16"><path d="M3 8l3.5 3.5L13 4" fill="none" strokeLinecap="round" strokeLinejoin="round"/></svg>
    </button>
  );
}

// ───────── Status pill helper ─────────
function StatusPill({ status }) {
  const map = {
    "Done":      { dot: "var(--s)",       bg: "var(--s-soft)",  fg: "var(--s-deep)" },
    "Planned":   { dot: "var(--ink-faint)", bg: "var(--bg-sunken)", fg: "var(--ink-soft)" },
    "Missed":    { dot: "var(--e)",       bg: "var(--e-soft)",  fg: "var(--e-deep)" },
    "Active":    { dot: "var(--w)",       bg: "var(--w-soft)",  fg: "var(--w-deep)" },
    "Completed": { dot: "var(--s)",       bg: "var(--s-soft)",  fg: "var(--s-deep)" },
    "Paused":    { dot: "var(--ink-faint)", bg: "var(--bg-sunken)", fg: "var(--ink-soft)" },
    "Not Started":{dot: "var(--ink-faint)", bg: "var(--bg-sunken)", fg: "var(--ink-soft)" },
    "Draft":     { dot: "var(--ink-faint)", bg: "var(--bg-sunken)", fg: "var(--ink-soft)" },
  };
  const c = map[status] || map["Planned"];
  return (
    <span className="pill" style={{background: c.bg, color: c.fg, borderColor: "transparent"}}>
      <span className="dot" style={{background: c.dot}}></span>
      {status}
    </span>
  );
}

// ───────── Identity color helpers ─────────
const idColor = (idid) => IDENTITY_COLOR[idid] || IDENTITY_COLOR["id-1"];
const idTitle = (idid) => (IDENTITIES.find(i => i.id === idid) || {}).title || "";
const goalTitle = (gid) => (GOALS.find(g => g.id === gid) || {}).title || "";
const goalIdentity = (gid) => {
  const g = GOALS.find(x => x.id === gid);
  return g ? idColor(g.identityId) : idColor("id-1");
};

// ───────── Greeting helper (time of day) ─────────
const greeting = () => {
  const h = new Date().getHours();
  if (h < 5) return "Still up";
  if (h < 12) return "Good morning";
  if (h < 17) return "Good afternoon";
  if (h < 21) return "Good evening";
  return "Tonight";
};

// ───────── Card ─────────
function Card({ stage, className, style, children }) {
  return (
    <div className={"card" + (className ? " " + className : "")} style={style}>
      {stage && <div className={"stage-bar " + stage}></div>}
      {children}
    </div>
  );
}

// ───────── Emotion chip selector ─────────
const EMOTIONS = ["Joyful", "Grateful", "Confident", "Peaceful", "Alive", "Surrendered", "Brave"];

// ───────── Section header inside a page ─────────
function SectionHeader({ eyebrow, title, action }) {
  return (
    <div style={{display: "flex", justifyContent: "space-between", alignItems: "flex-end", marginBottom: 16, marginTop: 8}}>
      <div>
        {eyebrow && <div className="eyebrow" style={{marginBottom: 4}}>{eyebrow}</div>}
        <div className="serif" style={{fontSize: 24, letterSpacing: "-0.01em"}}>{title}</div>
      </div>
      {action}
    </div>
  );
}

// ───────── Collapsible card ─────────
function Collapsible({ defaultOpen = false, title, eyebrow, accent, children, badge }) {
  const [open, setOpen] = useState(defaultOpen);
  return (
    <div className="card" style={{padding: 0, overflow: "hidden"}}>
      {accent && <div className={"stage-bar " + accent}></div>}
      <button onClick={() => setOpen(!open)} style={{width: "100%", display: "flex", alignItems: "center", justifyContent: "space-between", padding: "18px 22px", textAlign: "left"}}>
        <div>
          {eyebrow && <div className="eyebrow" style={{marginBottom: 4}}>{eyebrow}</div>}
          <div className="serif" style={{fontSize: 22, letterSpacing: "-0.01em"}}>{title}</div>
        </div>
        <div style={{display: "flex", alignItems: "center", gap: 12}}>
          {badge}
          <span style={{color: "var(--ink-muted)", transition: "transform 0.2s", transform: open ? "rotate(180deg)" : "rotate(0deg)"}}><Icon name="chevDown" /></span>
        </div>
      </button>
      {open && <div style={{padding: "0 22px 22px"}}>{children}</div>}
    </div>
  );
}

Object.assign(window, {
  Icon, Sidebar, PageHeader, ProgressRing, StrengthBar, Checkbox,
  StatusPill, Card, SectionHeader, Collapsible,
  NAV_ITEMS, EMOTIONS, idColor, idTitle, goalTitle, goalIdentity, greeting,
});
