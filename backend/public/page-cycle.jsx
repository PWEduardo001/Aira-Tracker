/* global React */
// CYCLE — overview of the current WISER cycle.

function CyclePage() {
  const stageProgress = [
    { stage: "w", label: "Who",         desc: "Identity statements declared, gifts and gratitudes named.", pct: 100 },
    { stage: "i", label: "Inspiration", desc: "Goals defined and tied to identities. Affirmations live.",  pct: 100 },
    { stage: "s", label: "Strategy",    desc: "Strategies and challenges mapped for each goal.",          pct: 80 },
    { stage: "e", label: "Execution",   desc: "Habits running, actions scheduled, tasks clearing.",       pct: 64 },
    { stage: "r", label: "Review",      desc: "Weekly reviews kept. Victories archived as you go.",      pct: 45 },
  ];

  return (
    <div className="main">
      <PageHeader
        eyebrow="The current cycle"
        title="Spring 2026 <em>Growth Cycle</em>"
        sub="A 90-day arc to become more devoted, more intentional, more useful in God's family. You are 71% through — and 100% becoming."
        right={
          <div style={{display: "flex", gap: 8}}>
            <button className="btn btn-ghost"><Icon name="edit" size={14} /> Edit cycle</button>
            <button className="btn btn-primary"><Icon name="refresh" size={14} /> Plan next cycle</button>
          </div>
        }
      />

      {/* Big arc */}
      <div className="card" style={{padding: "32px 36px", marginBottom: 24, display: "grid", gridTemplateColumns: "auto 1fr", gap: 36, alignItems: "center", background: "var(--bg-elevated)"}}>
        <ProgressRing value={CYCLE.progress} size={160} stroke={12} color="oklch(55% 0.12 268)" track="var(--bg-sunken)" label={CYCLE.progress + "%"} />
        <div>
          <div className="eyebrow" style={{marginBottom: 6}}>The arc</div>
          <div className="serif" style={{fontSize: 32, letterSpacing: "-0.02em", lineHeight: 1.18, marginBottom: 12, maxWidth: "30ch"}}>
            From <span style={{color: "var(--w)"}}>who you said you'd be</span> on March 1 — to <span style={{color: "var(--r)"}}>the man you'll meet</span> on May 31.
          </div>
          <div style={{display: "grid", gridTemplateColumns: "repeat(4, auto)", gap: 28, marginTop: 18}}>
            {[
              ["Days in",     "61"],
              ["Days left",   "26"],
              ["Victories",   VICTORIES.length],
              ["Logs kept",   "44 / 61"],
            ].map(([l, v]) => (
              <div key={l}>
                <div className="eyebrow" style={{marginBottom: 4}}>{l}</div>
                <div className="serif" style={{fontSize: 26, color: "var(--ink)"}}>{v}</div>
              </div>
            ))}
          </div>
        </div>
      </div>

      {/* Stage progress */}
      <SectionHeader eyebrow="The chain · WISER" title="Where you are in the cycle" />
      <div style={{display: "flex", flexDirection: "column", gap: 10, marginBottom: 28}}>
        {stageProgress.map((sp, i) => (
          <div key={sp.stage} className="card" style={{padding: 0, overflow: "hidden", display: "grid", gridTemplateColumns: "8px 88px 1fr 220px auto", alignItems: "center"}}>
            <div style={{height: "100%", background: `var(--${sp.stage})`}}></div>
            <div style={{padding: "22px 18px", display: "flex", alignItems: "center", gap: 14}}>
              <div className={"sb-stage-mark " + sp.stage} style={{width: 44, height: 44, fontSize: 22, borderRadius: 12}}>{sp.stage.toUpperCase()}</div>
            </div>
            <div style={{padding: "18px 8px"}}>
              <div className="serif" style={{fontSize: 22, letterSpacing: "-0.01em"}}>{sp.label}</div>
              <div style={{fontSize: 13.5, color: "var(--ink-muted)"}}>{sp.desc}</div>
            </div>
            <div style={{padding: "18px 18px"}}>
              <div style={{height: 6, background: "var(--bg-sunken)", borderRadius: 999, overflow: "hidden"}}>
                <div style={{height: "100%", width: sp.pct + "%", background: `var(--${sp.stage})`, borderRadius: 999, transition: "width 0.6s"}}></div>
              </div>
              <div style={{display: "flex", justifyContent: "space-between", marginTop: 6, fontSize: 11, color: "var(--ink-muted)"}}>
                <span>{sp.pct}% in motion</span>
                <span>{sp.pct === 100 ? "Settled" : "Tending"}</span>
              </div>
            </div>
            <div style={{padding: 18}}>
              <button className="btn btn-ghost" style={{fontSize: 13}}>Open <Icon name="chevron" size={12} /></button>
            </div>
          </div>
        ))}
      </div>

      {/* Identity strip */}
      <SectionHeader eyebrow="The three you're becoming" title="Identities at the heart of this cycle" />
      <div style={{display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14, marginBottom: 28}}>
        {IDENTITIES.map(id => {
          const c = idColor(id.id);
          const g = GOALS.find(goal => goal.identityId === id.id);
          return (
            <div key={id.id} className="card" style={{padding: 0, overflow: "hidden"}}>
              <div style={{height: 4, background: c.solid}}></div>
              <div style={{padding: "20px 22px"}}>
                <div className="serif" style={{fontSize: 22, color: c.deep, letterSpacing: "-0.015em"}}>{id.title}</div>
                <p className="affirmation" style={{fontSize: 15, color: "var(--ink-soft)", margin: "6px 0 14px"}}>"{id.statement}"</p>
                <div style={{padding: "10px 14px", background: c.soft, borderRadius: 10, fontSize: 13, color: c.deep}}>
                  <span style={{opacity: 0.6}}>Tied goal · </span>{g ? g.title.slice(0, 40) + "…" : "—"}
                </div>
                <div style={{display: "flex", justifyContent: "space-between", marginTop: 14}}>
                  <span className="eyebrow">Strength {id.strength}/10</span>
                  <StrengthBar value={id.strength} color={c.solid} max={10} />
                </div>
              </div>
            </div>
          );
        })}
      </div>

      <div className="coaching-prompt" style={{padding: "22px 26px", fontSize: 17}}>
        Cycles aren't deadlines. They're rhythms. The point isn't to finish them — it's to be <em>changed</em> by them.
      </div>
    </div>
  );
}

Object.assign(window, { CyclePage });
