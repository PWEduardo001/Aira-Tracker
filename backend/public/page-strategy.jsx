/* global React */
// STRATEGY page.

function StrategyPage() {
  const goal = GOALS.find(g => g.id === "g-1");
  const c = idColor(goal.identityId);
  const strategies = STRATEGIES.filter(s => s.goalId === "g-1");
  const challenges = CHALLENGES.filter(s => s.goalId === "g-1");

  return (
    <div className="main">
      <PageHeader
        stage="s"
        eyebrow="Strategy · stage 3 of WISER"
        title="Choose your <em>how.</em>"
        sub="A goal without a strategy is a wish. Strategy is where the soul of the goal meets the calendar of the week."
      />

      {/* Goal context strip */}
      <div className="card" style={{padding: "18px 24px", marginBottom: 20, display: "flex", alignItems: "center", gap: 18, background: c.soft, border: "1px solid transparent", position: "relative", overflow: "hidden"}}>
        <div style={{width: 6, alignSelf: "stretch", borderRadius: 3, background: c.solid, position: "absolute", left: 0, top: 0, bottom: 0}}></div>
        <div style={{flex: 1}}>
          <div className="eyebrow" style={{color: c.deep, marginBottom: 4}}>Strategizing for · {idTitle(goal.identityId)}</div>
          <div className="serif" style={{fontSize: 22, letterSpacing: "-0.015em", lineHeight: 1.15, color: c.deep}}>{goal.title}</div>
        </div>
        <select className="input" style={{width: 180, background: "white"}}>
          <option>This goal</option>
          <option>Morning rhythm</option>
          <option>Discipleship dinners</option>
        </select>
      </div>

      {/* Strategies grid */}
      <SectionHeader eyebrow="Your moves" title="Strategies"
                     action={<button className="btn"><Icon name="plus" size={14} /> New strategy</button>} />

      <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 36}}>
        {strategies.map(s => (
          <div key={s.id} className="card" style={{padding: "22px 24px", position: "relative"}}>
            <div style={{display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12}}>
              <div style={{display: "flex", alignItems: "center", gap: 10}}>
                <span style={{width: 28, height: 28, borderRadius: 8, background: c.soft, color: c.deep, display: "grid", placeItems: "center", fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 14, fontWeight: 500}}>{s.priority}</span>
                <div className="eyebrow" style={{color: c.deep}}>Priority {s.priority}</div>
              </div>
              <StatusPill status={s.status} />
            </div>
            <div className="serif" style={{fontSize: 21, letterSpacing: "-0.01em", lineHeight: 1.2, marginBottom: 8}}>{s.title}</div>
            <p style={{fontSize: 14, color: "var(--ink-soft)", lineHeight: 1.55, margin: 0}}>{s.desc}</p>

            <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 16, paddingTop: 14, borderTop: "1px solid var(--line-soft)"}}>
              <div style={{fontSize: 12, color: "var(--ink-faint)"}}>Last touched 3 days ago</div>
              <div style={{display: "flex", gap: 4}}>
                <button className="icon-btn"><Icon name="edit" /></button>
                <button className="icon-btn"><Icon name="trash" /></button>
              </div>
            </div>
          </div>
        ))}
      </div>

      {/* Foreseeable challenges */}
      <SectionHeader eyebrow="Be honest about the friction" title="Foreseeable challenges"
                     action={<button className="btn"><Icon name="plus" size={14} /> Name a challenge</button>} />

      <div style={{display: "flex", flexDirection: "column", gap: 12, marginBottom: 24}}>
        {challenges.map(ch => (
          <div key={ch.id} className="card" style={{padding: 0, overflow: "hidden"}}>
            <div style={{padding: "18px 24px", display: "flex", alignItems: "center", gap: 16, background: "var(--bg-sunken)", borderBottom: "1px solid var(--line-soft)"}}>
              <span style={{width: 36, height: 36, borderRadius: 10, background: ch.type === "Internal" ? "var(--w-soft)" : "var(--e-soft)", color: ch.type === "Internal" ? "var(--w-deep)" : "var(--e-deep)", display: "grid", placeItems: "center"}}>
                <Icon name={ch.type === "Internal" ? "user" : "bolt"} size={16} />
              </span>
              <div style={{flex: 1}}>
                <div style={{display: "flex", gap: 10, alignItems: "center", marginBottom: 2}}>
                  <span className={"pill " + (ch.type === "Internal" ? "w" : "e")}>{ch.type}</span>
                </div>
                <div className="serif" style={{fontSize: 19, letterSpacing: "-0.01em"}}>{ch.text}</div>
              </div>
            </div>

            <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 0}}>
              <div style={{padding: "18px 22px", borderRight: "1px solid var(--line-soft)"}}>
                <div className="eyebrow" style={{color: "var(--s-deep)", marginBottom: 6}}>↳ Solution</div>
                <p style={{fontSize: 14.5, color: "var(--ink-soft)", margin: 0, lineHeight: 1.55}}>{ch.solution}</p>
              </div>
              <div style={{padding: "18px 22px"}}>
                <div className="eyebrow" style={{color: "var(--ink-muted)", marginBottom: 6}}>↳ Backup plan</div>
                <p style={{fontSize: 14.5, color: "var(--ink-soft)", margin: 0, lineHeight: 1.55, fontStyle: "italic", fontFamily: "var(--font-display)"}}>{ch.backup}</p>
              </div>
            </div>
          </div>
        ))}
      </div>

      {/* Coaching prompts */}
      <div className="grid-2" style={{marginTop: 28}}>
        <div className="coaching-prompt s">
          What obstacle might stop you this week? Sketch the friction before it surprises you.
        </div>
        <div className="coaching-prompt s">
          What solution can you prepare <em>now</em>, in calm — so Tuesday-you doesn't have to be clever?
        </div>
      </div>
    </div>
  );
}

Object.assign(window, { StrategyPage });
