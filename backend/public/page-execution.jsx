/* global React */
// EXECUTION page — Habits, Key Actions, Tasks.

function ExecutionPage() {
  const [tab, setTab] = React.useState("habits");
  const [habits, setHabits] = React.useState(HABITS);
  const [taskDone, setTaskDone] = React.useState(Object.fromEntries(TASKS.map(t => [t.id, t.done])));

  return (
    <div className="main">
      <PageHeader
        stage="e"
        eyebrow="Execution · stage 4 of WISER"
        title="The <em>doing</em> of being."
        sub="Habits make the identity automatic. Actions move the goal forward. Tasks clear the path. Build the doing, gently."
      />

      <div className="seg" style={{marginBottom: 28}}>
        {[
          ["habits", "Habits", HABITS.filter(h => h.active).length],
          ["actions", "Key Actions", ACTIONS.length],
          ["tasks", "Tasks", TASKS.filter(t => !taskDone[t.id]).length],
        ].map(([k, label, count]) => (
          <button key={k} className={tab === k ? "on" : ""} onClick={() => setTab(k)}>
            {label} <span style={{opacity: 0.5, marginLeft: 6}}>{count}</span>
          </button>
        ))}
      </div>

      {/* HABITS */}
      {tab === "habits" && (
        <>
          <SectionHeader eyebrow="Made automatic, made you" title="Habits"
                         action={<button className="btn"><Icon name="plus" size={14} /> New habit</button>} />
          <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 28}}>
            {habits.map(h => {
              const c = goalIdentity(h.goalId);
              return (
                <div key={h.id} className="card" style={{padding: "20px 22px", opacity: h.active ? 1 : 0.6}}>
                  <div style={{display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 14}}>
                    <div style={{display: "flex", alignItems: "center", gap: 10}}>
                      <span style={{width: 8, height: 8, borderRadius: 50, background: c.solid}}></span>
                      <span className="eyebrow" style={{fontSize: 10.5}}>{goalTitle(h.goalId).slice(0, 38)}…</span>
                    </div>
                    <button onClick={() => setHabits(habits.map(x => x.id === h.id ? {...x, active: !x.active} : x))}
                            style={{width: 36, height: 22, borderRadius: 999, background: h.active ? "var(--s)" : "var(--line)", position: "relative", transition: "all 0.2s"}}>
                      <span style={{position: "absolute", top: 2, left: h.active ? 16 : 2, width: 18, height: 18, borderRadius: 50, background: "white", transition: "all 0.2s", boxShadow: "0 1px 3px rgba(0,0,0,.15)"}}></span>
                    </button>
                  </div>
                  <div className="serif" style={{fontSize: 21, letterSpacing: "-0.01em", lineHeight: 1.2, marginBottom: 12}}>{h.title}</div>

                  <div style={{display: "flex", gap: 8, marginBottom: 14}}>
                    <span className="pill"><span className="dot" style={{background: "var(--ink-faint)"}}></span>{h.frequency}</span>
                    <span style={{fontSize: 12, color: "var(--ink-faint)", fontStyle: "italic", alignSelf: "center"}}>23-day streak</span>
                  </div>

                  <div style={{padding: "10px 14px", background: "var(--bg-sunken)", borderRadius: 10, fontSize: 13, color: "var(--ink-muted)", fontStyle: "italic", fontFamily: "var(--font-display)"}}>
                    Minimum: {h.min}
                  </div>

                  {/* Mini streak dots */}
                  <div style={{display: "flex", gap: 4, marginTop: 14}}>
                    {Array.from({length: 14}).map((_, i) => (
                      <div key={i} style={{flex: 1, height: 22, borderRadius: 3, background: i < 11 ? c.solid : (i === 11 ? c.soft : "var(--line-soft)"), opacity: i < 11 ? (0.5 + (i / 22)) : 1}}></div>
                    ))}
                  </div>
                  <div style={{display: "flex", justifyContent: "space-between", marginTop: 6, fontSize: 11, color: "var(--ink-faint)"}}>
                    <span>2 weeks ago</span><span>today</span>
                  </div>
                </div>
              );
            })}
          </div>
        </>
      )}

      {/* ACTIONS */}
      {tab === "actions" && (
        <>
          <SectionHeader eyebrow="Appointments with your future" title="Key actions"
                         action={<button className="btn"><Icon name="plus" size={14} /> New action</button>} />
          <div style={{display: "flex", flexDirection: "column", gap: 12}}>
            {[["Today", "Today"], ["Tomorrow", "Tomorrow"]].map(([day]) => {
              const todays = ACTIONS.filter(a => a.date === day);
              if (!todays.length) return null;
              return (
                <div key={day}>
                  <div className="eyebrow" style={{marginBottom: 10, marginTop: 12}}>{day}</div>
                  <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                    {todays.map(a => {
                      const c = goalIdentity(a.goalId);
                      return (
                        <div key={a.id} className="card" style={{padding: "16px 20px", display: "grid", gridTemplateColumns: "80px 1fr auto auto", gap: 18, alignItems: "center"}}>
                          <div style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 18, color: "var(--ink-soft)"}}>{a.time}</div>
                          <div style={{borderLeft: "2px solid " + c.solid, paddingLeft: 14}}>
                            <div style={{fontSize: 16, fontWeight: 500, marginBottom: 3}}>{a.title}</div>
                            <div style={{fontSize: 12.5, color: "var(--ink-muted)"}}>
                              <span style={{color: c.deep, fontWeight: 500}}>{idTitle((GOALS.find(g => g.id === a.goalId)||{}).identityId)}</span>
                              {a.notes && <span style={{fontStyle: "italic"}}> · {a.notes}</span>}
                            </div>
                          </div>
                          <StatusPill status={a.status} />
                          <button className="icon-btn"><Icon name="edit" /></button>
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>
        </>
      )}

      {/* TASKS */}
      {tab === "tasks" && (
        <>
          <SectionHeader eyebrow="The small, clearing work" title="Tasks"
                         action={<button className="btn"><Icon name="plus" size={14} /> New task</button>} />
          <Card style={{padding: "8px 18px"}}>
            {TASKS.map((t, i) => {
              const done = taskDone[t.id];
              const c = goalIdentity(t.goalId);
              return (
                <div key={t.id} style={{display: "grid", gridTemplateColumns: "auto 1fr auto auto", gap: 16, alignItems: "center", padding: "14px 6px", borderBottom: i < TASKS.length - 1 ? "1px solid var(--line-soft)" : "none"}}>
                  <Checkbox checked={done} onChange={() => setTaskDone({...taskDone, [t.id]: !done})} />
                  <div>
                    <div style={{fontSize: 14.5, fontWeight: 500, color: done ? "var(--ink-muted)" : "var(--ink)", textDecoration: done ? "line-through" : "none", transition: "all 0.15s"}}>{t.title}</div>
                    <div style={{fontSize: 12.5, color: "var(--ink-muted)", marginTop: 2, display: "flex", gap: 8, alignItems: "center"}}>
                      <span style={{width: 6, height: 6, borderRadius: 50, background: c.solid}}></span>
                      <span>{goalTitle(t.goalId).slice(0, 50)}…</span>
                    </div>
                  </div>
                  <span style={{fontSize: 12.5, color: "var(--ink-muted)", fontStyle: "italic", fontFamily: "var(--font-display)"}}>{t.due}</span>
                  <button className="icon-btn"><Icon name="trash" /></button>
                </div>
              );
            })}
          </Card>
        </>
      )}
    </div>
  );
}

Object.assign(window, { ExecutionPage });
