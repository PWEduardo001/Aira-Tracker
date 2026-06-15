/* global React */
// REVIEW page — Daily log, Weekly review, Victory Archive.

function ReviewPage() {
  const [tab, setTab] = React.useState("victories");

  return (
    <div className="main">
      <PageHeader
        stage="r"
        eyebrow="Review · stage 5 of WISER"
        title="Look back. <em>Become whole.</em>"
        sub="Unreviewed days drift. Review is how a season becomes a story — and a story becomes a self."
      />

      <div className="tabs">
        <button className={tab === "victories" ? "on" : ""} onClick={() => setTab("victories")}>Victory archive</button>
        <button className={tab === "daily" ? "on" : ""} onClick={() => setTab("daily")}>Daily log</button>
        <button className={tab === "weekly" ? "on" : ""} onClick={() => setTab("weekly")}>Weekly review</button>
      </div>

      {tab === "victories" && <VictoryArchive />}
      {tab === "daily" && <DailyLogTab />}
      {tab === "weekly" && <WeeklyReviewTab />}
    </div>
  );
}

// ───────── Victory Archive ─────────
function VictoryArchive() {
  const [filter, setFilter] = React.useState("all");
  const [typeFilter, setTypeFilter] = React.useState("all");

  const filtered = VICTORIES.filter(v => {
    if (filter !== "all" && v.identityId !== filter) return false;
    if (typeFilter !== "all" && v.type !== typeFilter) return false;
    return true;
  });

  const TYPES = ["Habit", "Action", "Breakthrough", "Spiritual", "Relational"];

  return (
    <div>
      {/* Stats strip */}
      <div style={{display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 26}}>
        {[
          { label: "Total victories", value: VICTORIES.length, sub: "this cycle", color: "var(--r)" },
          { label: "Last claimed", value: "6 days", sub: "ago — claim one today?", color: "var(--i)" },
          { label: "Strongest identity", value: "Husband", sub: "5 victories tied here", color: "var(--e)" },
          { label: "Longest streak", value: "11 days", sub: "of daily wins", color: "var(--s)" },
        ].map((s, i) => (
          <div key={i} className="card" style={{padding: "18px 20px"}}>
            <div className="eyebrow" style={{marginBottom: 8}}>{s.label}</div>
            <div className="serif" style={{fontSize: 28, letterSpacing: "-0.02em", color: s.color, lineHeight: 1.1}}>{s.value}</div>
            <div style={{fontSize: 12.5, color: "var(--ink-muted)", marginTop: 4, fontStyle: "italic"}}>{s.sub}</div>
          </div>
        ))}
      </div>

      {/* Filters */}
      <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18, flexWrap: "wrap", gap: 12}}>
        <div style={{display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center"}}>
          <span className="eyebrow" style={{marginRight: 6}}>By identity</span>
          <button onClick={() => setFilter("all")} className="pill" style={filter === "all" ? {background: "var(--ink)", color: "var(--bg)"} : {}}>
            All
          </button>
          {IDENTITIES.map(id => {
            const c = idColor(id.id);
            const on = filter === id.id;
            return (
              <button key={id.id} onClick={() => setFilter(id.id)} className={"pill " + (on ? "" : "")}
                      style={{background: on ? c.solid : c.soft, color: on ? "white" : c.deep, borderColor: "transparent"}}>
                <span style={{width: 6, height: 6, borderRadius: 50, background: on ? "white" : c.solid}}></span>
                {id.title}
              </button>
            );
          })}
        </div>

        <div style={{display: "flex", gap: 6, alignItems: "center"}}>
          <span className="eyebrow" style={{marginRight: 6}}>By type</span>
          <button onClick={() => setTypeFilter("all")} className="pill" style={typeFilter === "all" ? {background: "var(--ink)", color: "var(--bg)"} : {}}>
            All
          </button>
          {TYPES.map(t => (
            <button key={t} onClick={() => setTypeFilter(t)} className="pill" style={typeFilter === t ? {background: "var(--ink)", color: "var(--bg)"} : {}}>{t}</button>
          ))}
        </div>
      </div>

      {/* Grid */}
      <div style={{display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 14}}>
        {filtered.map(v => {
          const c = idColor(v.identityId);
          return (
            <div key={v.id} className="card" style={{padding: 0, overflow: "hidden", display: "flex", flexDirection: "column", position: "relative"}}>
              <div style={{position: "absolute", top: 14, right: 14, color: c.solid, opacity: 0.18}}>
                <Icon name="trophy" size={50} stroke={1.2} />
              </div>
              <div style={{height: 4, background: c.solid}}></div>
              <div style={{padding: "20px 22px 18px", display: "flex", flexDirection: "column", flex: 1}}>
                <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14}}>
                  <span className="pill" style={{background: c.soft, color: c.deep, borderColor: "transparent"}}>
                    <span className="dot" style={{background: c.solid}}></span>
                    {idTitle(v.identityId).split(" ")[0]}
                  </span>
                  <span style={{fontSize: 11, color: "var(--ink-faint)", letterSpacing: "0.05em"}}>{v.type.toUpperCase()}</span>
                </div>

                <p className="affirmation" style={{fontSize: 17, color: "var(--ink)", lineHeight: 1.3, margin: "0 0 18px", flex: 1, position: "relative"}}>
                  "{v.text}"
                </p>

                <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", paddingTop: 12, borderTop: "1px solid var(--line-soft)"}}>
                  <span style={{fontSize: 12, color: "var(--ink-muted)", fontFamily: "var(--font-display)", fontStyle: "italic"}}>{v.date}</span>
                  <button className="icon-btn" style={{width: 26, height: 26}}><Icon name="heart" size={13} /></button>
                </div>
              </div>
            </div>
          );
        })}
      </div>

      {filtered.length === 0 && (
        <div style={{padding: "60px 20px", textAlign: "center", color: "var(--ink-muted)", fontStyle: "italic", fontFamily: "var(--font-display)", fontSize: 18}}>
          No victories with these filters yet. <span style={{color: "var(--r-deep)"}}>Today is a good day to claim one.</span>
        </div>
      )}
    </div>
  );
}

// ───────── Daily log tab ─────────
function DailyLogTab() {
  return (
    <div>
      <Card style={{padding: "26px 28px", marginBottom: 24}}>
        <div className="card-h">
          <h3>Today's log · {USER.today}</h3>
          <button className="btn btn-ghost"><Icon name="plus" size={13} /> Save & start tomorrow</button>
        </div>
        <p className="coaching-prompt r" style={{marginBottom: 18}}>
          Two minutes of honesty before bed is worth more than two hours of planning before dawn.
        </p>

        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18}}>
          <div>
            <div className="field-label">Energy level</div>
            <div className="energy-bar">
              {["🪫","😴","😌","🙂","😊","✨","🔥"].map((e, i) => (
                <button key={i} className={i === 4 ? "on" : ""}>{e}</button>
              ))}
            </div>
          </div>
          <div>
            <div className="field-label">Did you say your affirmation?</div>
            <div style={{display: "flex", gap: 8}}>
              <button className="btn" style={{background: "var(--s-soft)", color: "var(--s-deep)", flex: 1, justifyContent: "center"}}>Yes, out loud</button>
              <button className="btn btn-ghost" style={{flex: 1, justifyContent: "center"}}>Not yet</button>
            </div>
          </div>
          <div>
            <div className="field-label">Victory of the day</div>
            <input className="input" defaultValue="Closed the laptop at 5:30 to be present at dinner." />
          </div>
          <div>
            <div className="field-label">Lesson learned</div>
            <input className="input" defaultValue="My family doesn't need more of me. They need the better me." />
          </div>
          <div style={{gridColumn: "span 2"}}>
            <div className="field-label">Tomorrow's focus</div>
            <input className="input" defaultValue="Be the first to apologize if it comes to that. Stay soft." />
          </div>
        </div>
      </Card>

      <SectionHeader eyebrow="Past logs" title="The trail you're leaving" />
      <div style={{display: "flex", flexDirection: "column", gap: 12}}>
        {DAILY_LOGS.map(log => (
          <div key={log.id} className="card" style={{padding: "20px 24px", display: "grid", gridTemplateColumns: "140px 1fr 1fr auto", gap: 22, alignItems: "center"}}>
            <div>
              <div className="serif" style={{fontSize: 17, letterSpacing: "-0.01em"}}>{log.date.split(",")[0]}</div>
              <div style={{fontSize: 11, color: "var(--ink-muted)"}}>{log.date.split(",")[1]}</div>
            </div>
            <div>
              <div className="eyebrow" style={{marginBottom: 4, color: "var(--r-deep)"}}>Victory</div>
              <div style={{fontSize: 14.5, color: "var(--ink)", fontFamily: "var(--font-display)", fontStyle: "italic"}}>"{log.victory}"</div>
            </div>
            <div>
              <div className="eyebrow" style={{marginBottom: 4}}>Lesson</div>
              <div style={{fontSize: 14, color: "var(--ink-soft)"}}>{log.lesson}</div>
            </div>
            <div style={{display: "flex", alignItems: "center", gap: 10}}>
              <div style={{textAlign: "center"}}>
                <div style={{fontSize: 22}}>{["🪫","😴","😌","🙂","😊","✨","🔥"][log.energy - 1]}</div>
                <div className="eyebrow" style={{fontSize: 9.5}}>Energy {log.energy}</div>
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ───────── Weekly review tab ─────────
function WeeklyReviewTab() {
  return (
    <div>
      <Card style={{padding: "26px 28px", marginBottom: 24}}>
        <div className="card-h">
          <h3>This week's review · in progress</h3>
          <span className="pill r"><span className="dot"></span>4 / 5 fields</span>
        </div>
        <p className="coaching-prompt r" style={{marginBottom: 18}}>
          Wins remind you you're moving. Misses keep you humble. Lessons turn both into wisdom.
        </p>
        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18}}>
          <div>
            <div className="field-label">Wins</div>
            <textarea className="textarea" defaultValue="First date night happened. Morning rhythm held 4 of 5." />
          </div>
          <div>
            <div className="field-label">Misses</div>
            <textarea className="textarea" defaultValue="Snapped at Eli over the iPad on Wednesday. Voice note skipped twice." />
          </div>
          <div>
            <div className="field-label">Lessons</div>
            <textarea className="textarea" defaultValue="When I'm tired, I default to control. The fix isn't more discipline — it's earlier rest." />
          </div>
          <div>
            <div className="field-label">Adjustment for next week</div>
            <textarea className="textarea" defaultValue="11pm shutdown. No screens after 10. One earlier date night." />
          </div>
          <div style={{gridColumn: "span 2"}}>
            <div className="field-label">A victory to share aloud · with God, your spouse, or a friend</div>
            <textarea className="textarea" placeholder="Speak it. Don't keep it to yourself." style={{fontFamily: "var(--font-display)", fontStyle: "italic"}} />
          </div>
        </div>
      </Card>

      <SectionHeader eyebrow="Past reviews" title="Weeks behind you" />
      <div style={{display: "flex", flexDirection: "column", gap: 10}}>
        {WEEKLY_REVIEWS.map(wr => (
          <Collapsible key={wr.id} title={wr.week} eyebrow="Weekly review" accent="r"
                       badge={<span className="pill r"><span className="dot"></span>Complete</span>}>
            <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginTop: 10}}>
              <div><div className="eyebrow" style={{color: "var(--s-deep)", marginBottom: 4}}>Wins</div><p style={{margin: 0, fontSize: 14.5, color: "var(--ink-soft)"}}>{wr.wins}</p></div>
              <div><div className="eyebrow" style={{color: "var(--e-deep)", marginBottom: 4}}>Misses</div><p style={{margin: 0, fontSize: 14.5, color: "var(--ink-soft)"}}>{wr.misses}</p></div>
              <div><div className="eyebrow" style={{marginBottom: 4}}>Lessons</div><p style={{margin: 0, fontSize: 14.5, color: "var(--ink-soft)"}}>{wr.lessons}</p></div>
              <div><div className="eyebrow" style={{marginBottom: 4}}>Adjustment</div><p style={{margin: 0, fontSize: 14.5, color: "var(--ink-soft)"}}>{wr.adjustment}</p></div>
              <div style={{gridColumn: "span 2", paddingTop: 14, borderTop: "1px solid var(--line-soft)"}}>
                <div className="eyebrow" style={{color: "var(--r-deep)", marginBottom: 6}}>Victory shared</div>
                <p className="affirmation" style={{fontSize: 18, color: "var(--r-deep)", margin: 0}}>"{wr.share}"</p>
              </div>
            </div>
          </Collapsible>
        ))}
      </div>
    </div>
  );
}

Object.assign(window, { ReviewPage });
