/* global React */
// Today Dashboard — the heart of the app.

const { useState: useStateToday, useEffect: useEffectToday } = React;

function TodayPage() {
  const [identityIdx, setIdentityIdx] = useStateToday(1); // start on Intentional Husband (matches sample affirmation)
  const [affirmSaid, setAffirmSaid] = useStateToday(false);
  const [habitsDone, setHabitsDone] = useStateToday({ "h-1": false, "h-2": true, "h-3": false, "h-4": false });
  const [actionStatus, setActionStatus] = useStateToday({});
  const [energy, setEnergy] = useStateToday(5);
  const [victoryText, setVictoryText] = useStateToday("");
  const [lessonText, setLessonText] = useStateToday("");
  const [showVictoryModal, setShowVictoryModal] = useStateToday(false);

  const identity = IDENTITIES[identityIdx];
  const identityColor = idColor(identity.id);
  const activeGoal = GOALS.find(g => g.identityId === identity.id) || GOALS[0];
  const todaysHabits = HABITS.filter(h => h.active);
  const todaysActions = ACTIONS.filter(a => a.date === "Today");

  // Cycle through identities every 15s on a soft fade, can be tapped to advance
  useEffectToday(() => {
    const t = setInterval(() => setIdentityIdx(i => (i + 1) % IDENTITIES.length), 15000);
    return () => clearInterval(t);
  }, []);

  const habitsCompleted = Object.values(habitsDone).filter(Boolean).length;

  return (
    <div className="main">
      {/* Greeting */}
      <div className="page-header-row">
        <div>
          <div className="page-eyebrow"><span className="dotline"></span>{USER.today}</div>
          <h1 className="page-title">
            {greeting()},<br />
            <em>{USER.name}.</em>
          </h1>
          <p className="page-sub">You are not behind. You are right on time.</p>
        </div>

        <div style={{display: "flex", alignItems: "center", gap: 20, background: "var(--bg-elevated)", border: "1px solid var(--line-soft)", borderRadius: 18, padding: "14px 18px"}}>
          <ProgressRing value={CYCLE.progress} size={62} stroke={5}
                        color={`oklch(55% 0.12 ${identityColor.hue})`}
                        label={CYCLE.progress + ""} />
          <div>
            <div className="eyebrow" style={{marginBottom: 4}}>Current cycle</div>
            <div className="serif" style={{fontSize: 19, letterSpacing: "-0.01em", lineHeight: 1.15}}>{CYCLE.name}</div>
            <div style={{fontSize: 12.5, color: "var(--ink-muted)", marginTop: 2}}>{CYCLE.start} → {CYCLE.end} · {100 - CYCLE.progress}% remains</div>
          </div>
        </div>
      </div>

      {/* Identity of the day + Today's Affirmation — hero pair */}
      <div style={{display: "grid", gridTemplateColumns: "1fr 1.4fr", gap: 18, marginBottom: 18}}>
        {/* Identity of the day */}
        <div className="card" style={{padding: 0, overflow: "hidden", display: "flex", flexDirection: "column"}}>
          <div style={{background: identityColor.soft, padding: "20px 22px 18px"}}>
            <div className="eyebrow" style={{color: identityColor.deep, marginBottom: 6}}>Identity of the day</div>
            <div className="serif" style={{fontSize: 28, letterSpacing: "-0.02em", color: identityColor.deep, lineHeight: 1.05}}>
              {identity.title}
            </div>
          </div>
          <div style={{padding: "20px 22px", flex: 1, display: "flex", flexDirection: "column", justifyContent: "space-between"}}>
            <p className="affirmation" style={{fontSize: 19, margin: 0, color: "var(--ink-soft)"}}>{identity.statement}</p>
            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", marginTop: 18}}>
              <div>
                <div className="eyebrow" style={{fontSize: 10.5, marginBottom: 4}}>Strength · {identity.strength}/10</div>
                <StrengthBar value={identity.strength} color={identityColor.solid} />
              </div>
              <div style={{display: "flex", gap: 4}}>
                {IDENTITIES.map((id, i) => (
                  <button key={id.id} onClick={() => setIdentityIdx(i)}
                          style={{width: 8, height: 8, borderRadius: 4, background: i === identityIdx ? identityColor.solid : "var(--line)", transition: "all 0.2s", padding: 0}} />
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* Today's affirmation — large */}
        <div className="card" style={{background: identityColor.soft, border: "1px solid transparent", padding: "28px 32px", display: "flex", flexDirection: "column", justifyContent: "space-between", position: "relative", overflow: "hidden"}}>
          <div style={{position: "absolute", right: -20, top: -20, color: identityColor.solid, opacity: 0.1}}>
            <Icon name="quote" size={120} stroke={1} />
          </div>
          <div className="eyebrow" style={{color: identityColor.deep}}>Today's affirmation · say it out loud</div>
          <p className="affirmation" style={{fontSize: 28, lineHeight: 1.22, color: identityColor.deep, margin: "18px 0 22px", maxWidth: "26ch"}}>
            "{activeGoal.affirmation || `I am ${identity.title.toLowerCase()}, and I feel so grateful to be becoming.`}"
          </p>
          <div style={{display: "flex", gap: 10, alignItems: "center"}}>
            <button onClick={() => setAffirmSaid(!affirmSaid)}
                    style={{display: "inline-flex", alignItems: "center", gap: 10, padding: "10px 16px", borderRadius: 10,
                            background: affirmSaid ? identityColor.deep : "var(--bg-elevated)",
                            color: affirmSaid ? "white" : identityColor.deep,
                            border: "1px solid " + (affirmSaid ? "transparent" : "oklch(85% 0.04 " + identityColor.hue + ")"),
                            fontSize: 14, fontWeight: 500, transition: "all 0.2s"}}>
              <Icon name={affirmSaid ? "check" : "heart"} size={14} />
              {affirmSaid ? "I said this today" : "I said this today"}
            </button>
            <span style={{fontSize: 12.5, color: identityColor.deep, opacity: 0.7, fontStyle: "italic"}}>
              {affirmSaid ? "3 days in a row · keep going" : "Saying it shapes you"}
            </span>
          </div>
        </div>
      </div>

      {/* Habits + actions row */}
      <div style={{display: "grid", gridTemplateColumns: "1.1fr 1fr", gap: 18, marginBottom: 18}}>
        {/* Habits */}
        <Card>
          <div className="card-h">
            <h3>Habits due today</h3>
            <span className="pill"><span className="dot" style={{background: "var(--s)"}}></span>{habitsCompleted} of {todaysHabits.length}</span>
          </div>
          <div style={{display: "flex", flexDirection: "column", gap: 2, marginTop: 6}}>
            {todaysHabits.map(h => {
              const checked = habitsDone[h.id];
              const goalC = goalIdentity(h.goalId);
              return (
                <div key={h.id} onClick={() => setHabitsDone({...habitsDone, [h.id]: !checked})}
                        style={{display: "grid", gridTemplateColumns: "auto 1fr auto", gap: 14, alignItems: "center", padding: "12px 6px", borderRadius: 10, cursor: "pointer", transition: "background 0.15s"}}
                        onMouseEnter={e => e.currentTarget.style.background = "var(--bg-sunken)"}
                        onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                  <Checkbox checked={checked} onChange={() => setHabitsDone({...habitsDone, [h.id]: !checked})} />
                  <div>
                    <div style={{fontSize: 14.5, fontWeight: 500, color: checked ? "var(--ink-muted)" : "var(--ink)", textDecoration: checked ? "line-through" : "none", transition: "all 0.15s"}}>{h.title}</div>
                    <div style={{fontSize: 12, color: "var(--ink-muted)", marginTop: 2, display: "flex", gap: 8, alignItems: "center"}}>
                      <span>{h.frequency}</span>
                      <span style={{color: "var(--ink-faint)"}}>·</span>
                      <span style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                        <span style={{width: 6, height: 6, borderRadius: 50, background: goalC.solid}}></span>
                        {goalTitle(h.goalId).slice(0, 40)}…
                      </span>
                    </div>
                  </div>
                  <span style={{fontSize: 11, color: "var(--ink-faint)", fontStyle: "italic", maxWidth: 130, textAlign: "right"}}>{h.min}</span>
                </div>
              );
            })}
          </div>
        </Card>

        {/* Key actions */}
        <Card>
          <div className="card-h">
            <h3>Key actions today</h3>
            <button className="btn-ghost" style={{fontSize: 12.5, padding: "4px 8px", borderRadius: 6}}>+ Add</button>
          </div>
          <div style={{display: "flex", flexDirection: "column", gap: 2, marginTop: 6}}>
            {todaysActions.map(a => {
              const goalC = goalIdentity(a.goalId);
              const status = actionStatus[a.id] || a.status;
              return (
                <div key={a.id} style={{display: "grid", gridTemplateColumns: "62px 1fr auto", gap: 14, alignItems: "center", padding: "12px 6px", borderRadius: 10, position: "relative"}}>
                  <div style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 16, color: "var(--ink-soft)", textAlign: "right"}}>{a.time}</div>
                  <div style={{borderLeft: "2px solid " + goalC.solid, paddingLeft: 12}}>
                    <div style={{fontSize: 14.5, fontWeight: 500}}>{a.title}</div>
                    <div style={{fontSize: 12, color: "var(--ink-muted)", marginTop: 2}}>{goalTitle(a.goalId).slice(0, 38)}…</div>
                  </div>
                  <button onClick={() => {
                    const next = status === "Planned" ? "Done" : status === "Done" ? "Missed" : "Planned";
                    setActionStatus({...actionStatus, [a.id]: next});
                  }}>
                    <StatusPill status={status} />
                  </button>
                </div>
              );
            })}
          </div>
        </Card>
      </div>

      {/* Claim victory CTA */}
      <div style={{background: "linear-gradient(110deg, var(--r-soft) 0%, var(--i-soft) 60%, var(--bg-card) 100%)",
                   border: "1px solid oklch(88% 0.05 " + 350 + ")",
                   borderRadius: 20, padding: "26px 28px",
                   display: "flex", justifyContent: "space-between", alignItems: "center",
                   marginBottom: 18, position: "relative", overflow: "hidden"}}>
        <div style={{position: "absolute", left: -10, top: -10, color: "var(--r)", opacity: 0.08}}>
          <Icon name="trophy" size={180} stroke={0.8} />
        </div>
        <div style={{position: "relative"}}>
          <div className="eyebrow" style={{color: "var(--r-deep)", marginBottom: 4}}>Did something brave today?</div>
          <div className="serif" style={{fontSize: 26, letterSpacing: "-0.015em", color: "var(--r-deep)", maxWidth: "28ch"}}>
            Name it. Mark it. <em style={{color: "var(--ink-soft)"}}>Tiny victories grow into a life.</em>
          </div>
        </div>
        <button onClick={() => setShowVictoryModal(true)} className="btn-victory">
          <Icon name="trophy" size={18} />
          Claim a victory
        </button>
      </div>

      {/* Daily log */}
      <Card style={{padding: "26px 28px"}}>
        <div className="card-h">
          <h3>Daily log · close out the day</h3>
          <span style={{fontSize: 12, color: "var(--ink-faint)", fontStyle: "italic"}}>Two minutes. Truth, not performance.</span>
        </div>

        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 28, marginTop: 12}}>
          <div>
            <label className="field-label">Energy today</label>
            <div className="energy-bar">
              {[
                ["🪫", 1], ["😴", 2], ["😌", 3], ["🙂", 4], ["😊", 5], ["✨", 6], ["🔥", 7],
              ].map(([emoji, v]) => (
                <button key={v} className={energy === v ? "on" : ""} onClick={() => setEnergy(v)}>{emoji}</button>
              ))}
            </div>
            <div style={{fontSize: 12, color: "var(--ink-muted)", marginTop: 8, fontStyle: "italic"}}>
              {energy <= 2 && "A tender day. Rest is faithful work."}
              {energy === 3 && "Holding steady. That counts."}
              {energy === 4 && "A good middle. Notice what gave you that."}
              {energy === 5 && "Alive and present. Bottle this."}
              {energy === 6 && "Light is on. Use it well."}
              {energy === 7 && "Full throttle. Share some with someone."}
            </div>
          </div>

          <div>
            <label className="field-label">Affirmation</label>
            <div style={{display: "flex", alignItems: "center", gap: 12, height: 50, paddingLeft: 14, background: affirmSaid ? "var(--s-soft)" : "var(--bg-sunken)", border: "1px solid " + (affirmSaid ? "transparent" : "var(--line)"), borderRadius: 10, transition: "all 0.2s"}}>
              <Checkbox checked={affirmSaid} onChange={setAffirmSaid} />
              <span style={{fontSize: 14, color: affirmSaid ? "var(--s-deep)" : "var(--ink-soft)"}}>
                {affirmSaid ? "Said it out loud — three days running." : "I haven't said it today yet."}
              </span>
            </div>
          </div>

          <div>
            <label className="field-label">Victory of the day</label>
            <input className="input" placeholder="One sentence — the bravest thing you did." value={victoryText} onChange={e => setVictoryText(e.target.value)} />
          </div>

          <div>
            <label className="field-label">Lesson learned</label>
            <input className="input" placeholder="What did today teach you?" value={lessonText} onChange={e => setLessonText(e.target.value)} />
          </div>
        </div>

        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 24, paddingTop: 18, borderTop: "1px solid var(--line-soft)"}}>
          <span style={{fontSize: 12.5, color: "var(--ink-muted)", fontStyle: "italic"}}>
            Your log will be added to <span style={{color: "var(--ink-soft)", fontStyle: "normal", fontWeight: 500}}>{DAILY_LOGS.length + 1}</span> logs this cycle.
          </span>
          <button className="btn btn-primary"><Icon name="check" size={14} /> Close out today</button>
        </div>
      </Card>

      {showVictoryModal && <VictoryModal onClose={() => setShowVictoryModal(false)} />}
    </div>
  );
}

// ───────── Victory claim modal ─────────
function VictoryModal({ onClose }) {
  const [step, setStep] = React.useState(0);
  const [identityId, setIdentityId] = React.useState("id-2");
  const [type, setType] = React.useState("Breakthrough");
  const [text, setText] = React.useState("");
  const c = idColor(identityId);

  return (
    <div style={{position: "fixed", inset: 0, background: "oklch(20% 0.02 60 / 0.35)", display: "grid", placeItems: "center", zIndex: 100, backdropFilter: "blur(8px)", animation: "fadein 0.2s"}}>
      <style>{`@keyframes fadein{from{opacity:0}to{opacity:1}} @keyframes popin{from{transform:scale(.96);opacity:0}to{transform:scale(1);opacity:1}}`}</style>
      <div style={{width: 540, background: "var(--bg-elevated)", borderRadius: 24, padding: 32, boxShadow: "var(--shadow-lg)", animation: "popin 0.25s cubic-bezier(0.34, 1.56, 0.64, 1)", position: "relative", overflow: "hidden"}}>
        <div style={{position: "absolute", top: -30, right: -30, width: 180, height: 180, background: "radial-gradient(circle, " + c.soft + " 0%, transparent 70%)", opacity: 0.6}}></div>
        <div style={{position: "relative"}}>
          <div className="eyebrow" style={{color: c.deep, marginBottom: 8}}>Claim a victory · {step + 1} of 2</div>
          <h2 className="serif" style={{fontSize: 30, letterSpacing: "-0.02em", margin: "0 0 8px", lineHeight: 1.1}}>
            {step === 0 ? "What did you do that was brave?" : "Who were you when you did it?"}
          </h2>
          <p style={{color: "var(--ink-muted)", margin: "0 0 24px", fontStyle: "italic", fontFamily: "var(--font-display)"}}>
            {step === 0 ? "Just one sentence. Speak it plainly." : "Tie this victory to the identity it grew."}
          </p>

          {step === 0 ? (
            <>
              <textarea className="textarea" autoFocus value={text} onChange={e => setText(e.target.value)} placeholder="I did the thing I'd been avoiding…" style={{minHeight: 100, fontSize: 16, fontFamily: "var(--font-display)", fontStyle: "italic"}} />
              <div style={{display: "flex", gap: 8, marginTop: 16, flexWrap: "wrap"}}>
                {["Habit", "Action", "Breakthrough", "Spiritual", "Relational"].map(t => (
                  <button key={t} onClick={() => setType(t)}
                          style={{padding: "7px 14px", borderRadius: 999, fontSize: 13, border: "1px solid " + (type === t ? "transparent" : "var(--line)"), background: type === t ? c.soft : "transparent", color: type === t ? c.deep : "var(--ink-soft)", fontWeight: 500, transition: "all 0.15s"}}>{t}</button>
                ))}
              </div>
            </>
          ) : (
            <div style={{display: "flex", flexDirection: "column", gap: 10}}>
              {IDENTITIES.map(id => {
                const ic = idColor(id.id);
                const on = identityId === id.id;
                return (
                  <button key={id.id} onClick={() => setIdentityId(id.id)}
                          style={{display: "flex", alignItems: "center", gap: 14, padding: "14px 16px", border: "1.5px solid " + (on ? ic.solid : "var(--line)"), borderRadius: 14, background: on ? ic.soft : "var(--bg-card)", transition: "all 0.15s", textAlign: "left"}}>
                    <div style={{width: 6, alignSelf: "stretch", borderRadius: 3, background: ic.solid}}></div>
                    <div style={{flex: 1}}>
                      <div style={{fontFamily: "var(--font-display)", fontSize: 17, color: on ? ic.deep : "var(--ink)"}}>{id.title}</div>
                      <div style={{fontSize: 12.5, color: "var(--ink-muted)", fontStyle: "italic"}}>{id.statement}</div>
                    </div>
                    {on && <Icon name="check" size={18} />}
                  </button>
                );
              })}
            </div>
          )}

          <div style={{display: "flex", justifyContent: "space-between", marginTop: 24}}>
            <button className="btn btn-ghost" onClick={onClose}>Cancel</button>
            {step === 0 ? (
              <button className="btn btn-primary" disabled={!text.trim()} onClick={() => setStep(1)} style={{opacity: text.trim() ? 1 : 0.4}}>
                Continue <Icon name="arrow" size={14} />
              </button>
            ) : (
              <button onClick={onClose} className="btn-victory" style={{padding: "10px 18px", fontSize: 15}}>
                <Icon name="trophy" size={16} /> Mark it down
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

Object.assign(window, { TodayPage, VictoryModal });
