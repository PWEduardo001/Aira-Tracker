/* global React */
// GOALS — Inspiration page.

function GoalsPage() {
  const [expandedGoal, setExpandedGoal] = React.useState("g-1");
  const [emotion, setEmotion] = React.useState("Joyful");
  const [showFear, setShowFear] = React.useState(true);
  const [progress, setProgress] = React.useState(30);
  const [affirmEdit, setAffirmEdit] = React.useState(false);

  const featured = GOALS.find(g => g.id === "g-1");
  const c = idColor(featured.identityId);

  return (
    <div className="main">
      <PageHeader
        stage="i"
        eyebrow="Inspiration · stage 2 of WISER"
        title="Breakthrough <em>goals</em>"
        sub="Goals that flow from identity feel less like burdens and more like vows. One goal per identity. Slow is steady."
        right={<button className="btn"><Icon name="plus" size={14} /> New goal</button>}
      />

      {/* Goal cards — featured expanded */}
      <div style={{display: "flex", flexDirection: "column", gap: 14, marginBottom: 24}}>
        {GOALS.map(g => {
          const gc = idColor(g.identityId);
          const expanded = expandedGoal === g.id;
          const isFeatured = g.id === "g-1";

          if (!isFeatured) {
            return (
              <button key={g.id} onClick={() => setExpandedGoal(g.id)} className="card" style={{padding: 0, overflow: "hidden", display: "flex", alignItems: "stretch", textAlign: "left", transition: "all 0.15s"}}>
                <div style={{width: 6, background: gc.solid}}></div>
                <div style={{flex: 1, padding: "18px 22px", display: "flex", alignItems: "center", gap: 20}}>
                  <div style={{flex: 1}}>
                    <div className="eyebrow" style={{color: gc.deep, marginBottom: 4}}>{idTitle(g.identityId)}</div>
                    <div className="serif" style={{fontSize: 19, letterSpacing: "-0.01em", lineHeight: 1.2}}>{g.title}</div>
                  </div>
                  <div style={{display: "flex", alignItems: "center", gap: 18, flexShrink: 0}}>
                    <ProgressRing value={g.progress} size={42} stroke={4} color={gc.solid} label={g.progress + ""} />
                    <StatusPill status={g.status} />
                    <span style={{color: "var(--ink-faint)"}}><Icon name="chevDown" /></span>
                  </div>
                </div>
              </button>
            );
          }

          // Expanded featured goal
          return (
            <div key={g.id} className="card" style={{padding: 0, overflow: "hidden"}}>
              <div style={{height: 6, background: gc.solid}}></div>

              <div style={{padding: "28px 32px 24px"}}>
                {/* Top row — identity + status */}
                <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16}}>
                  <div style={{display: "flex", alignItems: "center", gap: 10}}>
                    <span style={{width: 8, height: 8, borderRadius: 50, background: gc.solid}}></span>
                    <span className="eyebrow" style={{color: gc.deep}}>{idTitle(g.identityId)}</span>
                  </div>
                  <div style={{display: "flex", gap: 8, alignItems: "center"}}>
                    <StatusPill status={g.status} />
                    <button className="icon-btn"><Icon name="edit" /></button>
                  </div>
                </div>

                {/* Title */}
                <h2 className="serif" style={{fontSize: 36, letterSpacing: "-0.02em", lineHeight: 1.2, margin: "0 0 12px", maxWidth: "22ch"}}>
                  {g.title}
                </h2>
                <div style={{fontSize: 14.5, color: "var(--ink-muted)", fontStyle: "italic", marginBottom: 24, fontFamily: "var(--font-display)"}}>
                  {g.measurable}
                </div>

                {/* Stats row */}
                <div style={{display: "grid", gridTemplateColumns: "auto 1fr 1fr 1fr", gap: 24, alignItems: "center", padding: "20px 24px", background: gc.soft, borderRadius: 16, marginBottom: 24}}>
                  <ProgressRing value={progress} size={72} stroke={6} color={gc.solid} track="white" label={progress + "%"} />
                  <div>
                    <div className="eyebrow" style={{color: gc.deep, marginBottom: 4}}>Deadline</div>
                    <div className="serif" style={{fontSize: 18, color: "var(--ink)"}}>{g.deadline}</div>
                    <div style={{fontSize: 12, color: "var(--ink-muted)"}}>103 days remain</div>
                  </div>
                  <div>
                    <div className="eyebrow" style={{color: gc.deep, marginBottom: 4}}>Milestone</div>
                    <div className="serif" style={{fontSize: 18}}>3 of 10 dates</div>
                    <div style={{fontSize: 12, color: "var(--ink-muted)"}}>On track, gentle pace</div>
                  </div>
                  <div>
                    <div className="eyebrow" style={{color: gc.deep, marginBottom: 6}}>Progress · drag to update</div>
                    <input type="range" min="0" max="100" value={progress} onChange={e => setProgress(+e.target.value)}
                           style={{width: "100%", accentColor: gc.solid}} />
                  </div>
                </div>

                {/* Why + Visualization */}
                <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 26}}>
                  <div>
                    <div className="field-label">Why it matters</div>
                    <textarea className="textarea" defaultValue={g.why} style={{minHeight: 90}} />
                  </div>
                  <div>
                    <div className="field-label">Visualization · write it like it already happened</div>
                    <textarea className="textarea" defaultValue={g.visualization} style={{minHeight: 90, fontFamily: "var(--font-display)", fontStyle: "italic"}} />
                  </div>
                </div>

                {/* Affirmation builder */}
                <div style={{padding: "24px 28px", background: gc.soft, borderRadius: 18, marginBottom: 16, position: "relative", overflow: "hidden"}}>
                  <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16}}>
                    <div className="eyebrow" style={{color: gc.deep}}>Affirmation builder</div>
                    <button className="btn btn-ghost" onClick={() => setAffirmEdit(!affirmEdit)} style={{fontSize: 12.5, padding: "4px 10px"}}>
                      <Icon name="edit" size={12} /> {affirmEdit ? "Done" : "Customize"}
                    </button>
                  </div>

                  <div className="eyebrow" style={{fontSize: 10.5, marginBottom: 8, color: gc.deep, opacity: 0.7}}>I feel so…</div>
                  <div style={{display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 18}}>
                    {EMOTIONS.map(em => (
                      <button key={em} onClick={() => setEmotion(em)}
                              style={{padding: "6px 14px", borderRadius: 999, fontSize: 13, fontWeight: 500,
                                      border: "1px solid " + (emotion === em ? "transparent" : "oklch(85% 0.04 " + c.hue + ")"),
                                      background: emotion === em ? c.solid : "white",
                                      color: emotion === em ? "white" : gc.deep, transition: "all 0.15s"}}>
                        {em}
                      </button>
                    ))}
                  </div>

                  {affirmEdit ? (
                    <textarea className="textarea" defaultValue={g.affirmation} style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 22, lineHeight: 1.3, color: gc.deep, background: "white"}} />
                  ) : (
                    <p className="affirmation" style={{fontSize: 28, lineHeight: 1.22, color: gc.deep, margin: 0, letterSpacing: "-0.015em"}}>
                      "I am an <span style={{textDecoration: "underline", textDecorationColor: gc.solid, textDecorationThickness: 2, textUnderlineOffset: 4}}>intentional husband</span>, and I feel so <span style={{textDecoration: "underline", textDecorationColor: gc.solid, textDecorationThickness: 2, textUnderlineOffset: 4}}>{emotion.toLowerCase()}</span> as I complete <span style={{textDecoration: "underline", textDecorationColor: gc.solid, textDecorationThickness: 2, textUnderlineOffset: 4}}>10 meaningful dates with my wife</span>."
                    </p>
                  )}

                  <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 18, paddingTop: 18, borderTop: "1px solid oklch(90% 0.03 " + c.hue + ")"}}>
                    <span style={{fontSize: 12.5, color: gc.deep, fontStyle: "italic", fontFamily: "var(--font-display)"}}>Say this every morning. Out loud. With your name.</span>
                    <button className="btn" style={{background: gc.solid, color: "white", border: 0}}>
                      <Icon name="heart" size={14} /> Use as today's affirmation
                    </button>
                  </div>
                </div>

                {/* Fear breakthrough — collapsible */}
                <button onClick={() => setShowFear(!showFear)} style={{width: "100%", display: "flex", justifyContent: "space-between", alignItems: "center", padding: "16px 20px", background: showFear ? "var(--bg-sunken)" : "var(--bg-elevated)", border: "1px solid var(--line-soft)", borderRadius: 14, marginBottom: showFear ? 12 : 0, textAlign: "left"}}>
                  <div style={{display: "flex", alignItems: "center", gap: 12}}>
                    <span style={{width: 32, height: 32, borderRadius: 10, background: "var(--e-soft)", color: "var(--e-deep)", display: "grid", placeItems: "center"}}>
                      <Icon name="bolt" size={16} />
                    </span>
                    <div>
                      <div className="serif" style={{fontSize: 19, letterSpacing: "-0.01em"}}>Fear breakthrough</div>
                      <div style={{fontSize: 12.5, color: "var(--ink-muted)", fontStyle: "italic"}}>The lie that keeps you small — name it, replace it.</div>
                    </div>
                  </div>
                  <span style={{color: "var(--ink-muted)", transform: showFear ? "rotate(180deg)" : "none", transition: "transform 0.2s"}}><Icon name="chevDown" /></span>
                </button>

                {showFear && (
                  <div style={{padding: "20px 24px", border: "1px solid var(--line-soft)", borderRadius: 14, background: "var(--bg-elevated)"}}>
                    <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18}}>
                      <div>
                        <div className="field-label">The fear</div>
                        <textarea className="textarea" defaultValue={g.fear.text} />
                      </div>
                      <div>
                        <div className="field-label">Where it shows up</div>
                        <textarea className="textarea" defaultValue={g.fear.where} />
                      </div>
                      <div style={{gridColumn: "span 2"}}>
                        <div className="field-label">Cost of believing it</div>
                        <textarea className="textarea" defaultValue={g.fear.cost} />
                      </div>
                    </div>

                    <div style={{padding: "18px 22px", background: "var(--s-soft)", borderRadius: 14, marginBottom: 14, borderLeft: "4px solid var(--s)"}}>
                      <div className="eyebrow" style={{color: "var(--s-deep)", marginBottom: 6}}>Replacement belief</div>
                      <p className="affirmation" style={{fontSize: 20, color: "var(--s-deep)", margin: 0, lineHeight: 1.3}}>
                        "{g.fear.replacement}"
                      </p>
                    </div>

                    <div>
                      <div className="field-label">Breakthrough strategy</div>
                      <textarea className="textarea" defaultValue={g.fear.strategy} />
                    </div>
                  </div>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

Object.assign(window, { GoalsPage });
