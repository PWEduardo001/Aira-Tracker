/* global React */
// WHO — Identity Builder page.

function WhoPage() {
  const [gratitudes, setGratitudes] = React.useState(GRATITUDES);
  const [gifts, setGifts] = React.useState(GIFTS);
  const [passions, setPassions] = React.useState(PASSIONS);
  const [topPassions, setTopPassions] = React.useState(TOP_PASSIONS);
  const [identities, setIdentities] = React.useState(IDENTITIES);
  const [editingId, setEditingId] = React.useState(null);

  const togglePassion = (i) => {
    if (topPassions.includes(i)) setTopPassions(topPassions.filter(x => x !== i));
    else if (topPassions.length < 3) setTopPassions([...topPassions, i]);
  };

  return (
    <div className="main">
      <PageHeader
        stage="w"
        eyebrow="Who · stage 1 of WISER"
        title="Who are you <em>becoming?</em>"
        sub="Identity is the soil. Goals grow from it, not the other way around. Tend the soil — and the harvest takes care of itself."
        right={<button className="btn btn-ghost"><Icon name="book" size={14} /> Guidance</button>}
      />

      {/* Identity Statements — the centerpiece */}
      <SectionHeader eyebrow="Centerpiece" title="Your three identity statements"
                     action={<button className="btn"><Icon name="plus" size={14} /> Add identity</button>} />

      <div style={{display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 16, marginBottom: 36}}>
        {identities.map(id => {
          const c = idColor(id.id);
          const editing = editingId === id.id;
          return (
            <div key={id.id} className="card" style={{padding: 0, overflow: "hidden", display: "flex", flexDirection: "column"}}>
              <div style={{height: 6, background: c.solid}}></div>
              <div style={{padding: "22px 22px 18px", flex: 1, display: "flex", flexDirection: "column"}}>
                <div style={{display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12}}>
                  <div className="eyebrow" style={{color: c.deep}}>Identity</div>
                  <div style={{display: "flex", gap: 2}}>
                    <button className="icon-btn" onClick={() => setEditingId(editing ? null : id.id)}><Icon name="edit" /></button>
                    <button className="icon-btn"><Icon name="trash" /></button>
                  </div>
                </div>
                <div className="serif" style={{fontSize: 26, letterSpacing: "-0.02em", color: c.deep, lineHeight: 1.05, marginBottom: 10}}>{id.title}</div>
                {editing ? (
                  <textarea className="textarea" defaultValue={id.statement} style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 16}} />
                ) : (
                  <p className="affirmation" style={{fontSize: 16.5, color: "var(--ink-soft)", margin: "0 0 18px", flex: 1}}>"{id.statement}"</p>
                )}
                <div style={{marginTop: "auto"}}>
                  <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                    <span className="eyebrow" style={{fontSize: 10.5}}>Strength · {id.strength}/10</span>
                    <span style={{fontSize: 11, color: "var(--ink-faint)", fontStyle: "italic"}}>{id.strength >= 8 ? "Strong" : id.strength >= 6 ? "Growing" : "Tender"}</span>
                  </div>
                  <StrengthBar value={id.strength} color={c.solid} />
                </div>
              </div>
            </div>
          );
        })}
      </div>

      {/* Gratitudes */}
      <SectionHeader eyebrow="Foundations · the inputs" title="Begin with gratitude" />
      <Card style={{marginBottom: 16}}>
        <p className="coaching-prompt w" style={{marginBottom: 18}}>
          What are you grateful for today? Naming gifts before goals is how the soul stays honest.
        </p>
        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10}}>
          {gratitudes.map((g, i) => (
            <div key={i} style={{display: "flex", alignItems: "center", gap: 12}}>
              <span style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 14, color: "var(--ink-faint)", width: 18}}>{i + 1}.</span>
              <input className="input" value={g} onChange={e => {
                const next = [...gratitudes]; next[i] = e.target.value; setGratitudes(next);
              }} placeholder="A small mercy noticed today…" />
            </div>
          ))}
        </div>
      </Card>

      {/* Gifts */}
      <Card style={{marginBottom: 16}}>
        <div className="card-h"><h3>Gifts</h3><span style={{fontSize: 12, color: "var(--ink-faint)", fontStyle: "italic"}}>5 of {gifts.length}</span></div>
        <p className="coaching-prompt w" style={{marginBottom: 18}}>
          What gifts has God given you? Not what you've earned — what was placed in you.
        </p>
        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10}}>
          {gifts.map((g, i) => (
            <div key={i} style={{display: "flex", alignItems: "center", gap: 12}}>
              <span style={{fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 14, color: "var(--ink-faint)", width: 18}}>{i + 1}.</span>
              <input className="input" value={g} onChange={e => {
                const next = [...gifts]; next[i] = e.target.value; setGifts(next);
              }} />
            </div>
          ))}
        </div>
      </Card>

      {/* Passion check */}
      <Card style={{marginBottom: 36}}>
        <div className="card-h">
          <h3>Passion check · pick your top 3</h3>
          <span className="pill w"><span className="dot"></span>{topPassions.length} of 3 chosen</span>
        </div>
        <p className="coaching-prompt w" style={{marginBottom: 18}}>
          What makes you lose track of time in a holy way? The things you'd do for free, badly, just for the joy.
        </p>
        <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 18}}>
          {passions.map((p, i) => {
            const ranked = topPassions.indexOf(i);
            const isTop = ranked !== -1;
            return (
              <button key={i} onClick={() => togglePassion(i)}
                      style={{display: "grid", gridTemplateColumns: "auto 1fr auto", gap: 12, alignItems: "center", padding: "12px 14px",
                              borderRadius: 12, border: "1.5px solid " + (isTop ? "var(--w)" : "var(--line)"),
                              background: isTop ? "var(--w-soft)" : "var(--bg-card)", textAlign: "left", transition: "all 0.15s"}}>
                <span style={{width: 22, height: 22, borderRadius: 50, background: isTop ? "var(--w)" : "transparent", border: "1.5px solid " + (isTop ? "var(--w)" : "var(--line-strong)"), color: "white", fontSize: 12, fontWeight: 600, display: "grid", placeItems: "center"}}>
                  {isTop ? ranked + 1 : ""}
                </span>
                <input value={p} onChange={e => {
                  const next = [...passions]; next[i] = e.target.value; setPassions(next);
                }} onClick={e => e.stopPropagation()} style={{background: "transparent", border: "none", fontSize: 14.5, color: "var(--ink)", width: "100%"}} />
                {isTop && <span className="eyebrow" style={{color: "var(--w-deep)", fontSize: 10}}>Top</span>}
              </button>
            );
          })}
        </div>
        <button className="btn btn-ghost" style={{fontSize: 13}}><Icon name="plus" size={13} /> Add another passion</button>
      </Card>

      {/* Synthesis prompt */}
      <Card style={{background: "var(--w-soft)", border: "1px solid transparent", padding: "26px 28px"}}>
        <div style={{display: "flex", alignItems: "center", gap: 18}}>
          <div style={{width: 56, height: 56, borderRadius: 14, background: "var(--w)", display: "grid", placeItems: "center", color: "white", fontFamily: "var(--font-display)", fontStyle: "italic", fontSize: 26}}>W</div>
          <div style={{flex: 1}}>
            <div className="serif" style={{fontSize: 22, color: "var(--w-deep)", letterSpacing: "-0.015em"}}>
              <em>Notice the thread.</em> What identity is forming as you read your gratitudes, gifts, and passions together?
            </div>
            <div style={{fontSize: 13, color: "var(--w-deep)", opacity: 0.75, marginTop: 4, fontStyle: "italic"}}>This is the prompt that becomes your fourth identity. Take your time.</div>
          </div>
          <button className="btn" style={{background: "var(--w)", color: "white", border: 0}}>Draft from this →</button>
        </div>
      </Card>
    </div>
  );
}

Object.assign(window, { WhoPage });
