/* global React, ReactDOM */
// Main app shell + router for WISER Goals.

const { useState, useEffect } = React;

const TWEAK_DEFAULTS = /*EDITMODE-BEGIN*/{
  "accent": "warm",
  "density": "comfortable",
  "serifFamily": "Newsreader",
  "showCoachingPrompts": true,
  "darkSerif": false
}/*EDITMODE-END*/;

const ACCENT_PALETTES = {
  warm: { w: 268, i: 72, s: 148, e: 38, r: 348 },
  // cooler palette — same chroma/lightness but more aligned to cool side
  cool: { w: 250, i: 60, s: 168, e: 12, r: 320 },
  // dusk — moodier, deeper rotation
  dusk: { w: 285, i: 50, s: 158, e: 24, r: 332 },
};

function App() {
  const [page, setPage] = useState("today");
  const [t, setTweak] = window.useTweaks(TWEAK_DEFAULTS);

  // Apply tweaks to :root
  useEffect(() => {
    const root = document.documentElement;
    const palette = ACCENT_PALETTES[t.accent] || ACCENT_PALETTES.warm;
    root.style.setProperty("--w-hue", palette.w);
    root.style.setProperty("--i-hue", palette.i);
    root.style.setProperty("--s-hue", palette.s);
    root.style.setProperty("--e-hue", palette.e);
    root.style.setProperty("--r-hue", palette.r);

    if (t.density === "compact") {
      root.style.setProperty("--r-lg", "16px");
      document.body.style.fontSize = "14px";
    } else {
      root.style.setProperty("--r-lg", "20px");
      document.body.style.fontSize = "15px";
    }

    root.style.setProperty("--font-display", t.serifFamily === "Newsreader" ? `"Newsreader", Georgia, serif`
                                            : t.serifFamily === "Fraunces"   ? `"Fraunces", Georgia, serif`
                                            : t.serifFamily === "Source Serif"? `"Source Serif 4", Georgia, serif`
                                            : `"Newsreader", Georgia, serif`);
  }, [t.accent, t.density, t.serifFamily]);

  const pages = {
    today: TodayPage,
    cycle: CyclePage,
    who: WhoPage,
    goals: GoalsPage,
    strategy: StrategyPage,
    execution: ExecutionPage,
    review: ReviewPage,
  };
  const Page = pages[page];

  return (
    <div className="app" data-screen-label={"Page · " + page}>
      <Sidebar active={page} onNav={setPage} />
      <Page key={page} />
      <WiserTweaks t={t} setTweak={setTweak} />
    </div>
  );
}

function WiserTweaks({ t, setTweak }) {
  const { TweaksPanel, TweakSection, TweakRadio, TweakToggle, TweakSelect } = window;
  if (!TweaksPanel) return null;
  return (
    <TweaksPanel title="Tweaks">
      <TweakSection label="Palette">
        <TweakRadio label="Accent rotation"
                    value={t.accent}
                    options={["warm", "cool", "dusk"]}
                    onChange={v => setTweak("accent", v)} />
      </TweakSection>

      <TweakSection label="Typography">
        <TweakSelect label="Display serif"
                     value={t.serifFamily}
                     options={["Newsreader", "Fraunces", "Source Serif"]}
                     onChange={v => setTweak("serifFamily", v)} />
      </TweakSection>

      <TweakSection label="Density">
        <TweakRadio label="Spacing"
                    value={t.density}
                    options={["comfortable", "compact"]}
                    onChange={v => setTweak("density", v)} />
      </TweakSection>

      <TweakSection label="Voice">
        <TweakToggle label="Coaching prompts"
                     value={t.showCoachingPrompts}
                     onChange={v => setTweak("showCoachingPrompts", v)} />
      </TweakSection>
    </TweaksPanel>
  );
}

// Also load Fraunces and Source Serif lazily for the tweak option
(function loadExtraFonts() {
  const link = document.createElement("link");
  link.rel = "stylesheet";
  link.href = "https://fonts.googleapis.com/css2?family=Fraunces:ital,opsz,wght@0,9..144,400;0,9..144,500;1,9..144,400&family=Source+Serif+4:ital,opsz,wght@0,8..60,400;0,8..60,500;1,8..60,400&display=swap";
  document.head.appendChild(link);
})();

// Expose a mount function. index.html calls window.bootstrapData() first (to
// hydrate the data globals from the API) and then window.mountWiser().
window.mountWiser = function mountWiser() {
  ReactDOM.createRoot(document.getElementById("root")).render(<App />);
};

// If no bootstrap orchestrator deferred the mount (e.g. this file is loaded
// standalone), mount immediately so the prototype still works.
if (!window.__WISER_DEFER_MOUNT) {
  window.mountWiser();
}
