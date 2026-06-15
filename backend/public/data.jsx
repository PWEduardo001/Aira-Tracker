/* global React */
// Data layer for WISER Goals.
//
// In the original prototype this file hard-coded the sample data. It now loads
// live data from the WISER backend (GET /api/bootstrap) and exposes it on
// `window` under the same global names the pages already use. The hard-coded
// sample is kept as an OFFLINE FALLBACK so the prototype still renders if the
// API is unreachable (e.g. opened straight from disk).
//
// IMPORTANT: these are assigned onto `window` rather than declared as
// top-level `const`s, so the async bootstrap can populate them before the app
// mounts and every page sees the live values by name.

const WISER_SEED = {
  USER: { name: "Justin", today: "Wednesday, May 20, 2026" },
  CYCLE: { name: "Spring 2026 Growth Cycle", start: "Mar 1", end: "May 31", progress: 71 },

  IDENTITIES: [
    { id: "id-1", title: "Devoted Child", statement: "I am a devoted child of God.", strength: 8, stage: "w", hue: 268 },
    { id: "id-2", title: "Intentional Husband", statement: "I am a loving husband who loves my wife with all my heart.", strength: 7, stage: "w", hue: 38 },
    { id: "id-3", title: "Kingdom Builder", statement: "I am a kingdom builder who builds God's family.", strength: 9, stage: "w", hue: 148 },
  ],

  IDENTITY_COLOR: {
    "id-1": { hue: 255, name: "mirage",   soft: "oklch(94% 0.018 255)", deep: "#1C2537",              solid: "#1C2537" },
    "id-2": { hue: 22,  name: "cinnabar", soft: "oklch(94% 0.04 22)",   deep: "#B5363A",              solid: "#E2464A" },
    "id-3": { hue: 148, name: "sage",     soft: "oklch(94% 0.025 148)", deep: "oklch(40% 0.08 148)",  solid: "oklch(60% 0.10 148)" },
  },

  GOALS: [
    {
      id: "g-1", identityId: "id-2",
      title: "Plan and complete 10 meaningful dates with my wife",
      measurable: "10 intentional date nights, each with a shared activity & uninterrupted conversation",
      deadline: "August 31, 2026", progress: 30,
      why: "Because she deserves to feel pursued — and our marriage is the soil everything else grows in.",
      visualization: "I see us laughing on a rooftop dinner, her hand in mine, the city humming softly below. We are not rushing.",
      status: "Active", emotion: "Joyful",
      affirmation: "I am an intentional husband, and I feel so joyful as I complete 10 meaningful dates with my wife.",
      fear: {
        text: "I'll let the calendar fill up with other things and quietly deprioritize her again.",
        where: "When work runs long on Thursdays — I default to 'we'll do it next week'.",
        cost: "Another year passes where she settles for being scheduled around. Trust erodes quietly.",
        replacement: "Time with my wife is the appointment that protects every other one.",
        strategy: "Block date night on Sundays as a recurring, non-negotiable event. Plan two weeks ahead.",
      },
    },
    { id: "g-2", identityId: "id-1", title: "Build a 30-minute morning rhythm of scripture & silence", measurable: "5 days a week for 12 weeks straight", deadline: "June 30, 2026", progress: 62, status: "Active" },
    { id: "g-3", identityId: "id-3", title: "Host 6 family discipleship dinners", measurable: "Bi-weekly dinners with rotating guest families through the cycle", deadline: "September 15, 2026", progress: 16, status: "Active" },
  ],

  STRATEGIES: [
    { id: "st-1", goalId: "g-1", title: "Sunday Planning Ritual", desc: "Every Sunday evening, choose the date for the coming week and put it on the calendar before anything else.", priority: 1, status: "Active" },
    { id: "st-2", goalId: "g-1", title: "Curated Date Library", desc: "Build a running list of 20 date ideas — varied by budget, energy, and season — so 'I don't know what to do' is never the blocker.", priority: 2, status: "Active" },
    { id: "st-3", goalId: "g-1", title: "Phone-Down Pact", desc: "Phones in the car or on airplane mode. Presence is the gift.", priority: 3, status: "Active" },
    { id: "st-4", goalId: "g-1", title: "Recap Voice Note", desc: "On the drive home, leave her a voice note about something I noticed about her tonight.", priority: 4, status: "Draft" },
  ],

  CHALLENGES: [
    { id: "ch-1", goalId: "g-1", text: "Work runs late and the date gets postponed", type: "External", solution: "Date is on the calendar as a meeting; nothing scheduled after 5pm on date days.", backup: "If genuinely unavoidable, immediately reschedule before bed — never let it disappear." },
    { id: "ch-2", goalId: "g-1", text: "I run out of ideas and default to 'dinner & a movie'", type: "Internal", solution: "Curated date library + monthly 'novelty night' theme.", backup: "Ask her to pick from a shortlist of three." },
    { id: "ch-3", goalId: "g-1", text: "Childcare logistics make spontaneous dates hard", type: "External", solution: "Recurring 2nd-Friday babysitter arrangement booked through August.", backup: "Trade off with the Kims one Saturday a month." },
  ],

  HABITS: [
    { id: "h-1", title: "Say my affirmation out loud", frequency: "Daily", min: "Even if just once, in the mirror.", goalId: "g-1", active: true },
    { id: "h-2", title: "Plan tomorrow's first hour the night before", frequency: "Daily", min: "Write one sentence on a sticky note.", goalId: "g-2", active: true },
    { id: "h-3", title: "Scripture & silence — 30 min", frequency: "5x / week", min: "10 minutes counts.", goalId: "g-2", active: true },
    { id: "h-4", title: "Voice note to my wife about her", frequency: "3x / week", min: "One sentence is plenty.", goalId: "g-1", active: true },
    { id: "h-5", title: "Pray with the kids before school", frequency: "Daily", min: "30 seconds in the car.", goalId: "g-3", active: false },
  ],

  ACTIONS: [
    { id: "a-1", title: "Book reservation at Casa Verde", time: "9:30 AM", date: "Today", goalId: "g-1", status: "Planned", notes: "She mentioned the patio last summer." },
    { id: "a-2", title: "Pick up the surprise card", time: "12:15 PM", date: "Today", goalId: "g-1", status: "Planned", notes: "Stationery on 4th." },
    { id: "a-3", title: "Call Mom — check in for her birthday week", time: "5:00 PM", date: "Today", goalId: "g-3", status: "Done" },
    { id: "a-4", title: "Read chapter 4 of 'Sacred Marriage'", time: "9:30 PM", date: "Tomorrow", goalId: "g-1", status: "Planned" },
  ],

  TASKS: [
    { id: "t-1", title: "Send Anna the date night calendar invite", goalId: "g-1", due: "Today", done: false },
    { id: "t-2", title: "Order new journal", goalId: "g-2", due: "This week", done: false },
    { id: "t-3", title: "Confirm August anniversary trip dates", goalId: "g-1", due: "May 23", done: false },
    { id: "t-4", title: "Email the Kims about June dinner", goalId: "g-3", due: "May 22", done: true },
  ],

  VICTORIES: [
    { id: "v-1", text: "Completed our first meaningful date night — wine bar on 4th", date: "May 8, 2026", identityId: "id-2", type: "Action" },
    { id: "v-2", text: "Said my affirmation seven days straight", date: "May 12, 2026", identityId: "id-2", type: "Habit" },
    { id: "v-3", text: "Had a breakthrough conversation with Anna about our 5-year vision", date: "May 14, 2026", identityId: "id-2", type: "Breakthrough" },
    { id: "v-4", text: "Two full weeks of morning scripture without missing", date: "May 6, 2026", identityId: "id-1", type: "Habit" },
    { id: "v-5", text: "Felt God's nearness during silence — wept and was unhurried", date: "April 29, 2026", identityId: "id-1", type: "Spiritual" },
    { id: "v-6", text: "Hosted the Reyes family for our first discipleship dinner", date: "April 24, 2026", identityId: "id-3", type: "Action" },
    { id: "v-7", text: "Led the kids in prayer every morning this week", date: "April 19, 2026", identityId: "id-3", type: "Habit" },
    { id: "v-8", text: "Asked forgiveness without defending myself", date: "April 17, 2026", identityId: "id-2", type: "Breakthrough" },
    { id: "v-9", text: "Read scripture aloud at the dinner table — kids leaned in", date: "April 12, 2026", identityId: "id-3", type: "Spiritual" },
    { id: "v-10", text: "Skipped the late meeting to be home for bath time", date: "April 9, 2026", identityId: "id-2", type: "Action" },
    { id: "v-11", text: "Wrote down 5 specific gratitudes for Anna", date: "April 4, 2026", identityId: "id-2", type: "Habit" },
    { id: "v-12", text: "Cried out to God in the car and felt peace", date: "March 28, 2026", identityId: "id-1", type: "Spiritual" },
  ],

  DAILY_LOGS: [
    { id: "dl-1", date: "May 19, 2026", energy: 6, victory: "Surprised Anna with coffee in bed before she even asked.", lesson: "Small, early gestures change the whole tone of the day." },
    { id: "dl-2", date: "May 18, 2026", energy: 5, victory: "Said no to the late meeting.", lesson: "Boundaries are love said in advance." },
    { id: "dl-3", date: "May 17, 2026", energy: 7, victory: "Sunday rest actually felt restful.", lesson: "Rest needs to be planned with the same care as work." },
    { id: "dl-4", date: "May 16, 2026", energy: 4, victory: "Apologized first.", lesson: "Pride loses every time I name it out loud." },
  ],

  WEEKLY_REVIEWS: [
    { id: "wr-1", week: "Week of May 11 — May 17", wins: "Three uninterrupted evenings with Anna. Morning rhythm held all five weekdays.", misses: "Skipped Tuesday's voice note. Phone crept back into Thursday dinner.", lessons: "When I plan tomorrow before bed, the next morning feels half-won.", adjustment: "Move the phone basket into the kitchen, not the office.", share: "I'm starting to feel like the husband I've been writing about." },
    { id: "wr-2", week: "Week of May 4 — May 10", wins: "First date night actually happened. Felt like us again.", misses: "Snapped at the kids on Wednesday. Apologized but it cost something.", lessons: "Sleep is a spiritual discipline.", adjustment: "11pm shutdown — phone in the kitchen.", share: "I am not behind. I am right on time." },
  ],

  PASSIONS: [
    "Long walks with Anna at golden hour",
    "Reading old hymns out loud",
    "Mentoring younger men",
    "Building things with my hands",
    "Hosting around our table",
    "Writing in the margins of my Bible",
    "Quiet mornings",
  ],
  TOP_PASSIONS: [0, 4, 5],

  GIFTS: [
    "Steadfast presence under pressure",
    "Asking the question others won't",
    "Building unhurried environments",
    "Hearing what isn't said",
    "A long memory for small details",
  ],

  GRATITUDES: [
    "Anna's laugh at breakfast",
    "The way Eli reaches for my hand in the parking lot",
    "Coffee that's still warm when I find it",
    "Friends who tell me the truth",
    "Mercy that finds me before I find it",
  ],
};

// Publish the offline sample immediately so any global read before the async
// bootstrap finishes still has sane values.
Object.assign(window, WISER_SEED);
window.WISER_SEED = WISER_SEED;

// Async bootstrap: hydrate window globals from the live API, falling back to
// the seed on any failure. Called by index.html before the app mounts.
window.bootstrapData = async function bootstrapData() {
  if (!window.WiserAPI) {
    window.__WISER_DATA_SOURCE = "seed";
    return { source: "seed" };
  }
  try {
    const live = await window.WiserAPI.loadAll();
    if (live && live.GOALS) {
      Object.assign(window, live);
      window.__WISER_DATA_SOURCE = "api";
      return { source: "api" };
    }
  } catch (err) {
    // eslint-disable-next-line no-console
    console.warn("[WISER] API unavailable — using offline sample data.", err);
  }
  window.__WISER_DATA_SOURCE = "seed";
  return { source: "seed" };
};
