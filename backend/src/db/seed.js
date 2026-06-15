// Seeds the demo user (Justin) with the Spring 2026 Growth Cycle sample data,
// ported from the original prototype's data.jsx.
//
// Notes:
//  • Entity ids match the original prototype (id-1, g-1, …) so the bundled
//    frontend's hard-coded references keep working against the live API.
//  • Dates are computed relative to "today" so the demo always reads as an
//    in-progress cycle, regardless of when it is seeded.
//  • Re-running wipes and re-creates the demo user's data (idempotent).

import config from '../config.js';
import { bootstrap } from '../server.js';
import { Users } from '../repositories/users.js';
import {
  Cycles, Identities, ProfileItems, Goals, Strategies, Challenges,
  Habits, HabitLogs, Actions, Tasks, Victories, DailyLogs, WeeklyReviews,
} from '../repositories/resources.js';
import { run, tx } from './index.js';
import { addDays, isoDate, todayIso } from '../lib/time.js';

const TODAY = new Date(`${todayIso()}T00:00:00Z`);
const rel = (days) => isoDate(addDays(TODAY, days));

const USER_TABLES = [
  'habit_logs', 'habits', 'actions', 'tasks', 'strategies', 'challenges',
  'goals', 'victories', 'daily_logs', 'weekly_reviews', 'profile_items',
  'identities', 'cycles',
];

const IDENTITY_COLOR = {
  'id-1': { hue: 255, name: 'mirage', soft: 'oklch(94% 0.018 255)', deep: '#1C2537', solid: '#1C2537' },
  'id-2': { hue: 22, name: 'cinnabar', soft: 'oklch(94% 0.04 22)', deep: '#B5363A', solid: '#E2464A' },
  'id-3': { hue: 148, name: 'sage', soft: 'oklch(94% 0.025 148)', deep: 'oklch(40% 0.08 148)', solid: 'oklch(60% 0.10 148)' },
};

export function seed() {
  bootstrap(); // migrate + ensure demo user
  const user = Users.findByEmail(config.demoUser.email);
  const ctx = { userId: user.id };

  tx(() => {
    // Wipe existing demo data for a clean, repeatable seed.
    for (const table of USER_TABLES) {
      run(`DELETE FROM ${table} WHERE user_id = ?`, [user.id]);
    }

    // ── Cycle (relative dates: 61 days in, 26 to go ≈ 70%) ──
    const cycle = Cycles.create(ctx, {
      id: 'cy-spring-2026',
      name: 'Spring 2026 Growth Cycle',
      startDate: rel(-61),
      endDate: rel(26),
      status: 'active',
      vision: 'A 90-day arc to become more devoted, more intentional, more useful in God\'s family.',
    });
    const cycleId = cycle.id;

    // ── W · Identities ──
    const identities = [
      { id: 'id-1', title: 'Devoted Child', statement: 'I am a devoted child of God.', strength: 8, position: 0 },
      { id: 'id-2', title: 'Intentional Husband', statement: 'I am a loving husband who loves my wife with all my heart.', strength: 7, position: 1 },
      { id: 'id-3', title: 'Kingdom Builder', statement: 'I am a kingdom builder who builds God\'s family.', strength: 9, position: 2 },
    ];
    for (const id of identities) {
      Identities.create(ctx, { ...id, cycleId, color: IDENTITY_COLOR[id.id] });
    }

    // ── W · Profile (gratitudes, gifts, passions) ──
    const gratitudes = [
      'Anna\'s laugh at breakfast',
      'The way Eli reaches for my hand in the parking lot',
      'Coffee that\'s still warm when I find it',
      'Friends who tell me the truth',
      'Mercy that finds me before I find it',
    ];
    gratitudes.forEach((text, i) => ProfileItems.create(ctx, { kind: 'gratitude', text, position: i, cycleId }));

    const gifts = [
      'Steadfast presence under pressure',
      'Asking the question others won\'t',
      'Building unhurried environments',
      'Hearing what isn\'t said',
      'A long memory for small details',
    ];
    gifts.forEach((text, i) => ProfileItems.create(ctx, { kind: 'gift', text, position: i, cycleId }));

    const passions = [
      'Long walks with Anna at golden hour',
      'Reading old hymns out loud',
      'Mentoring younger men',
      'Building things with my hands',
      'Hosting around our table',
      'Writing in the margins of my Bible',
      'Quiet mornings',
    ];
    const topRanks = { 0: 1, 4: 2, 5: 3 }; // TOP_PASSIONS = [0, 4, 5]
    passions.forEach((text, i) =>
      ProfileItems.create(ctx, { kind: 'passion', text, position: i, cycleId, rank: topRanks[i] ?? null }),
    );

    // ── I · Goals ──
    Goals.create(ctx, {
      id: 'g-1', cycleId, identityId: 'id-2',
      title: 'Plan and complete 10 meaningful dates with my wife',
      measurable: '10 intentional date nights, each with a shared activity & uninterrupted conversation',
      deadline: rel(77), progress: 30, status: 'Active', emotion: 'Joyful',
      why: 'Because she deserves to feel pursued — and our marriage is the soil everything else grows in.',
      visualization: 'I see us laughing on a rooftop dinner, her hand in mine, the city humming softly below. We are not rushing.',
      affirmation: 'I am an intentional husband, and I feel so joyful as I complete 10 meaningful dates with my wife.',
      position: 0,
      fear: {
        text: 'I\'ll let the calendar fill up with other things and quietly deprioritize her again.',
        where: 'When work runs long on Thursdays — I default to \'we\'ll do it next week\'.',
        cost: 'Another year passes where she settles for being scheduled around. Trust erodes quietly.',
        replacement: 'Time with my wife is the appointment that protects every other one.',
        strategy: 'Block date night on Sundays as a recurring, non-negotiable event. Plan two weeks ahead.',
      },
    });
    Goals.create(ctx, {
      id: 'g-2', cycleId, identityId: 'id-1',
      title: 'Build a 30-minute morning rhythm of scripture & silence',
      measurable: '5 days a week for 12 weeks straight',
      deadline: rel(15), progress: 62, status: 'Active', position: 1,
    });
    Goals.create(ctx, {
      id: 'g-3', cycleId, identityId: 'id-3',
      title: 'Host 6 family discipleship dinners',
      measurable: 'Bi-weekly dinners with rotating guest families through the cycle',
      deadline: rel(92), progress: 16, status: 'Active', position: 2,
    });

    // ── S · Strategies ──
    const strategies = [
      { id: 'st-1', goalId: 'g-1', title: 'Sunday Planning Ritual', description: 'Every Sunday evening, choose the date for the coming week and put it on the calendar before anything else.', priority: 1, status: 'Active' },
      { id: 'st-2', goalId: 'g-1', title: 'Curated Date Library', description: 'Build a running list of 20 date ideas — varied by budget, energy, and season — so \'I don\'t know what to do\' is never the blocker.', priority: 2, status: 'Active' },
      { id: 'st-3', goalId: 'g-1', title: 'Phone-Down Pact', description: 'Phones in the car or on airplane mode. Presence is the gift.', priority: 3, status: 'Active' },
      { id: 'st-4', goalId: 'g-1', title: 'Recap Voice Note', description: 'On the drive home, leave her a voice note about something I noticed about her tonight.', priority: 4, status: 'Draft' },
    ];
    strategies.forEach((s, i) => Strategies.create(ctx, { ...s, position: i }));

    // ── S · Challenges ──
    const challenges = [
      { id: 'ch-1', goalId: 'g-1', text: 'Work runs late and the date gets postponed', type: 'External', solution: 'Date is on the calendar as a meeting; nothing scheduled after 5pm on date days.', backup: 'If genuinely unavoidable, immediately reschedule before bed — never let it disappear.' },
      { id: 'ch-2', goalId: 'g-1', text: 'I run out of ideas and default to \'dinner & a movie\'', type: 'Internal', solution: 'Curated date library + monthly \'novelty night\' theme.', backup: 'Ask her to pick from a shortlist of three.' },
      { id: 'ch-3', goalId: 'g-1', text: 'Childcare logistics make spontaneous dates hard', type: 'External', solution: 'Recurring 2nd-Friday babysitter arrangement booked through August.', backup: 'Trade off with the Kims one Saturday a month.' },
    ];
    challenges.forEach((c, i) => Challenges.create(ctx, { ...c, position: i }));

    // ── E · Habits ──
    const habits = [
      { id: 'h-1', title: 'Say my affirmation out loud', frequency: 'Daily', minimum: 'Even if just once, in the mirror.', goalId: 'g-1', active: true, streak: 7 },
      { id: 'h-2', title: 'Plan tomorrow\'s first hour the night before', frequency: 'Daily', minimum: 'Write one sentence on a sticky note.', goalId: 'g-2', active: true, streak: 5 },
      { id: 'h-3', title: 'Scripture & silence — 30 min', frequency: '5x / week', minimum: '10 minutes counts.', goalId: 'g-2', active: true, streak: 11 },
      { id: 'h-4', title: 'Voice note to my wife about her', frequency: '3x / week', minimum: 'One sentence is plenty.', goalId: 'g-1', active: true, streak: 3 },
      { id: 'h-5', title: 'Pray with the kids before school', frequency: 'Daily', minimum: '30 seconds in the car.', goalId: 'g-3', active: false, streak: 0 },
    ];
    habits.forEach((h, i) => {
      const { streak, ...rest } = h;
      Habits.create(ctx, { ...rest, position: i });
      // Seed completion history (ending yesterday) to produce the streak.
      for (let d = 1; d <= streak; d++) {
        HabitLogs.create(ctx, { habitId: h.id, date: rel(-d), completed: true });
      }
    });

    // ── E · Key actions ──
    const actions = [
      { id: 'a-1', title: 'Book reservation at Casa Verde', time: '9:30 AM', scheduledDate: rel(0), goalId: 'g-1', status: 'Planned', notes: 'She mentioned the patio last summer.' },
      { id: 'a-2', title: 'Pick up the surprise card', time: '12:15 PM', scheduledDate: rel(0), goalId: 'g-1', status: 'Planned', notes: 'Stationery on 4th.' },
      { id: 'a-3', title: 'Call Mom — check in for her birthday week', time: '5:00 PM', scheduledDate: rel(0), goalId: 'g-3', status: 'Done', notes: '' },
      { id: 'a-4', title: 'Read chapter 4 of \'Sacred Marriage\'', time: '9:30 PM', scheduledDate: rel(1), goalId: 'g-1', status: 'Planned', notes: '' },
    ];
    actions.forEach((a, i) => Actions.create(ctx, { ...a, position: i }));

    // ── E · Tasks ──
    const tasks = [
      { id: 't-1', title: 'Send Anna the date night calendar invite', goalId: 'g-1', due: 'Today', done: false },
      { id: 't-2', title: 'Order new journal', goalId: 'g-2', due: 'This week', done: false },
      { id: 't-3', title: 'Confirm August anniversary trip dates', goalId: 'g-1', due: rel(8), done: false },
      { id: 't-4', title: 'Email the Kims about June dinner', goalId: 'g-3', due: rel(7), done: true },
    ];
    tasks.forEach((t, i) => Tasks.create(ctx, { ...t, position: i }));

    // ── R · Victories ──
    const victories = [
      { id: 'v-1', text: 'Completed our first meaningful date night — wine bar on 4th', date: rel(-12), identityId: 'id-2', type: 'Action' },
      { id: 'v-2', text: 'Said my affirmation seven days straight', date: rel(-8), identityId: 'id-2', type: 'Habit' },
      { id: 'v-3', text: 'Had a breakthrough conversation with Anna about our 5-year vision', date: rel(-6), identityId: 'id-2', type: 'Breakthrough' },
      { id: 'v-4', text: 'Two full weeks of morning scripture without missing', date: rel(-14), identityId: 'id-1', type: 'Habit' },
      { id: 'v-5', text: 'Felt God\'s nearness during silence — wept and was unhurried', date: rel(-21), identityId: 'id-1', type: 'Spiritual' },
      { id: 'v-6', text: 'Hosted the Reyes family for our first discipleship dinner', date: rel(-26), identityId: 'id-3', type: 'Action' },
      { id: 'v-7', text: 'Led the kids in prayer every morning this week', date: rel(-31), identityId: 'id-3', type: 'Habit' },
      { id: 'v-8', text: 'Asked forgiveness without defending myself', date: rel(-33), identityId: 'id-2', type: 'Breakthrough' },
      { id: 'v-9', text: 'Read scripture aloud at the dinner table — kids leaned in', date: rel(-38), identityId: 'id-3', type: 'Spiritual' },
      { id: 'v-10', text: 'Skipped the late meeting to be home for bath time', date: rel(-41), identityId: 'id-2', type: 'Action' },
      { id: 'v-11', text: 'Wrote down 5 specific gratitudes for Anna', date: rel(-46), identityId: 'id-2', type: 'Habit' },
      { id: 'v-12', text: 'Cried out to God in the car and felt peace', date: rel(-53), identityId: 'id-1', type: 'Spiritual' },
    ];
    victories.forEach((v) => Victories.create(ctx, { ...v, cycleId }));

    // ── R · Daily logs ──
    const dailyLogs = [
      { id: 'dl-1', date: rel(-1), energy: 6, victory: 'Surprised Anna with coffee in bed before she even asked.', lesson: 'Small, early gestures change the whole tone of the day.' },
      { id: 'dl-2', date: rel(-2), energy: 5, victory: 'Said no to the late meeting.', lesson: 'Boundaries are love said in advance.' },
      { id: 'dl-3', date: rel(-3), energy: 7, victory: 'Sunday rest actually felt restful.', lesson: 'Rest needs to be planned with the same care as work.' },
      { id: 'dl-4', date: rel(-4), energy: 4, victory: 'Apologized first.', lesson: 'Pride loses every time I name it out loud.' },
    ];
    dailyLogs.forEach((d) => DailyLogs.create(ctx, { ...d, cycleId, affirmationSaid: true }));

    // ── R · Weekly reviews ──
    WeeklyReviews.create(ctx, {
      id: 'wr-1', cycleId, weekLabel: 'Week of May 11 — May 17', weekStart: rel(-7),
      wins: 'Three uninterrupted evenings with Anna. Morning rhythm held all five weekdays.',
      misses: 'Skipped Tuesday\'s voice note. Phone crept back into Thursday dinner.',
      lessons: 'When I plan tomorrow before bed, the next morning feels half-won.',
      adjustment: 'Move the phone basket into the kitchen, not the office.',
      share: 'I\'m starting to feel like the husband I\'ve been writing about.',
      complete: true,
    });
    WeeklyReviews.create(ctx, {
      id: 'wr-2', cycleId, weekLabel: 'Week of May 4 — May 10', weekStart: rel(-14),
      wins: 'First date night actually happened. Felt like us again.',
      misses: 'Snapped at the kids on Wednesday. Apologized but it cost something.',
      lessons: 'Sleep is a spiritual discipline.',
      adjustment: '11pm shutdown — phone in the kitchen.',
      share: 'I am not behind. I am right on time.',
      complete: true,
    });
  });

  return user;
}

if (import.meta.url === `file://${process.argv[1]}`) {
  const user = seed();
  // eslint-disable-next-line no-console
  console.log(`✓ Seeded demo data for ${user.email} (${user.name})`);
}
