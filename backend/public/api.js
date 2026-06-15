/* WISER API client — a thin fetch wrapper exposed as window.WiserAPI.
 *
 * Same-origin by default (works when served by the WISER backend). Override
 * the base URL or auth token before load via:
 *   window.WISER_API_BASE  = "http://localhost:4000";
 *   window.WISER_API_TOKEN = "wiser-demo-token";
 */
(function () {
  const BASE = (window.WISER_API_BASE || "").replace(/\/$/, "");
  const TOKEN = window.WISER_API_TOKEN || null;

  async function request(method, path, body) {
    const headers = {};
    if (body !== undefined) headers["Content-Type"] = "application/json";
    if (TOKEN) headers["Authorization"] = "Bearer " + TOKEN;

    const res = await fetch(BASE + path, {
      method,
      headers,
      body: body !== undefined ? JSON.stringify(body) : undefined,
    });

    if (res.status === 204) return null;

    const text = await res.text();
    const json = text ? JSON.parse(text) : null;

    if (!res.ok) {
      const err = new Error((json && json.error && json.error.message) || res.statusText);
      err.status = res.status;
      err.code = json && json.error && json.error.code;
      err.details = json && json.error && json.error.details;
      throw err;
    }
    // Unwrap { data } envelopes for convenience; pass through aggregates.
    return json && Object.prototype.hasOwnProperty.call(json, "data") ? json.data : json;
  }

  // Build a CRUD surface for a resource collection (e.g. "goals").
  function collection(segment) {
    const base = "/api/" + segment;
    const qs = (params) => {
      if (!params) return "";
      const entries = Object.entries(params).filter(([, v]) => v != null && v !== "");
      return entries.length ? "?" + new URLSearchParams(entries).toString() : "";
    };
    return {
      list: (params) => request("GET", base + qs(params)),
      get: (id) => request("GET", base + "/" + id),
      create: (data) => request("POST", base, data),
      update: (id, data) => request("PATCH", base + "/" + id, data),
      remove: (id) => request("DELETE", base + "/" + id),
    };
  }

  const WiserAPI = {
    request,
    base: BASE,

    // Resource collections
    cycles: collection("cycles"),
    identities: collection("identities"),
    profileItems: collection("profile-items"),
    goals: collection("goals"),
    strategies: collection("strategies"),
    challenges: collection("challenges"),
    habits: collection("habits"),
    habitLogs: collection("habit-logs"),
    actions: collection("actions"),
    tasks: collection("tasks"),
    victories: collection("victories"),
    dailyLogs: collection("daily-logs"),
    weeklyReviews: collection("weekly-reviews"),

    // Aggregates / screens
    me: () => request("GET", "/api/me"),
    today: () => request("GET", "/api/today"),
    profile: () => request("GET", "/api/profile"),
    cycleOverview: (id) => request("GET", id ? "/api/cycles/" + id + "/overview" : "/api/cycle-overview"),
    victoryStats: () => request("GET", "/api/stats/victories"),

    // Habit helpers
    toggleHabit: (habitId, payload) => request("POST", "/api/habits/" + habitId + "/toggle", payload || {}),

    // Full legacy app state in the original data.jsx shape.
    loadAll: () => request("GET", "/api/bootstrap"),
  };

  window.WiserAPI = WiserAPI;
})();
