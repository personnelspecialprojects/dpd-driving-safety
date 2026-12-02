/* ============================================================
   data.js — shared data layer + compliance engine
   Loaded after the foundation (index.html). Depends on DS.*

   FIELD NAMES: these come from the documented schema and the field
   names that worked in the Power Automate flows. The one field not yet
   confirmed against a live list is Physicals → "ExpirationDate" (the new
   per-employee expiry). To avoid the "$select on a missing field returns
   400" landmine, loads fetch ALL fields (no $select) — robust but heavier.
   Once fields are verified with DS.inspectList(...), we can add $select
   for performance. If a field name here is wrong, screens will show blanks
   rather than error, and the fix is a one-word edit in this file.
   ============================================================ */
(function () {

  /* ---- date helpers ---- */
  function addYears(d, n) { const x = new Date(d); x.setFullYear(x.getFullYear() + n); return x; }
  function addMonths(d, n) { const x = new Date(d); x.setMonth(x.getMonth() + n); return x; }
  function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
  function startOfToday() { const d = new Date(); d.setHours(0, 0, 0, 0); return d; }

  DS.fmtDateTime = function (v) {
    const d = DS.parseDate(v);
    if (!d) return "—";
    return d.toLocaleString("en-US", { year: "numeric", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" });
  };

  /* ---- driver designation (job-duty; manually maintained) ---- */
  // Records that come from Julie's master spreadsheet are a fallback only.
  const FALLBACK_SOURCES = ["Master Sheet", "Legacy Migration"];
  function isFallbackSource(rec) { return FALLBACK_SOURCES.includes(String((rec && rec.Source) || "").trim()); }
  // A physical's date for "which is newest": test date, or (if only an
  // expiration/due date is known) that date minus the standard cycle.
  function physicalEffectiveDate(p, defaultYears) {
    const t = DS.parseDate(p.PhysicalDate);
    if (t) return t;
    const e = DS.parseDate(p.ExpirationDate);
    return e ? addYears(e, -defaultYears) : null;
  }

  // Blank DriverStatus = nobody has assigned a designation yet. For compliance it is
  // still treated as Primary (the default), but it's surfaced on the Dashboard.
  function isUnassigned(r) { return !String((r && r.DriverStatus) || "").trim(); }
  function designation(r) {
    // Case/spacing-tolerant, and accepts the spreadsheet's older terms
    // ("Non-Primary" = Secondary) so a hand-typed value can't fall back to Primary.
    const s = String((r && r.DriverStatus) || "").trim().toLowerCase().replace(/[\s_-]+/g, " ");
    if (s === "secondary" || s === "non primary" || s === "nonprimary") return "Secondary";
    if (s === "non driver" || s === "nondriver") return "Non-Driver";
    return "Primary";                                                     // default Primary
  }
  function physicalRequired(r) { return designation(r) === "Primary"; }             // only Primary
  function courseRequired(r) { return designation(r) !== "Non-Driver"; }            // Primary + Secondary

  /* ---- misc row helpers ---- */
  /* ---- Identity -----------------------------------------------------------
     Employee IDs are compared without leading zeros (055411 = 55411).
     Some source files use badge numbers instead, so every upload is matched
     through DS.ids.resolve: Employee Number first, then Badge (incl. R/T
     badges). Names never link a record by themselves — they only break a
     tie when a number is one person's Employee # and another's badge, and
     suggest likely matches for rows that match no one. */
  function empKey(v) {
    const s = String(v == null ? "" : v).trim().toUpperCase();
    return /^\d+$/.test(s) ? (s.replace(/^0+/, "") || "0") : s;
  }
  function normBadge(v) {
    const s = String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, "");
    if (!s) return "";
    const m = s.match(/^([A-Z]*)0*(\d+)$/);
    return m ? m[1] + m[2] : s;
  }
  function nameTokens(v) {
    return String(v || "").toUpperCase().replace(/[^A-Z\s,'-]/g, " ").split(/[\s,]+/).filter(Boolean);
  }
  // 0 = no match, 1 = last name matches, 2 = last + first name match
  function nameScore(r, name) {
    if (!r || !name) return 0;
    const nt = new Set(nameTokens(name));
    const last = nameTokens(r.LastName);
    if (!last.length || !last.every(t => nt.has(t))) return 0;
    const first = nameTokens(r.Title).filter(t => !last.includes(t))[0];
    return first && nt.has(first) ? 2 : 1;
  }
  DS.ids = {
    empKey, normBadge, nameScore,
    index(roster) {
      const byEmp = new Map(), byBadge = new Map();
      const add = (m, k, r) => { if (!k) return; if (!m.has(k)) m.set(k, []); m.get(k).push(r); };
      roster.forEach(r => { add(byEmp, empKey(r.EmployeeId), r); add(byBadge, normBadge(r.Badge), r); });
      return { byEmp, byBadge, roster };
    },
    // → { rec, method: "employee" | "badge" | null, conflict?, byName?, other?, suggestions? }
    resolve(ix, id, name) {
      const raw = String(id == null ? "" : id).trim();
      // Combined values like "123456/8812" (employee # and badge in one cell): try each part.
      const parts = raw.split(/[\/\\|,;]+/).map(x => x.trim()).filter(Boolean);
      if (parts.length > 1) {
        const hits = parts.map(pt => DS.ids.resolve(ix, pt, name)).filter(h => h.rec);
        const recs = Array.from(new Set(hits.map(h => h.rec)));
        if (recs.length === 1) return Object.assign({}, hits[0], { split: true });
        if (recs.length > 1) {
          const scored = recs.map(r => [r, nameScore(r, name)]).sort((a, b) => b[1] - a[1]);
          const top = scored[0][0], decided = scored[0][1] > scored[1][1];
          const hit = hits.find(h => h.rec === top);
          return { rec: top, method: hit.method, conflict: true, byName: decided, other: scored[1][0], split: true };
        }
        return DS.ids.resolve(ix, "", name);             // no part matched → name suggestions only
      }
      const pick = list => list.find(isActive) || list[0];
      const e = raw ? (ix.byEmp.get(empKey(raw)) || []) : [];
      // A value can be a badge only if it has a letter prefix (R/T...) or is 5 digits or fewer as
      // written. A 6-digit number like 055411 is an Employee #, never a badge.
      const badgeLike = /[A-Za-z]/.test(raw) || raw.replace(/\D/g, "").length <= 5;
      const b = raw && badgeLike ? (ix.byBadge.get(normBadge(raw)) || []) : [];
      const eR = e.length ? pick(e) : null, bR = b.length ? pick(b) : null;
      if (eR && bR && eR !== bR) {                       // one person's Employee #, another's badge
        const se = nameScore(eR, name), sb = nameScore(bR, name);
        if (sb > se) return { rec: bR, method: "badge", conflict: true, byName: true, other: eR };
        return { rec: eR, method: "employee", conflict: true, byName: se > sb, other: bR };
      }
      if (eR) return { rec: eR, method: "employee" };
      if (bR) return { rec: bR, method: "badge" };
      let suggestions = [];
      if (name) {
        suggestions = ix.roster.filter(r => nameScore(r, name) === 2);
        if (!suggestions.length) suggestions = ix.roster.filter(r => nameScore(r, name) === 1 && isActive(r)).slice(0, 3);
      }
      return { rec: null, method: null, suggestions: suggestions.slice(0, 3) };
    },
  };
  function isActive(r) {
    const v = r.ActiveEmployee;
    return v === true || v === 1 || String(v).toLowerCase() === "yes";
  }
  function cfgNum(config, key, dflt) {
    const v = config[key];
    return (v === 0 || v) ? Number(v) : dflt;
  }

  const DEFAULT_COURSES = "Defensive Driving Basics;Defensive Driving Principles;Distracted Driving For Law Enforcement";

  /* ============================================================
     DS.data — load + cache the core lists, build lookup indexes
     ============================================================ */
  DS.data = {
    cache: null,

    async load(force) {
      if (this.cache && !force) return this.cache;
      const L = DS.LISTS;
      const [roster, courses, physicals, accidents, awards, configArr] = await Promise.all([
        DS.spGet(L.roster),
        DS.spGet(L.courses),
        DS.spGet(L.physicals),
        DS.spGet(L.accidents),
        DS.spGet(L.awards),
        DS.spGet(L.config, { top: 1 }),
      ]);
      const config = configArr[0] || {};
      const cache = { roster, courses, physicals, accidents, awards, config };
      cache.idx = buildIndexes(cache);
      this.cache = cache;
      return cache;
    },

    clear() { this.cache = null; },
  };

  function buildIndexes(cache) {
    const config = cache.config;
    const idx = {
      // alert timing
      courseLeadDays: cfgNum(config, "CourseAlertLeadDays", 30),
      physLeadDays: cfgNum(config, "PhysicalAlertLeadDays", 30),
      // compliance rules (safe defaults — app works before these columns exist)
      courseRenewalYears: cfgNum(config, "CourseRenewalYears", 3),
      courseGraceMonths: cfgNum(config, "CourseGraceMonths", 12),
      physicalDefaultYears: cfgNum(config, "PhysicalDefaultYears", 2),
      physicalGraceMonths: cfgNum(config, "PhysicalGraceMonths", 20),   // new Primary drivers: first physical due this long after hire
      awardMilestoneYears: cfgNum(config, "AwardMilestoneYears", 5),
      awardResetPointThreshold: cfgNum(config, "AwardResetPointThreshold", 0),
      // driving-eligibility (point-based, rolling window)
      pointRolloffMonths: cfgNum(config, "PointRolloffMonths", 24),
      restrictivePoints: cfgNum(config, "RestrictivePoints", 4),
      noDrivingPoints: cfgNum(config, "NoDrivingPoints", 5),
      activePoints: {},     // emp -> sum of FinalPoints within the roll-off window
      // required courses + tickets
      requiredTitles: String(config.RequiredCourseTitles || DEFAULT_COURSES)
        .split(";").map(t => t.trim()).filter(Boolean),
      ticketCategories: String(config.TicketCategories || "")
        .split(";").map(t => t.trim()).filter(Boolean),
      allowMark: config.AllowMarkAsAwarded === true || String(config.AllowMarkAsAwarded).toLowerCase() === "yes",
      rosterByEmp: {},
      ids: DS.ids.index(cache.roster),
      activeRoster: [],
      courseLatest: {},     // emp -> { title -> Date }
      physLatest: {},       // emp -> physical record (most recent by PhysicalDate)
      qualResetDate: {},    // emp -> Date (latest qualifying accident)
      highestAward: {},     // emp -> number
      // raw per-employee records, for the Roster detail "Records" section
      coursesByEmp: {}, physicalsByEmp: {}, accidentsByEmp: {},
    };
    function pushTo(map, emp, rec) { (map[emp] = map[emp] || []).push(rec); }

    /* One roster record per employee. If an Employee # has more than one
       record (e.g. "012345" and "12345"), the app uses the same copy
       everywhere: active first, then one with a designation, then the newest.
       Otherwise a designation saved on one copy could be ignored when the
       other copy is read — e.g. a Secondary still showing a physical due. */
    const better = (a, b) => {          // is a a better pick than b?
      if (isActive(a) !== isActive(b)) return isActive(a);
      if (isUnassigned(a) !== isUnassigned(b)) return !isUnassigned(a);
      return (a.Id || 0) > (b.Id || 0);
    };
    idx.duplicateEmps = 0;
    cache.roster.forEach(r => {
      const emp = empKey(r.EmployeeId);
      if (!emp) { if (isActive(r)) idx.activeRoster.push(r); return; }
      const cur = idx.rosterByEmp[emp];
      if (cur) idx.duplicateEmps++;
      if (!cur || better(r, cur)) idx.rosterByEmp[emp] = r;
    });
    Object.keys(idx.rosterByEmp).forEach(emp => { const r = idx.rosterByEmp[emp]; if (isActive(r)) idx.activeRoster.push(r); });

    /* ---- History model --------------------------------------------------
       Every record is kept (an employee log); nothing is overwritten.
       Status comes from the best record:
         • Real records — uploads, manual entries, actual exam history —
           compete by date; the newest wins.
         • Master-sheet records (Julie's spreadsheet; older ones are tagged
           "Legacy Migration") are a FALLBACK: used only when no real record
           exists for that course title / that physical.
         • Pending physicals are history only; they don't set a due date.
       idx.courseInEffect / idx.physInEffect remember which record counts,
       so the Records panel can mark it. */
    const courseReal = {}, courseFallback = {};
    idx.courseInEffect = {};
    cache.courses.forEach(c => {
      const emp = empKey(c.EmployeeId);
      const title = String(c.CourseTitle || "").trim();
      const d = DS.parseDate(c.DateCompleted);
      if (emp) pushTo(idx.coursesByEmp, emp, c);
      if (!emp || !title || !d) return;
      const bucket = isFallbackSource(c) ? courseFallback : courseReal;
      const m = (bucket[emp] = bucket[emp] || {});
      if (!m[title] || d > m[title].d) m[title] = { d, rec: c };
    });
    new Set(Object.keys(courseReal).concat(Object.keys(courseFallback))).forEach(emp => {
      const real = courseReal[emp] || {}, fb = courseFallback[emp] || {};
      const titles = new Set(Object.keys(real).concat(Object.keys(fb)));
      const latest = (idx.courseLatest[emp] = {}), eff = (idx.courseInEffect[emp] = {});
      titles.forEach(t => { const pick = real[t] || fb[t]; latest[t] = pick.d; eff[t] = pick.rec; });
    });

    const physReal = {}, physFallback = {};
    cache.physicals.forEach(p => {
      const emp = empKey(p.EmployeeId);
      if (!emp) return;
      pushTo(idx.physicalsByEmp, emp, p);
      if (String(p.Result || "").trim().toLowerCase() === "pending") return;
      const d = physicalEffectiveDate(p, idx.physicalDefaultYears);
      if (!d) return;
      const bucket = isFallbackSource(p) ? physFallback : physReal;
      if (!bucket[emp] || d > bucket[emp].d) bucket[emp] = { d, rec: p };
    });
    new Set(Object.keys(physReal).concat(Object.keys(physFallback))).forEach(emp => {
      idx.physLatest[emp] = (physReal[emp] || physFallback[emp]).rec;
    });
    idx.physInEffect = idx.physLatest;

    /* Awards need PROOF of safe driving, not just an absence of accidents on file.
       Accident records are only trusted from this date forward: the Admin setting
       "Accident records complete from" (Config.AccidentRecordsStartDate), or — if
       that's blank — the oldest accident on file. No accident records at all means
       no one is award-eligible. */
    const cfgStart = DS.parseDate(config.AccidentRecordsStartDate);
    let earliestAccident = null;
    cache.accidents.forEach(a => { const d = DS.parseDate(a.AccidentDate); if (d && (!earliestAccident || d < earliestAccident)) earliestAccident = d; });
    idx.accidentRecordsStart = cfgStart || earliestAccident || null;
    idx.accidentRecordsSource = cfgStart ? "setting" : earliestAccident ? "oldest accident on file" : null;

    const ptsCutoff = addMonths(startOfToday(), -idx.pointRolloffMonths);
    idx.ptsCutoff = ptsCutoff;
    cache.accidents.forEach(a => {
      const emp = empKey(a.EmployeeId);
      if (!emp) return;
      pushTo(idx.accidentsByEmp, emp, a);
      const streak = String(a.CountsAgainstStreak || "").trim();
      const fp = Number(a.FinalPoints) || 0;
      const d = DS.parseDate(a.AccidentDate);
      if (!d) return;
      // awards: streak reset on a qualifying accident
      const qualifies = streak === "Force Yes" || (streak === "Auto" && fp > idx.awardResetPointThreshold);
      if (qualifies && (!idx.qualResetDate[emp] || d > idx.qualResetDate[emp])) idx.qualResetDate[emp] = d;
      // driving points: sum within roll-off window, excluding accidents forced not to count
      if (streak !== "Force No" && d >= ptsCutoff) idx.activePoints[emp] = (idx.activePoints[emp] || 0) + fp;
    });

    cache.awards.forEach(a => {
      const emp = empKey(a.EmployeeId);
      const m = Number(a.MilestoneYears) || 0;
      if (!emp) return;
      if (!idx.highestAward[emp] || m > idx.highestAward[emp]) idx.highestAward[emp] = m;
    });

    return idx;
  }

  /* ============================================================
     DS.compute — per-employee status + dashboard "due" lists.
     Per-employee functions power the Roster detail panel; the
     due-list functions power the Dashboard.
     ============================================================ */
  DS.compute = {

    /* Physical: due date is the per-employee expiration date if present,
       otherwise last physical + 2 years. Employees with no physical on
       record return null (not flagged here — that's a separate
       "who is required to have one" question). */
    /* Physical: Primary drivers (the default) are required to have one, so a
       Primary with none on record is "Missing" (overdue-level). Secondary
       drivers aren't required — a missing physical isn't a violation, but an
       expiring one is still surfaced (lower priority). Due date is the
       per-employee expiration if present, else last physical + fallback years. */
    physicalFor(cache, emp) {
      const r = cache.idx.rosterByEmp[emp] || {};
      const desig = designation(r);
      const required = desig === "Primary";        // only Primary requires a physical
      const applicable = desig !== "Non-Driver";   // Non-Driver: physicals don't apply at all
      const p = cache.idx.physLatest[emp];
      const today = startOfToday();
      if (!p) {
        // New-hire grace: a Primary driver's first physical is due hire date + grace months.
        const hire = DS.parseDate(r.HireDate);
        const graceEnd = required && hire ? addMonths(hire, cache.idx.physicalGraceMonths) : null;
        if (graceEnd && graceEnd >= today) {
          return { has: false, required, applicable, desig, dueDate: graceEnd, missing: false, overdue: false,
                   inGrace: true, graceEnd, status: "New hire" };
        }
        return { has: false, required, applicable, desig, dueDate: null, graceEnd,
                 missing: required, overdue: required,
                 status: required ? "Missing" : (applicable ? "None on record" : "Not applicable") };
      }
      const exp = DS.parseDate(p.ExpirationDate);
      const pd = DS.parseDate(p.PhysicalDate);
      const dueDate = exp || (pd ? addYears(pd, cache.idx.physicalDefaultYears) : null);
      const overdue = !!dueDate && dueDate < today;
      return { has: true, required, applicable, desig, dueDate, missing: false, overdue,
               lastDate: pd, fromExpiry: !!exp, status: overdue ? "Overdue" : "Current" };
    },

    /* Courses: cycle status + due date, using the required-course set. */
    coursesFor(cache, emp) {
      const r = cache.idx.rosterByEmp[emp] || {};
      const applicable = designation(r) !== "Non-Driver";   // courses don't apply to Non-Drivers
      const req = cache.idx.requiredTitles;
      const cm = cache.idx.courseLatest[emp] || {};
      const dates = req.map(t => cm[t] || null);
      const anyBlank = dates.some(d => !d);
      const allBlank = dates.every(d => !d);
      const hire = DS.parseDate(r.HireDate);
      let status, dueDate;
      if (anyBlank) {
        status = allBlank ? "Not started" : "Incomplete";
        dueDate = hire ? addMonths(hire, cache.idx.courseGraceMonths) : null;   // grace from hire
      } else {
        status = "Renewal due";
        const minTime = Math.min.apply(null, dates.map(d => d.getTime()));
        dueDate = addYears(new Date(minTime), cache.idx.courseRenewalYears);      // renewal cycle
      }
      return { status, dueDate, applicable, doneCount: dates.filter(Boolean).length, requiredCount: req.length };
    },

    /* Driving eligibility from active points (rolling window). */
    drivingStatusFor(cache, emp) {
      const pts = cache.idx.activePoints[emp] || 0;
      let status = "Normal";
      if (pts >= cache.idx.noDrivingPoints) status = "No-Driving";
      else if (pts >= cache.idx.restrictivePoints) status = "Restrictive";
      // Manual override (Roster columns DrivingOverride / DrivingOverrideUntil /
      // DrivingOverrideNote) — for restrictions points can't express (e.g. medical)
      // or to clear a points-based status. Expires automatically after its end date.
      const r = cache.idx.rosterByEmp[emp] || {};
      const ov = String(r.DrivingOverride || "").trim();
      if (["Normal", "Restrictive", "No-Driving"].includes(ov)) {
        const until = DS.parseDate(r.DrivingOverrideUntil);
        if (!until || until >= startOfToday()) {
          return { points: pts, status: ov, computed: status, override: true,
                   overrideUntil: until, overrideNote: String(r.DrivingOverrideNote || "") };
        }
      }
      return { points: pts, status };
    },

    /* Award: next milestone + the date it's reached. */
    /* The award clock starts at the LATEST of: hire date, the date accident records
       are complete from, and the last streak-resetting accident. Milestones count
       from there. No accident records → paused; no hire date → not eligible. */
    awardFor(cache, emp) {
      const hire = DS.parseDate((cache.idx.rosterByEmp[emp] || {}).HireDate);
      const highest = cache.idx.highestAward[emp] || 0;
      const next = highest + cache.idx.awardMilestoneYears;
      const records = cache.idx.accidentRecordsStart;
      if (!records) return { nextMilestone: next, highest, eligibleDate: null, eligible: false, paused: true };
      if (!hire) return { nextMilestone: next, highest, eligibleDate: null, eligible: false, noHire: true };
      const reset = cache.idx.qualResetDate[emp] || null;
      let start = hire, startReason = "hire date";
      if (records > start) { start = records; startReason = "accident records start"; }
      if (reset && reset > start) { start = reset; startReason = "last accident"; }
      // Full years of confirmed safe driving (all three conditions met) as of today
      const today = startOfToday(), step = cache.idx.awardMilestoneYears;
      let years = today.getFullYear() - start.getFullYear();
      if (addYears(start, years) > today) years--;
      // Highest milestone fully earned (a multiple of the interval, e.g. 5/10/15)
      const achieved = step > 0 ? Math.floor(Math.max(0, years) / step) * step : 0;
      if (achieved >= step && achieved > highest) {
        return { nextMilestone: achieved, highest, resetDate: start, clockStart: start, startReason,
                 eligibleDate: addYears(start, achieved), eligible: true, safeYears: years };
      }
      const upcoming = Math.max(highest, achieved) + step;          // next level not yet reached
      return { nextMilestone: upcoming, highest, resetDate: start, clockStart: start, startReason,
               eligibleDate: addYears(start, upcoming), eligible: false, safeYears: years };
    },

    /* ---- Dashboard due-lists (active employees only) ---- */
    physicalsDue(cache) {
      const today = startOfToday();
      const cutoff = addDays(today, cache.idx.physLeadDays);
      const out = [];
      cache.idx.activeRoster.forEach(r => {
        const emp = empKey(r.EmployeeId);
        const s = this.physicalFor(cache, emp);
        if (!s.required) return;                                       // only Primary (or unassigned) drivers need a physical
        let urgency = null;
        if (s.required && s.missing) urgency = "missing";               // Primary, none on record
        else if (s.dueDate && s.dueDate <= cutoff) urgency = s.overdue ? "overdue" : "due";
        if (!urgency) return;
        out.push({
          employeeId: emp, name: r.Title, dueDate: s.dueDate,
          required: s.required, urgency, newHire: !!s.inGrace,
          overdue: urgency === "overdue" || urgency === "missing",
        });
      });
      const rank = u => ({ missing: 0, overdue: 1, due: 2 }[u]);
      out.sort((a, b) => {
        if (a.required !== b.required) return a.required ? -1 : 1;      // Primary first
        if (rank(a.urgency) !== rank(b.urgency)) return rank(a.urgency) - rank(b.urgency);
        const ad = a.dueDate ? a.dueDate.getTime() : Infinity;
        const bd = b.dueDate ? b.dueDate.getTime() : Infinity;
        return ad - bd;
      });
      return out;
    },

    coursesDue(cache) {
      const today = startOfToday();
      const cutoff = addDays(today, cache.idx.courseLeadDays);
      const out = [];
      cache.idx.activeRoster.forEach(r => {
        const emp = empKey(r.EmployeeId);
        const s = this.coursesFor(cache, emp);
        if (!s.applicable) return;                                     // Non-Driver: courses don't apply
        if (s.dueDate && s.dueDate <= cutoff) {
          out.push({ employeeId: emp, name: r.Title, dueDate: s.dueDate, status: s.status, overdue: s.dueDate < today });
        }
      });
      out.sort((a, b) => a.dueDate - b.dueDate);
      return out;
    },

    /* Active employees with no designation assigned yet. */
    needsDesignation(cache) {
      return cache.idx.activeRoster
        .filter(isUnassigned)
        .map(r => ({ employeeId: empKey(r.EmployeeId), name: r.Title, rank: r.Rank || "", record: r }))
        .sort((a, b) => String(a.name || "").localeCompare(String(b.name || "")));
    },

    /* Employees currently on Restrictive or No-Driving status. */
    drivingRestricted(cache) {
      const out = [];
      cache.idx.activeRoster.forEach(r => {
        const emp = empKey(r.EmployeeId);
        const s = this.drivingStatusFor(cache, emp);
        if (s.status !== "Normal") out.push({ employeeId: emp, name: r.Title, points: s.points, status: s.status });
      });
      out.sort((a, b) => {
        if (a.status !== b.status) return a.status === "No-Driving" ? -1 : 1;  // No-Driving first
        return b.points - a.points;
      });
      return out;
    },

    awardsEligible(cache) {
      const out = [];
      cache.idx.activeRoster.forEach(r => {
        const emp = empKey(r.EmployeeId);
        const s = this.awardFor(cache, emp);
        if (s.eligible) {
          out.push({ employeeId: emp, name: r.Title, nextMilestone: s.nextMilestone, eligibleDate: s.eligibleDate });
        }
      });
      out.sort((a, b) => a.eligibleDate - b.eligibleDate);
      return out;
    },
  };

  /* small shared exports for screens */
  DS.util = { addYears, addMonths, addDays, startOfToday, empKey, isActive, designation, isUnassigned, physicalRequired, courseRequired, isFallbackSource };

})();
