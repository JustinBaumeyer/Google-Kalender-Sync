/**
 * Converts one roster day into shift block objects (one per merged duty block).
 * Entries that share the same shift code and touch or overlap in time are
 * merged right away (e.g. a duty split into contiguous segments). Rendering
 * happens later in shiftBlockToICal_ so blocks can additionally be consolidated
 * across days first (see consolidateShiftBlocks_).
 */
function parseShiftToCal_(shift, legend, teamIndex) {
  legend = legend || {};
  // Merge consecutive entries that share the same shift and touch or overlap
  // (the next one starts at or before the end of the previous) into a block.
  var mergeWindow = consolidationEnabled_() ? consolidateGapMillis_() : 0;
  var blocks = [];
  var entries = shift.data.rosterDetails.entries.slice().sort(function (a, b) {
    return new Date(a.from) - new Date(b.from);
  });
  entries.forEach((dienst) => {
    if (rosterIgnoreList.includes(dienst.shortName)) return;
    var start = new Date(dienst.from);
    var end = new Date(dienst.to);
    var prev = blocks[blocks.length - 1];
    if (
      prev &&
      prev.shortName == dienst.shortName &&
      start.getTime() <= prev.end.getTime() + mergeWindow
    ) {
      if (end.getTime() > prev.end.getTime()) prev.end = end;
    } else {
      blocks.push({
        shortName: dienst.shortName,
        nameWorkplace: dienst.nameWorkplace,
        nameRole: dienst.nameRole,
        nameShiftType: dienst.nameShiftType,
        remark: dienst.bemerkungDienstelement,
        start: start,
        end: end
      });
    }
  });

  var result = [];
  blocks.forEach((block) => {
    var leg = legend[block.shortName] || {};
    var shiftType = leg.shiftTypeName || block.nameShiftType || "";
    var dayKey = teamDayKey_((shift.data.key && shift.data.key.day) || block.start);
    var crew = teamCrew_(
      teamIndex,
      rosterUserId,
      dayKey,
      block.shortName,
      Object.assign({ longName: block.nameWorkplace, shiftTypeName: shiftType }, leg),
      { start: block.start, end: block.end }
    );
    result.push(
      shiftBlock_({
        code: block.shortName,
        arbeitsplatz: block.nameWorkplace,
        rolle: block.nameRole,
        name: leg.longName,
        typ: shiftType,
        bemerkung: block.remark,
        crew: crew,
        start: block.start,
        end: block.end,
        // On-call (Rufbereitschaft) standby should not block availability.
        transparent: oncallAsFree && shiftType == "Rufbereitschaft"
      })
    );
  });
  return { blocks: result };
}

/**
 * Consolidates shift blocks that share the same shift code (and transparency)
 * and touch or overlap in time (optionally within consolidateMaxGapMinutes)
 * into a single block — e.g. a follow-up shift that starts before the previous
 * one ends because of transfer/driving time, or a chain of back-to-back
 * on-call days. Works across day and month boundaries. Matching by shift code
 * (not full title) means a relocated continuation at another workplace still
 * merges; the first segment's title wins. The merged block spans from the first
 * start to the latest end; remarks and team are unioned and the duration is
 * recomputed when rendering. Disabled via the consolidateEvents setting.
 *
 * @param {Array.<Object>} blocks - Blocks from parseShiftToCal_, any order.
 * @return {Array.<Object>} Consolidated blocks in chronological order.
 */
function consolidateShiftBlocks_(blocks) {
  var sorted = blocks.slice().sort(function (a, b) {
    return a.start - b.start;
  });
  if (!consolidationEnabled_()) return sorted;

  var gapMillis = consolidateGapMillis_();
  var result = [];
  // Track the newest block per shift code so an interleaved different shift
  // (e.g. a day shift inside an on-call week) doesn't break the chain it sits in.
  var lastByKey = {};
  sorted.forEach(function (block) {
    // Provisional duties never merge with published ones.
    var key = block.shortName + "|" + block.transparent + "|" + !!block.tentative;
    var prev = lastByKey[key];
    if (prev && block.start.getTime() <= prev.end.getTime() + gapMillis) {
      // The chain is relieved by whoever follows its last part, and it relieves whoever
      // preceded its first: handovers between its own parts are not handovers.
      if (block.end.getTime() > prev.end.getTime()) {
        prev.end = block.end;
        prev.fields.ablösung = block.fields.ablösung.slice();
      }
      shiftMergedFields.forEach(function (name) {
        block.fields[name].forEach(function (value) {
          addUnique_(prev.fields[name], value);
        });
      });
    } else {
      result.push(block);
      lastByKey[key] = block;
    }
  });
  return result;
}

/** Fields that collect several values; consolidated blocks keep each value once. */
var shiftMergedFields = ["bemerkung", "team", "hinweis"];

function addUnique_(list, value) {
  if (value && list.indexOf(value) == -1) list.push(value);
}

/**
 * A duty as the templates see it. Own, provisional and colleague duties all pass
 * through here; a block without start and end is an all-day duty.
 *
 * @param {Object} duty - code, arbeitsplatz, rolle, name, typ, person, bemerkung,
 *   hinweis, crew ({team, ablösung, übernahme}), start, end,
 *   transparent and optionally uid, colleague, tentative, keepSeparate.
 */
function shiftBlock_(duty) {
  var list = function (value) {
    return (Array.isArray(value) ? value : [value]).filter(Boolean).map(String);
  };
  var crew = duty.crew || {};
  return {
    uid: duty.uid,
    shortName: duty.code,
    colleague: !!duty.colleague,
    tentative: !!duty.tentative,
    keepSeparate: !!duty.keepSeparate,
    transparent: !!duty.transparent,
    day: duty.day,
    start: duty.start || null,
    end: duty.end || null,
    fields: {
      code: String(duty.code || ""),
      arbeitsplatz: String(duty.arbeitsplatz || ""),
      rolle: String(duty.rolle || ""),
      name: String(duty.name || ""),
      typ: String(duty.typ || ""),
      person: String(duty.person || ""),
      bemerkung: list(duty.bemerkung),
      team: list(crew.team),
      ablösung: list(crew.ablösung),
      übernahme: list(crew.übernahme),
      hinweis: list(duty.hinweis)
    }
  };
}

var shiftWeekdays = [
  "Sonntag",
  "Montag",
  "Dienstag",
  "Mittwoch",
  "Donnerstag",
  "Freitag",
  "Samstag"
];

/**
 * What the templates can insert for a block. Lists stay lists, so a template can
 * count them or write one line per entry.
 */
function shiftTemplateValues_(block) {
  var values = Object.assign({}, block.fields);
  var zone = rosterZone_();
  var day = block.start ? Utilities.formatDate(block.start, zone, "yyyy-MM-dd") : block.day;
  if (day) {
    var parts = day.split("-"),
      weekday = shiftWeekdays[new Date(day + "T00:00:00Z").getUTCDay()];
    values.datum = parts[2] + "." + parts[1] + "." + parts[0];
    values["datum:kurz"] = parts[2] + "." + parts[1] + ".";
    values.wochentag = weekday;
    values["wochentag:kurz"] = weekday.slice(0, 2);
  }
  if (block.start) {
    values.beginn = Utilities.formatDate(block.start, zone, "HH:mm");
    values.ende = Utilities.formatDate(block.end, zone, "HH:mm");
    values.dauer = formatDuration_(block.start, block.end);
  }
  return values;
}

var previewDutyKey = "previewDuty";

/**
 * Keeps the next own duty for the preview of the template editor, in the account's own
 * cache and for six hours at most: the editor then shows a real duty without asking the
 * roster again. Crew lists are only filled for placeholders the templates used in this
 * run, and only when the team view could be read (`crewLoaded`), so `crew` says which
 * of them are known.
 */
function rememberPreviewDuty_(blocks, crewLoaded) {
  var cache = annualCache_();
  if (!cache || teamCrewSuspended) return;
  var now = Date.now();
  var own = blocks.filter(function (block) {
    return block.start && !block.colleague;
  });
  var next =
    own.filter(function (block) {
      return block.end.getTime() > now;
    })[0] || own[own.length - 1];
  try {
    if (!next) cache.remove(previewDutyKey);
    else
      cache.put(
        previewDutyKey,
        JSON.stringify({
          tentative: !!next.tentative,
          values: shiftTemplateValues_(next),
          crew: {
            team: !!crewLoaded && teamCrewWanted_("team"),
            ablösung: !!crewLoaded && teamCrewWanted_("ablösung"),
            übernahme: !!crewLoaded && teamCrewWanted_("übernahme")
          }
        }),
        21600
      );
  } catch (err) {
    // The preview falls back to its examples.
  }
}

function readPreviewDuty_() {
  var cache = annualCache_();
  try {
    var duty = cache && JSON.parse(cache.get(previewDutyKey) || "null");
    return duty && duty.values && typeof duty.values == "object" ? duty : null;
  } catch (err) {
    return null;
  }
}

/** The title from the person's template; provisional duties always say so first. */
function shiftBlockTitle_(block) {
  var template = preference_(block.colleague ? "colleagueTitleTemplate" : "rosterTitleTemplate");
  var title = renderTitleTemplate_(template, shiftTemplateValues_(block));
  return (block.tentative ? "Vorläufig: " : "") + (title || block.fields.code);
}

/** Plain text, or the HTML Google Calendar renders when the template uses formatting. */
function shiftBlockDescription_(block) {
  return renderDescriptionTemplate_(
    preference_("descriptionTemplate"),
    shiftTemplateValues_(block)
  );
}

/**
 * Renders a shift block into a VEVENT, with title and description from the templates.
 * Times are taken only now, so consolidated blocks show their whole span.
 */
function shiftBlockToICal_(block) {
  // Blocks are already consolidated by duty code, so the later pass over all calendar
  // sources, which only compares titles, leaves them alone.
  var options = { transparent: block.transparent, keepSeparate: true, tentative: block.tentative };
  if (!block.start) {
    var day = new Date(block.day + "T00:00:00Z");
    return generateAllDayICalEntry_(
      block.uid,
      day,
      new Date(day.getTime() + 86400000),
      shiftBlockTitle_(block),
      shiftBlockDescription_(block),
      options
    );
  }
  var start = toICalDate_(block.start);
  var end = toICalDate_(block.end);
  // A shift is identified by its code and start. The UID also contains the end, as it
  // always has in existing calendars, so the identity is remembered separately:
  // overtime moves the end and must change the existing event, not add a second one.
  var uid = block.uid || block.shortName + start + end;
  if (!block.uid) rosterShiftKeys.set(uid, block.shortName + start);
  return generateICalEntry_(
    uid,
    start,
    end,
    shiftBlockTitle_(block),
    shiftBlockDescription_(block),
    options
  );
}
