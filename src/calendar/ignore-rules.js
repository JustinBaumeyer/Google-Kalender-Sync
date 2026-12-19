/**
 * Returns the configured ignore rules, or an empty array when the setting is
 * missing (e.g. a settings.gs that predates the feature).
 */
function getIgnoreRules_() {
  return typeof ignoreEvents !== "undefined" && Array.isArray(ignoreEvents) ? ignoreEvents : [];
}

var IGNORE_WEEKDAYS = {
  so: 1,
  sun: 1,
  sunday: 1,
  sonntag: 1,
  mo: 2,
  mon: 2,
  monday: 2,
  montag: 2,
  di: 3,
  tue: 3,
  tuesday: 3,
  dienstag: 3,
  mi: 4,
  wed: 4,
  wednesday: 4,
  mittwoch: 4,
  do: 5,
  thu: 5,
  thursday: 5,
  donnerstag: 5,
  fr: 6,
  fri: 6,
  friday: 6,
  freitag: 6,
  sa: 7,
  sat: 7,
  saturday: 7,
  samstag: 7
};

/**
 * Checks whether a title matches a rule's title pattern: a RegExp is tested
 * against the title, a string matches case-insensitively as a substring.
 */
function ignoreTitleMatches_(pattern, title) {
  if (pattern instanceof RegExp) {
    pattern.lastIndex = 0; // Global/sticky rules are independent for each event.
    return pattern.test(title);
  }
  return title.toLowerCase().indexOf(String(pattern).trim().toLowerCase()) > -1;
}

/**
 * Normalizes a "H:MM" / "HH:MM" string to "HH:MM" for comparison.
 */
function normalizeIgnoreTime_(value) {
  var m = /^\s*(\d{1,2}):(\d{2})\s*$/.exec(String(value));
  return m ? (m[1].length == 1 ? "0" : "") + m[1] + ":" + m[2] : String(value).trim();
}

/** Source selection has already narrowed the list. All other fields must match together. */
function ignoreRuleMatches_(rule, title, start, end) {
  if (typeof rule === "string" || rule instanceof RegExp)
    return title != null && ignoreTitleMatches_(rule, title);
  if (rule.title != null && (title == null || !ignoreTitleMatches_(rule.title, title)))
    return false;
  if (rule.from) {
    // DTEND is exclusive. A point event still has a start day.
    if (!start) return false;
    var day = start.slice(0, 10);
    if (day > rule.to || (day < rule.from && (!end || end <= rule.from + "T00:00:00")))
      return false;
  }
  if (rule.weekday != null) {
    var wd =
      typeof rule.weekday === "number"
        ? rule.weekday
        : IGNORE_WEEKDAYS[String(rule.weekday).trim().toLowerCase()];
    if (!start || new Date(start.slice(0, 10) + "T00:00:00Z").getUTCDay() + 1 != wd) return false;
  }
  if (rule.start != null && (!start || start.slice(11, 16) != normalizeIgnoreTime_(rule.start)))
    return false;
  if (rule.end != null && (!end || end.slice(11, 16) != normalizeIgnoreTime_(rule.end)))
    return false;
  // Empty legacy objects must not match everything.
  return (
    rule.sourceIndex != null ||
    rule.from != null ||
    rule.title != null ||
    rule.weekday != null ||
    rule.start != null ||
    rule.end != null
  );
}

/** Undated rules retain the original series-level match against DTSTART. */
function isIgnoredEvent_(component, rules) {
  var event = new ICAL.Event(component, { exceptions: [] });
  var start, end;
  // Pre-existing rules read non-UTC times as written in the source.
  function clock(time, property) {
    if (rules && rules[0].sourceIndex == null && !time.isDate && time.zone.tzid != "UTC")
      return time.toString();
    return exclusionWallTime_(time, property);
  }
  try {
    var property = component.getFirstProperty("dtstart");
    if (property) {
      start = clock(event.startDate, property);
      end = clock(event.endDate, component.getFirstProperty("dtend") || property);
    }
  } catch (e) {
    // Rules without time criteria can still match incomplete events.
  }
  return (rules || getIgnoreRules_()).some(function (rule) {
    return ignoreRuleMatches_(rule, event.summary, start, end);
  });
}

/** ISO wall time in the destination calendar. Dates and floating times already use its clock. */
function exclusionWallTime_(time, property) {
  if (time.isDate) return time.toString() + "T00:00:00";
  var zone = targetCalendarTimeZone || rosterTimeZone || Session.getScriptTimeZone();
  var format = "yyyy-MM-dd'T'HH:mm:ss";
  if (time.zone.tzid == "UTC") return Utilities.formatDate(time.toJSDate(), zone, format);
  var source = property.getParameter("tzid");
  source = tzidreplace[source] || source;
  if (!source || source == zone || tzids.indexOf(source) == -1) return time.toString();
  return Utilities.formatDate(Utilities.parseDate(time.toString(), source, format), zone, format);
}

// Keep only the relevant date rules alongside each component for gap consolidation.
// Weak keys keep this metadata out of the feed, calendar and event digest.
var dateRulesByEvent = new WeakMap();

function excludedEventSpan_(first, last, rules) {
  var start = exclusionWallTime_(first.startDate, first.component.getFirstProperty("dtstart"));
  var end = exclusionWallTime_(
    last.endDate,
    last.component.getFirstProperty("dtend") || last.component.getFirstProperty("dtstart")
  );
  return rules.some(function (rule) {
    return ignoreRuleMatches_(rule, first.summary, start, end);
  });
}

function crossesExcludedDates_(first, last) {
  var rules = dateRulesByEvent.get(first.component) || [];
  var other = dateRulesByEvent.get(last.component);
  if (other && other !== rules) rules = rules.concat(other);
  return rules.length && excludedEventSpan_(first, last, rules);
}

/**
 * Filter before consolidation and indexing. Materialize only the exclusions of a series,
 * so preview, Calendar writes and recovery of deleted instances share the same EXDATEs.
 */
function excludeDateRanges_(components, rules) {
  var overrides = new Map();
  var series = [];
  var kept = components.filter(function (component) {
    var event = new ICAL.Event(component, { exceptions: [] });
    if (!event.isRecurrenceException() && event.isRecurring()) {
      series.push(event);
      return true;
    }
    if (!event.startDate) return true;
    var excluded = excludedEventSpan_(event, event, rules);
    if (!excluded) dateRulesByEvent.set(component, rules);
    if (event.isRecurrenceException()) {
      if (!overrides.has(event.uid)) overrides.set(event.uid, []);
      overrides.get(event.uid).push({ event: event, excluded: excluded });
    }
    return !excluded;
  });

  series.forEach(function (event) {
    var component = event.component;
    var start = component.getFirstProperty("dtstart");
    var moved = new Set();
    function exclude(time, property) {
      var date = component.addPropertyWithValue("exdate", time.clone());
      var zone = property.getParameter("tzid");
      if (zone && !time.isDate && time.zone.tzid != "UTC") date.setParameter("tzid", zone);
    }
    // A moved instance is decided by its actual time, even if its original slot is
    // beyond the last excluded day. Suppress that original slot if the move is hidden.
    (overrides.get(event.uid) || []).forEach(function (item) {
      var original = item.event.recurrenceId;
      var property = item.event.component.getFirstProperty("recurrence-id");
      moved.add(exclusionWallTime_(original, property));
      if (item.excluded) exclude(original, property);
    });

    // A title filter that only matched an override needs no expansion of the parent.
    var lastDay = rules.reduce(function (last, rule) {
      if (
        rule.title != null &&
        (event.summary == null || !ignoreTitleMatches_(rule.title, event.summary))
      )
        return last;
      return rule.to > last ? rule.to : last;
    }, "");
    if (!lastDay) return;

    // For RDATE-only series the iterator lists the additional dates, not DTSTART.
    if (
      !component.hasProperty("rrule") &&
      !moved.has(exclusionWallTime_(event.startDate, start)) &&
      excludedEventSpan_(event, event, rules)
    )
      exclude(event.startDate, start);

    var iterator = event.iterator();
    var duration = event.duration;
    var occurrence;
    for (var n = 0; (occurrence = iterator.next()); n++) {
      if (n % 100 == 0) checkSyncBudget_();
      var wall = exclusionWallTime_(occurrence, start);
      if (wall.slice(0, 10) > lastDay) break;
      if (moved.has(wall)) continue;
      var end = occurrence.clone();
      end.addDuration(duration);
      var finish = exclusionWallTime_(end, start);
      if (
        rules.some(function (rule) {
          return ignoreRuleMatches_(rule, event.summary, wall, finish);
        })
      )
        exclude(occurrence, start);
    }
  });
  return kept;
}
