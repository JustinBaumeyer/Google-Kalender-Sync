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
 * Converts an ICAL.Time into the wall-clock weekday (1 = Sunday ... 7 = Saturday)
 * and "HH:MM" time the event shows in the calendar. UTC times are converted to
 * the script timezone; times with a TZID or floating times are used as written.
 */
function getIgnoreWallClock_(time) {
  if (time.zone && time.zone.tzid == "UTC") {
    var parts = Utilities.formatDate(
      time.toJSDate(),
      targetCalendarTimeZone || rosterTimeZone || Session.getScriptTimeZone(),
      "u|HH:mm"
    ).split("|");
    return { weekday: (parseInt(parts[0], 10) % 7) + 1, time: parts[1] };
  }
  var pad = function (n) {
    return (n < 10 ? "0" : "") + n;
  };
  return { weekday: time.dayOfWeek(), time: pad(time.hour) + ":" + pad(time.minute) };
}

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

/**
 * Checks whether the provided event matches one of the rules in ignoreEvents.
 * A rule is either a title (string/RegExp) or an object
 * {title, weekday, start, end} where every given field has to match. For a
 * recurring series the first occurrence (DTSTART) is checked, and exceptions
 * of the series are matched by their own title/time.
 *
 * @param {ICAL.Component} event - The event to check
 * @return {boolean} Whether the event should be ignored
 */
function isIgnoredEvent_(event) {
  var rules = getIgnoreRules_();
  if (rules.length == 0 || !event.hasProperty("summary")) return false;

  var title = String(event.getFirstPropertyValue("summary") || "");
  var start = null,
    end = null;
  try {
    var icalEvent = new ICAL.Event(event);
    if (icalEvent.startDate) start = getIgnoreWallClock_(icalEvent.startDate);
    if (icalEvent.endDate) end = getIgnoreWallClock_(icalEvent.endDate);
  } catch (e) {
    // Without usable times only title-only rules can match.
  }

  return rules.some(function (rule) {
    if (rule == null) return false;
    if (typeof rule === "string" || rule instanceof RegExp) return ignoreTitleMatches_(rule, title);

    if (rule.title != null && !ignoreTitleMatches_(rule.title, title)) return false;
    if (rule.weekday != null) {
      var wd =
        typeof rule.weekday === "number"
          ? rule.weekday
          : IGNORE_WEEKDAYS[String(rule.weekday).trim().toLowerCase()];
      if (start == null || wd == null || start.weekday != wd) return false;
    }
    if (rule.start != null && (start == null || start.time != normalizeIgnoreTime_(rule.start)))
      return false;
    if (rule.end != null && (end == null || end.time != normalizeIgnoreTime_(rule.end)))
      return false;
    // An empty object would ignore everything, so require at least one criterion.
    return rule.title != null || rule.weekday != null || rule.start != null || rule.end != null;
  });
}

function hasExcludedDateRanges_() {
  return typeof excludedDateRanges !== "undefined" && excludedDateRanges.length > 0;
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

/** DTEND is exclusive, including on all-day events. A point event still has a start day. */
function overlapsExcludedDates_(start, end) {
  var day = start.slice(0, 10);
  return excludedDateRanges.some(function (range) {
    return day <= range.to && (day >= range.from || end > range.from + "T00:00:00");
  });
}

/** Also check the combined span before merging across a gap. */
function excludedEventSpan_(first, last) {
  return overlapsExcludedDates_(
    exclusionWallTime_(first.startDate, first.component.getFirstProperty("dtstart")),
    exclusionWallTime_(
      last.endDate,
      last.component.getFirstProperty("dtend") || last.component.getFirstProperty("dtstart")
    )
  );
}

/**
 * Filter before consolidation and indexing. Materialize only the exclusions of a series,
 * so preview, Calendar writes and recovery of deleted instances share the same EXDATEs.
 */
function excludeDateRanges_(components) {
  var lastDay = excludedDateRanges.reduce(function (last, range) {
    return range.to > last ? range.to : last;
  }, "");
  var overrides = new Map();
  var series = [];
  var kept = components.filter(function (component) {
    var event = new ICAL.Event(component, { exceptions: [] });
    if (!event.isRecurrenceException() && event.isRecurring()) {
      series.push(event);
      return true;
    }
    if (!event.startDate) return true;
    var excluded = excludedEventSpan_(event, event);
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

    // For RDATE-only series the iterator lists the additional dates, not DTSTART.
    if (
      !component.hasProperty("rrule") &&
      !moved.has(exclusionWallTime_(event.startDate, start)) &&
      excludedEventSpan_(event, event)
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
      if (overlapsExcludedDates_(wall, exclusionWallTime_(end, start))) exclude(occurrence, start);
    }
  });
  return kept;
}
