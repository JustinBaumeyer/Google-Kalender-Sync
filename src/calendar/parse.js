/**
 * Parses all sources using ical.js.
 * Registers all found timezones with TimezoneService.
 * Creates an Array with all events and adds the event-ids to the provided Array.
 *
 * @param {Array.string} responses - Array with all ical sources
 * @return {Array.ICALComponent} Array with all events found
 */
function parseResponses_(responses) {
  var result = [];
  for (var itm of responses) {
    var resp = itm[0];
    var colorId = itm[1];
    var jcalData = ICAL.parse(resp);
    var component = new ICAL.Component(jcalData);

    ICAL.helpers.updateTimezones(component);
    var vtimezones = component.getAllSubcomponents("vtimezone");
    for (var tz of vtimezones) {
      ICAL.TimezoneService.register(tz);
    }

    var allEvents = component.getAllSubcomponents("vevent");
    if (colorId != undefined)
      allEvents.forEach(function (event) {
        event.addPropertyWithValue("color", colorId);
      });

    var calName =
      component.getFirstPropertyValue("x-wr-calname") || component.getFirstPropertyValue("name");
    if (calName != null)
      allEvents.forEach(function (event) {
        event.addPropertyWithValue("parentCal", calName);
      });

    // Keep source identity outside the iCal data and its change digest. Scope rules
    // and recurrence exceptions before combining feeds that share a destination.
    result = prepareSourceEvents_(allEvents, itm[2]).concat(result);
  }

  result.forEach(function (event) {
    if (event.hasProperty("recurrence-id")) {
      let recID = new ICAL.Time.fromString(
        event.getFirstPropertyValue("recurrence-id").toString(),
        event.getFirstProperty("recurrence-id")
      );
      if (event.getFirstProperty("recurrence-id").getParameter("tzid")) {
        let tz = event.getFirstProperty("recurrence-id").getParameter("tzid").toString();
        if (tz in tzidreplace) {
          tz = tzidreplace[tz];
        }
        let recUTCOffset = getUTCOffsetMillis_(tz) / -1000;
        recID = recID.adjust(0, 0, 0, recUTCOffset).toString() + "Z";
        event.updatePropertyWithValue("recurrence-id", recID);
      }
      icsEventsIds.push(event.getFirstPropertyValue("uid").toString() + "_" + recID);
    } else {
      icsEventsIds.push(event.getFirstPropertyValue("uid").toString());
    }
  });

  return result;
}

function prepareSourceEvents_(result, sourceIndex) {
  if (onlyFutureEvents) {
    result = result.filter(function (event) {
      try {
        if (
          event.hasProperty("recurrence-id") ||
          event.hasProperty("rrule") ||
          event.hasProperty("rdate") ||
          event.hasProperty("exdate")
        ) {
          //Keep recurrences to properly filter them later on
          return true;
        }
        var eventEnde;
        eventEnde = new ICAL.Time.fromString(
          event.getFirstPropertyValue("dtend").toString(),
          event.getFirstProperty("dtend")
        );
        return eventEnde.compare(startUpdateTime) >= 0;
      } catch (e) {
        return true;
      }
    });
  }

  result.forEach(function (event) {
    if (!event.hasProperty("uid")) {
      event.updatePropertyWithValue(
        "uid",
        Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, event.toString()).toString()
      );
    }
  });

  var rules = getIgnoreRules_().filter(function (rule) {
    return rule.sourceIndex == null || rule.sourceIndex === sourceIndex;
  });
  var legacy = rules.filter(function (rule) {
    return !rule.from && rule.sourceIndex == null;
  });
  var scoped = rules.filter(function (rule) {
    return !rule.from && rule.sourceIndex != null;
  });
  if (legacy.length || scoped.length) {
    result = result.filter(function (event) {
      // Only the original global title/time rules override past-event retention.
      if (legacy.length && event.hasProperty("summary") && isIgnoredEvent_(event, legacy)) {
        ignoredEventIds.add(String(event.getFirstPropertyValue("uid")));
        return false;
      }
      return !scoped.length || !isIgnoredEvent_(event, scoped);
    });
  }
  var dated = rules.filter(function (rule) {
    return !!rule.from;
  });
  return dated.length ? excludeDateRanges_(result, dated) : result;
}
