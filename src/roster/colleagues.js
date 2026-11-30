/** Source rows use [source, calendar name, color, calendar ID, optional person name]. */
function teamRosterEmployeeId_(source) {
  var match = /^TEAM_ROSTER:([1-9][0-9]*)$/.exec(String(source));
  return match ? match[1] : null;
}

/** Colleague views always use the normal four-month window, never the caller's contract. */
function currentTeamRosters_(request) {
  if (!hasRosterCredentials_(rosterUserId, rosterUserToken))
    throw new Error("Bitte zuerst deinen eigenen Dienstplan-Zugang hinterlegen.");
  request =
    request || teamRosterRequest_(JSON.parse(generateRosterPayload_(undefined, true)), false);
  return loadTeamRosters_(request.monthParams, request.from, request.to, true);
}

function teamRosterPeople_(rosters) {
  var people = new Map();
  rosters.forEach(function (roster) {
    roster.data.forEach(function (row) {
      var person = row && row.item1;
      if (!person || !/^[1-9][0-9]*$/.test(String(person.id)) || typeof person.name != "string")
        throw new Error("Die Personendaten der Teamübersicht sind unvollständig.");
      var name = formatName_(person.name);
      if (name) people.set(String(person.id), { id: String(person.id), name: name });
    });
  });
  return Array.from(people.values()).sort(function (a, b) {
    return a.name.localeCompare(b.name, "de");
  });
}

/** Combine team dates with scheduled legend times; personal notes/requests stay excluded. */
function getColleagueRosterICal_(employeeId, skipTokenRefresh) {
  if (!skipTokenRefresh && !teamRosterTokenReady) {
    refreshRosterToken_();
    teamRosterTokenReady = true;
  }
  var request = teamRosterRequest_(JSON.parse(generateRosterPayload_(undefined, true)), addRelief);
  var rosters = currentTeamRosters_(request);
  var teamIndex = addTeamPartner || addRelief ? buildTeamDutyIndex_(rosters) : {};
  var people = teamRosterPeople_(rosters);
  var person = people.find(function (item) {
    return item.id == employeeId;
  });
  if (!person)
    throw new Error(
      "Die ausgewählte Person ist in deiner Teamübersicht nicht mehr sichtbar. Bestehende Kalendertermine bleiben erhalten."
    );
  var personTitle =
    person.name +
    (people.filter(function (item) {
      return item.name == person.name;
    }).length > 1
      ? " (" + person.id + ")"
      : "");
  var events = new Map();
  forEachTeamDuty_(rosters, employeeId, request, function (duty) {
    var uid = "team-roster-" + employeeId + "-" + duty.date + "-" + encodeURIComponent(duty.code);
    var crew = teamDescriptionLines_(
      teamIndex,
      employeeId,
      teamDayKey_(duty.instant),
      duty.code,
      duty.entry,
      duty.span
    );
    var content;
    if (duty.span) {
      content = shiftBlockToICal_({
        uid: uid,
        shortName: duty.code,
        summary: personTitle + " · " + duty.code,
        longName: duty.entry.longName || duty.code,
        shiftType: duty.type,
        start: duty.span.start,
        end: duty.span.end,
        extraLines: [
          "Planzeiten aus der Legende der Teamübersicht. Individuelle Abweichungen sind darin nicht enthalten."
        ].concat(crew),
        transparent: true,
        keepSeparate: true
      });
    } else {
      content = allDayTeamDuty_(uid, duty, personTitle + " · " + duty.code, crew);
    }
    events.set(uid, content);
  });
  return (
    "BEGIN:VCALENDAR\nVERSION:2.0\nPRODID:-//DienstplanSync/Team//DE\n" +
    Array.from(events.values()).join("") +
    "END:VCALENDAR"
  );
}

/**
 * Calls visit once per recognisable duty of one person in the team views, inside the
 * request's days. Each duty carries its date, code, legend entry, type and plan times.
 */
function forEachTeamDuty_(rosters, employeeId, request, visit) {
  rosters.forEach(function (roster) {
    checkSyncBudget_();
    var legend = teamDutyLegend_(roster);
    roster.data
      .filter(function (row) {
        return String(row.item1.id) == employeeId;
      })
      .forEach(function (row) {
        if (!row.item2 || !Array.isArray(row.item2.data))
          throw new Error("Die Dienste der ausgewählten Person sind unvollständig.");
        row.item2.data.forEach(function (day) {
          checkSyncBudget_();
          if (!day || typeof day != "object")
            throw new Error("Ein Eintrag der Teamübersicht ist unvollständig.");
          var instant = new Date(day.day && day.day.date);
          if (
            !day.day ||
            !day.day.date ||
            isNaN(instant.getTime()) ||
            (day.shortName != null && typeof day.shortName != "string")
          )
            throw new Error("Ein Eintrag der Teamübersicht ist unvollständig.");
          var date = Utilities.formatDate(instant, rosterTimeZone, "yyyy-MM-dd");
          if (date < request.firstDay || date > request.lastDay) return;
          teamDutyCodes_(day).forEach(function (code) {
            var entry = legend.get(code);
            if (rosterIgnoreList.indexOf(code) != -1) return;
            if (!isTeamDutyDefinition_(entry)) return;
            visit({
              date: date,
              instant: instant,
              code: code,
              entry: entry,
              type: String(entry.shiftTypeName || ""),
              span: legendDutySpan_(entry, date)
            });
          });
        });
      });
  });
}

/** A duty without clear plan times is shown for the whole day and never blocks it. */
function allDayTeamDuty_(uid, duty, summary, extraLines) {
  var start = new Date(duty.date + "T00:00:00Z");
  return generateAllDayICalEntry_(
    uid,
    start,
    new Date(start.getTime() + 86400000),
    summary,
    [
      duty.entry.longName || duty.code,
      duty.type,
      duty.entry.isFlexiTime === true
        ? "Flexible Dienstzeit laut Legende; ganztägig dargestellt."
        : "Keine eindeutigen vollständigen Planzeiten in der Legende; ganztägig dargestellt."
    ]
      .concat(extraLines)
      .join("\n"),
    { transparent: true, keepSeparate: true }
  );
}

/**
 * Months of the own roster window that the roster server does not show yet: from the
 * current month on, every month without a single own duty. The team view already
 * holds their planning, so the own calendar can show it until the month is published.
 */
function unpublishedRosterMonths_(ownMonths, requestedMonths) {
  var zone = rosterZone_(),
    published = new Set(),
    current = Utilities.formatDate(new Date(), zone, "yyyy-MM");
  ownMonths.forEach(function (month) {
    (month.rosterDetails || []).forEach(function (shift) {
      var details = shift && shift.data && shift.data.rosterDetails;
      ((details && details.entries) || []).forEach(function (entry) {
        var start = new Date(entry.from);
        if (rosterIgnoreList.indexOf(entry.shortName) == -1 && !isNaN(start.getTime()))
          published.add(Utilities.formatDate(start, zone, "yyyy-MM"));
      });
    });
  });
  return requestedMonths
    .map(function (month) {
      // The month's first instant plus a day lies inside it in every time zone.
      return Utilities.formatDate(new Date(Date.parse(month.begin) + 86400000), zone, "yyyy-MM");
    })
    .filter(function (month) {
      return month >= current && !published.has(month);
    });
}

/**
 * The own duties of unpublished months, taken from the team view. They are marked as
 * provisional, and once a month is published the real roster replaces them: a duty
 * with the same code and times keeps its calendar event, any other is removed.
 */
function tentativeRosterDuties_(rosters, request, months, teamIndex) {
  var result = { blocks: [], allDay: [] };
  forEachTeamDuty_(rosters, String(rosterUserId), request, function (duty) {
    if (months.indexOf(duty.date.slice(0, 7)) == -1) return;
    var summary =
      "Vorläufig: " + duty.code + (duty.entry.longName ? " | " + duty.entry.longName : "");
    var lines = [
      "Vorläufig aus der Teamübersicht: Der Dienstplan für diesen Monat ist noch nicht veröffentlicht. Planzeiten laut Legende; bis zur Veröffentlichung kann sich noch etwas ändern."
    ].concat(
      teamDescriptionLines_(
        teamIndex,
        rosterUserId,
        teamDayKey_(duty.instant),
        duty.code,
        duty.entry,
        duty.span
      )
    );
    if (!duty.span) {
      result.allDay.push(
        allDayTeamDuty_(
          "tentative-" + duty.date + "-" + encodeURIComponent(duty.code),
          duty,
          summary,
          lines
        )
      );
      return;
    }
    result.blocks.push({
      shortName: duty.code,
      summary: summary,
      longName: duty.entry.longName,
      shiftType: duty.type,
      extraLines: lines,
      start: duty.span.start,
      end: duty.span.end,
      transparent: oncallAsFree && duty.type == "Rufbereitschaft",
      tentative: true
    });
  });
  return result;
}
