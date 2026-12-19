// Program defaults can evolve without replacing any user's saved preferences.
var preferenceDefaults = {
  sourceCalendars: [["ROSTER", "Dienstplan", 5]],
  howFrequent: 15,
  onlyFutureEvents: false,
  addEventsToCalendar: true,
  modifyExistingEvents: true,
  removeEventsFromCalendar: true,
  removePastEventsFromCalendar: false,
  addCalToTitle: false,
  defaultAllDayReminder: -1,
  showSkipMessage: false,
  overrideVisibility: "",
  errorNotificationEmail: true,
  consolidateEvents: true,
  consolidateMaxGapMinutes: 0,
  ignoreEvents: [],
  // No longer read: the roster is used when it is among the sources. Kept so settings
  // saved with it stay valid; see upgradeSavedPreferences_.
  addRosterToCal: true,
  addRosterSinceStart: false,
  rosterTimeZone: "Europe/Berlin",
  addRosterRequests: true,
  addAbsences: true,
  oncallAsFree: true,
  addTeamPartner: false,
  rosterPlanningGroups: [],
  addRelief: false,
  addTentativeRoster: false,
  rosterTitleTemplate: templateDefaults.rosterTitleTemplate,
  colleagueTitleTemplate: templateDefaults.colleagueTitleTemplate,
  descriptionTemplate: templateDefaults.descriptionTemplate,
  addYearSummary: false,
  summaryYear: "2024",
  rosterUrl: "https://dienstplan.drk-aachen.de:6100/api/",
  rosterIgnoreList: ["-", "UL"]
};

function encodePreferences_(settings) {
  return JSON.stringify(settings, function (key, value) {
    return value instanceof RegExp ? { $regex: value.source, $flags: value.flags } : value;
  });
}

function decodePreferences_(text) {
  return JSON.parse(text, function (key, value) {
    return value &&
      typeof value == "object" &&
      Object.keys(value).length == 2 &&
      typeof value.$regex == "string" &&
      typeof value.$flags == "string"
      ? new RegExp(value.$regex, value.$flags)
      : value;
  });
}

/**
 * Settings saved by an earlier version, made valid for this one before they are checked:
 * templates lose placeholders that no longer exist. Used for stored and imported settings.
 */
function upgradeSavedPreferences_(settings) {
  ["rosterTitleTemplate", "colleagueTitleTemplate", "descriptionTemplate"].forEach(function (name) {
    if (typeof settings[name] == "string")
      settings[name] = withoutRetiredPlaceholders_(settings[name]);
  });
  // Early v38 builds stored ranges separately. They were global, one rule per range.
  if (Array.isArray(settings.excludedDateRanges)) {
    settings.ignoreEvents = (settings.ignoreEvents || []).concat(settings.excludedDateRanges);
    delete settings.excludedDateRanges;
  }
  // Until version 36 a switch could turn the own roster off while it stayed in the
  // source list. Now the list alone decides, so a switched-off roster leaves it.
  if (settings.addRosterToCal === false) {
    settings.sourceCalendars = (
      settings.sourceCalendars || preferenceDefaults.sourceCalendars
    ).filter(function (row) {
      return !Array.isArray(row) || row[0] != "ROSTER";
    });
    delete settings.addRosterToCal;
  }
  return settings;
}

function readUserPreferences_(properties) {
  var saved = properties ? properties.preferences : userPrp.getProperty("preferences");
  var overrides = upgradeSavedPreferences_(saved ? decodePreferences_(saved) : {});
  validatePreferences_(overrides);
  // Error emails are on by default since version 27. Settings saved before then stored
  // "off" only because it was preset, so it counts once the person saves it again.
  var choice = properties ? properties.errorEmailChoice : userPrp.getProperty("errorEmailChoice");
  if (overrides.errorNotificationEmail === false && !choice)
    delete overrides.errorNotificationEmail;
  // Until version 33, switches chose team partners and relief. Their lines now come
  // from the description template, so settings from before keep what they showed.
  if (overrides.descriptionTemplate === undefined)
    overrides.descriptionTemplate = descriptionTemplateWith_(
      [overrides.addTeamPartner && "team", overrides.addRelief && "ablösung"].filter(Boolean)
    );
  return Object.assign(decodePreferences_(encodePreferences_(preferenceDefaults)), overrides);
}

function loadUserPreferences_() {
  var properties = userPrp.getProperties();
  var settings = readUserPreferences_(properties);
  Object.keys(settings).forEach(function (name) {
    globalThis[name] = settings[name];
  });
  rosterUserToken = properties.rosterUserToken;
  rosterUserId = properties.rosterUserId;
  syncOwnerId = currentUserEmail_();
  return settings;
}

/** Run from the owner's editor once to copy the existing personal installation. */
function migrateLegacySettings_() {
  requireAppOwner_();
  if (userPrp.getProperty("preferences"))
    throw new Error(
      "Vorhandene Einstellungen werden nicht überschrieben; die Migration ist bereits erfolgt"
    );
  var settings = {};
  Object.keys(preferenceDefaults).forEach(function (name) {
    settings[name] = globalThis[name] === undefined ? preferenceDefaults[name] : globalThis[name];
  });
  // An installation from before the templates chose crew lines with switches.
  if (globalThis.descriptionTemplate === undefined)
    settings.descriptionTemplate = descriptionTemplateWith_(
      [settings.addTeamPartner && "team", settings.addRelief && "ablösung"].filter(Boolean)
    );
  // Preserve the pre-v4 consolidation setting as well.
  if (typeof consolidateShifts !== "undefined" && typeof consolidateEvents === "undefined")
    settings.consolidateEvents = !!consolidateShifts;
  var values = { preferences: validatePreferences_(settings) };
  values.adoptLegacyEvents = "true";
  ["rosterUserToken", "rosterUserId"].forEach(function (name) {
    if (!userPrp.getProperty(name) && scriptPrp.getProperty(name))
      values[name] = scriptPrp.getProperty(name);
  });
  userPrp.setProperties(values, false);
  log_("Your settings and credentials were copied to your User Properties");
}
