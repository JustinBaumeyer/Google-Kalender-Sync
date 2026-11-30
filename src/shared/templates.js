/**
 * Title and description templates for duty events. Shared by the server, which renders
 * the events, and the settings page, which checks and previews a template as it is typed.
 *
 * {name} inserts a value. A part in square brackets is left out when every placeholder
 * in it is empty, so "[Team: {team}]" disappears without a team. A line that becomes
 * empty through its placeholders is left out as well; lines written empty stay.
 */
var templatePlaceholders = [
  ["code", "Dienstkürzel", "IT"],
  ["arbeitsplatz", "Arbeitsplatz, bei Teamdaten der Name aus der Legende", "ITW"],
  ["rolle", "Rolle im eigenen Dienstplan", "Notfallsanitäter"],
  ["name", "Name des Dienstes laut Legende", "ITW (Tagdienst)"],
  ["typ", "Dienstart", "Tagdienst"],
  ["beginn", "Beginn (Uhrzeit)", "08:00"],
  ["ende", "Ende (Uhrzeit)", "20:00"],
  ["dauer", "Dauer", "12h00"],
  ["person", "Name der Person bei „Dienstplan einer anderen Person“", "Alex Meyer"],
  ["bemerkung", "Bemerkung zum Dienst", "Einweisung neuer Kollege"],
  ["team", "Teampartner", "Bea Müller"],
  ["ablösung", "Wer dich ablöst", "Chris Weber"],
  ["übernahme", "Wen du ablöst", "Dana Schulz"],
  ["anschluss", "Zusammengefasste Folgedienste", "IN | ITW"],
  ["hinweis", "Hinweise der App, etwa zu vorläufigen Diensten", ""]
];

/**
 * Crew lines are not in the default description: team partners, relief and whom one
 * relieves are only worked out when a template uses them, because that needs the team
 * view. These are the lines the editor and the migration of the former switches add.
 */
var templateCrewLines = {
  team: "[Team: {team}]",
  ablösung: "[Ablösung: {ablösung}]",
  übernahme: "[Übernahme von: {übernahme}]"
};

/** The description with the given crew lines, where the former switches put them. */
function descriptionTemplateWith_(crew) {
  return ["{name}", "{typ}[ · {dauer}]", "{bemerkung}"]
    .concat(
      crew.map(function (name) {
        return templateCrewLines[name];
      })
    )
    .concat(["[Anschluss: {anschluss}]", "{hinweis}"])
    .join("\n");
}

var templateDefaults = {
  rosterTitleTemplate: "{code}[ | {arbeitsplatz}][ ({rolle})]",
  colleagueTitleTemplate: "{person} · {code}",
  descriptionTemplate: descriptionTemplateWith_([])
};

var templateTokenPattern = /\{([^{}\s]*)\}/g;

/** Placeholders that existed once. Saved templates lose them, see withoutRetiredPlaceholders_. */
var retiredTemplatePlaceholders = ["tagesbemerkung"];

/**
 * A saved template without retired placeholders: a bracketed part or a line that held
 * one goes with it, so the template stays valid and reads as before minus that value.
 */
function withoutRetiredPlaceholders_(template) {
  var text = String(template);
  retiredTemplatePlaceholders.forEach(function (name) {
    var token = "{" + name + "}";
    if (text.indexOf(token) == -1) return;
    text = text
      .split("\n")
      .map(function (line) {
        if (line.indexOf(token) == -1) return line;
        var rest = line
          .replace(/\[[^[\]]*\]/g, function (part) {
            return part.indexOf(token) == -1 ? part : "";
          })
          .split(token)
          .join("");
        return rest.trim() ? rest : null;
      })
      .filter(function (line) {
        return line !== null;
      })
      .join("\n");
  });
  return text;
}

/** The placeholder names a template uses that do not exist, each once. */
function unknownTemplatePlaceholders_(template) {
  var known = new Set(
    templatePlaceholders.map(function (row) {
      return row[0];
    })
  );
  var unknown = [];
  String(template).replace(templateTokenPattern, function (token, name) {
    if (!known.has(name) && unknown.indexOf(name) == -1) unknown.push(name);
    return token;
  });
  return unknown;
}

function renderTemplate_(template, values) {
  var value = function (name) {
    var text = values[name];
    return text == null ? "" : String(text);
  };
  var names = function (text) {
    var found = [];
    text.replace(templateTokenPattern, function (token, name) {
      found.push(name);
      return token;
    });
    return found;
  };
  var lines = [];
  String(template)
    .split("\n")
    .forEach(function (line) {
      var dynamic = names(line).length > 0;
      var text = line
        .replace(/\[([^[\]]*)\]/g, function (part, inner) {
          var inside = names(inner);
          if (!inside.length) return part; // Brackets without placeholders are text.
          return inside.some(function (name) {
            return value(name).trim();
          })
            ? inner
            : "";
        })
        .replace(templateTokenPattern, function (token, name) {
          return value(name);
        });
      if (dynamic && !text.trim()) return;
      lines.push(text.replace(/\s+$/, ""));
    });
  return lines.join("\n");
}

/** A title is one line, whatever the values contain. */
function renderTitleTemplate_(template, values) {
  return renderTemplate_(String(template).replace(/\n/g, " "), values)
    .replace(/\s*\n\s*/g, " ")
    .trim();
}

/** Example values, for the preview on the settings page. */
function templateExampleValues_() {
  var values = {};
  templatePlaceholders.forEach(function (row) {
    values[row[0]] = row[2];
  });
  return values;
}
