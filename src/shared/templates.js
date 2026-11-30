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

/** Text between values that only separates them: punctuation and spaces, no words. */
var templateSeparatorPattern = /^[\s·•|/\\,;+\-–—]+$/;

function templateNames_(text) {
  var found = [];
  text.replace(templateTokenPattern, function (token, name) {
    found.push(name);
    return token;
  });
  return found;
}

/**
 * One line with its values filled in. An empty placeholder or bracketed part leaves a
 * gap, and separators next to a gap go with it: "{a} · {b}" without a value for b
 * reads "A", and "{a} · {b} · {c}" without b reads "A · C". Separators between two
 * values, and any text with words, stay as written.
 */
function renderTemplateLine_(line, value) {
  var items = [];
  // Separators at the edges of written text are their own items, so "Kopf · {team}"
  // loses the " · " when the team is empty.
  var literal = function (text) {
    var parts = /^(\s*[·•|/\\,;+\-–—][\s·•|/\\,;+\-–—]*|\s*)([\s\S]*?)([\s·•|/\\,;+\-–—]*)$/.exec(
      text
    );
    [parts[1], parts[2], parts[3]].forEach(function (part) {
      if (part) items.push({ text: part, literal: true });
    });
  };
  // A bracketed part that stays joins the line's own items, so its separators are
  // weighed against the whole line: "{code}[ · {team} / {ablösung}]" without a team
  // reads "IT · Bea", not "ITBea".
  var tokens = function (text, brackets) {
    var pattern = brackets ? /\[([^[\]]*)\]|\{([^{}\s]*)\}/g : /()\{([^{}\s]*)\}/g,
      last = 0,
      match;
    while ((match = pattern.exec(text))) {
      if (match.index > last) literal(text.slice(last, match.index));
      if (match[2] !== undefined) {
        var filled = value(match[2]);
        items.push({ text: filled, gap: !filled.trim() });
      } else if (!templateNames_(match[1]).length) {
        items.push({ text: match[0], literal: true }); // Brackets without placeholders are text.
      } else if (
        templateNames_(match[1]).some(function (name) {
          return value(name).trim();
        })
      ) {
        tokens(match[1], false);
      } else {
        items.push({ text: "", gap: true });
      }
      last = pattern.lastIndex;
    }
    if (last < text.length) literal(text.slice(last));
  };
  tokens(line, true);
  var separator = function (item) {
    return item.literal && templateSeparatorPattern.test(item.text);
  };
  var out = [];
  for (var i = 0; i < items.length;) {
    if (!items[i].gap && !separator(items[i])) {
      out.push(items[i++].text);
      continue;
    }
    // A run of separators and gaps: unchanged without a gap, otherwise one separator
    // between two values and nothing at either end of the line.
    var j = i,
      gap = false,
      first = null;
    for (; j < items.length && (items[j].gap || separator(items[j])); j++) {
      if (items[j].gap) gap = true;
      else if (first === null) first = items[j].text;
    }
    if (!gap)
      out.push(
        items
          .slice(i, j)
          .map(function (item) {
            return item.text;
          })
          .join("")
      );
    else if (i > 0 && j < items.length && first !== null) out.push(first);
    i = j;
  }
  return out.join("");
}

/** A written line that only divides: "-----", "=====", "· · ·" or an empty line. */
var templateDividerPattern = /^[\s\-–—_=*~·•|#+.]*$/;

/**
 * The lines with their values filled in. A line that its empty placeholders leave
 * blank goes, and so do dividers next to it: at the start or end of the text, and all
 * but one of those between two remaining parts. Dividers between parts that both
 * stay are kept as written.
 */
function renderTemplate_(template, values) {
  var value = function (name) {
    var text = values[name];
    return text == null ? "" : String(text);
  };
  var items = String(template)
    .split("\n")
    .map(function (line) {
      var dynamic = templateNames_(line).length > 0,
        text = renderTemplateLine_(line, value).replace(/\s+$/, "");
      if (dynamic && !text.trim()) return { gap: true };
      return { text: text, divider: !dynamic && templateDividerPattern.test(text) };
    });
  var lines = [];
  for (var i = 0; i < items.length;) {
    if (!items[i].gap && !items[i].divider) {
      lines.push(items[i++].text);
      continue;
    }
    var j = i;
    while (j < items.length && (items[j].gap || items[j].divider)) j++;
    var run = items.slice(i, j),
      first = run.findIndex(function (item) {
        return item.gap;
      });
    if (first == -1) {
      run.forEach(function (item) {
        lines.push(item.text);
      });
    } else if (i > 0 && j < items.length) {
      // Keep the dividers written before the first gap, or else those after the last.
      var last = run.length - 1;
      while (!run[last].gap) last--;
      (first > 0 ? run.slice(0, first) : run.slice(last + 1)).forEach(function (item) {
        lines.push(item.text);
      });
    }
    i = j;
  }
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
