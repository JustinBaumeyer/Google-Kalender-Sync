/**
 * Title and description templates for duty events. Shared by the server, which renders
 * the events, and the settings page, which checks and previews a template as it is typed.
 *
 * What a template can hold:
 *   {name}            a value
 *   {name|Ersatz}     the value, or the text after the bar when it is empty
 *   {name:format}     a value in another form: {team:einzeln}, {team:anzahl}, {datum:kurz}
 *   [ … ]             an optional part: left out while every placeholder in it is empty
 *   \[ \{ \*          the character itself
 * Descriptions additionally understand a little Markdown, which becomes the formatting
 * Google Calendar shows: **fett**, *kursiv*, "- " and "1. " lists, "# " headings and
 * [Text](https://…) links. A description without any of it stays plain text.
 *
 * Empty values take what only belonged to them along: separators such as " · " beside
 * them, the line they leave blank, and divider lines beside such a line.
 */
var templatePlaceholders = [
  { name: "code", group: "Dienst", text: "Dienstkürzel", example: "IT" },
  {
    name: "arbeitsplatz",
    group: "Dienst",
    text: "Arbeitsplatz; bei Teamdaten der Name aus der Legende",
    example: "ITW"
  },
  {
    name: "rolle",
    group: "Dienst",
    text: "Deine Rolle (nur im eigenen Dienstplan)",
    example: "Notfallsanitäter"
  },
  {
    name: "name",
    group: "Dienst",
    text: "Name des Dienstes laut Legende",
    example: "ITW (Tagdienst)"
  },
  { name: "typ", group: "Dienst", text: "Dienstart", example: "Tagdienst" },
  {
    name: "person",
    group: "Dienst",
    text: "Name der Person bei „Dienstplan einer anderen Person“",
    example: ""
  },
  {
    name: "datum",
    group: "Zeit",
    text: "Datum des Dienstbeginns; {datum:kurz} ohne Jahr",
    example: "20.11.2026",
    formats: { kurz: "20.11." }
  },
  {
    name: "wochentag",
    group: "Zeit",
    text: "Wochentag des Dienstbeginns; {wochentag:kurz} abgekürzt",
    example: "Freitag",
    formats: { kurz: "Fr" }
  },
  { name: "beginn", group: "Zeit", text: "Beginn (Uhrzeit)", example: "08:00" },
  { name: "ende", group: "Zeit", text: "Ende (Uhrzeit)", example: "20:00" },
  { name: "dauer", group: "Zeit", text: "Dauer", example: "12h00" },
  {
    name: "team",
    group: "Team",
    text: "Teampartner",
    example: ["Bea Müller", "Emre Kaya"],
    list: true
  },
  {
    name: "ablösung",
    group: "Team",
    text: "Wer dich ablöst",
    example: ["Chris Weber"],
    list: true
  },
  { name: "übernahme", group: "Team", text: "Wen du ablöst", example: ["Dana Schulz"], list: true },
  {
    name: "bemerkung",
    group: "Notizen",
    text: "Bemerkung zum Dienst (nur im eigenen Dienstplan)",
    example: ["Einweisung neuer Kollege"],
    list: true,
    lines: true
  },
  {
    name: "anschluss",
    group: "Notizen",
    text: "Folgedienste, die mit diesem Termin zusammengefasst sind",
    example: [],
    list: true
  },
  {
    name: "hinweis",
    group: "Notizen",
    text: "Hinweise der App, etwa bei vorläufigen Diensten",
    example: [],
    list: true,
    lines: true
  }
];

/** Forms every list placeholder has: one line per entry, or the number of entries. */
var templateListFormats = ["einzeln", "anzahl"];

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
        var separators = "[\\s·•|/\\\\,;+\\-–—]*";
        var rest = line
          .replace(/\[[^[\]]*\]/g, function (part) {
            return part.indexOf(token) == -1 ? part : "";
          })
          // Separators beside it go too: all at either end of the line, else one side.
          .replace(
            new RegExp("(^|" + separators + ")\\{" + name + "\\}(" + separators + ")", "g"),
            function (found, before, after, offset, whole) {
              var atStart = offset == 0,
                atEnd = offset + found.length == whole.length;
              return atStart || atEnd ? "" : before || after;
            }
          );
        return rest.trim() ? rest : null;
      })
      .filter(function (line) {
        return line !== null;
      })
      .join("\n");
  });
  return text;
}

// ---------- Names ----------

/** Names compare without case and with ae/oe/ue/ss for umlauts: {Abloesung} is {ablösung}. */
function templateFold_(name) {
  return String(name)
    .toLowerCase()
    .replace(/ä/g, "ae")
    .replace(/ö/g, "oe")
    .replace(/ü/g, "ue")
    .replace(/ß/g, "ss");
}

var templatePlaceholderIndex = null;

/** The placeholder a written name means, or null. */
function templatePlaceholder_(name) {
  if (!templatePlaceholderIndex) {
    templatePlaceholderIndex = new Map();
    templatePlaceholders.forEach(function (entry) {
      templatePlaceholderIndex.set(templateFold_(entry.name), entry);
    });
  }
  return templatePlaceholderIndex.get(templateFold_(name)) || null;
}

function templateFormats_(entry) {
  return Object.keys(entry.formats || {}).concat(entry.list ? templateListFormats : []);
}

/** How many single-character edits turn one word into the other. */
function templateEditDistance_(from, to) {
  var row = [];
  for (var j = 0; j <= to.length; j++) row.push(j);
  for (var i = 1; i <= from.length; i++) {
    var diagonal = row[0];
    row[0] = i;
    for (var k = 1; k <= to.length; k++) {
      var above = row[k];
      row[k] = Math.min(
        above + 1,
        row[k - 1] + 1,
        diagonal + (from.charAt(i - 1) == to.charAt(k - 1) ? 0 : 1)
      );
      diagonal = above;
    }
  }
  return row[to.length];
}

/** The known name closest to a mistyped one, or null when nothing is close. */
function templateSuggestion_(name) {
  var typed = templateFold_(name),
    best = null,
    limit = Math.min(3, Math.floor(typed.length / 2));
  templatePlaceholders.forEach(function (entry) {
    var known = templateFold_(entry.name);
    // The beginning of a name counts as close: {ab} suggests {ablösung}.
    var distance =
      typed.length >= 2 && known.indexOf(typed) == 0 ? 1 : templateEditDistance_(typed, known);
    if (distance <= limit && (!best || distance < best.distance))
      best = { name: entry.name, distance: distance };
  });
  return best ? best.name : null;
}

// ---------- Reading a template ----------

var templateValuePattern = /^\{([^{}|:\s]*)(?::([^{}|\s]*))?(?:\|([^{}]*))?\}/;
var templateLinkPattern = /^\(((?:https?:\/\/|mailto:|tel:)[^\s()]*)\)/;
var templateSeparatorClass = "\\s·•|/\\\\,;+\\-–—";
/** Text between values that only separates them: punctuation and spaces, no words. */
var templateSeparatorPattern = new RegExp("^[" + templateSeparatorClass + "]+$");
var templateEdgePattern = new RegExp(
  "^(\\s*[" +
    templateSeparatorClass.slice(2) +
    "][" +
    templateSeparatorClass +
    "]*|\\s*)([\\s\\S]*?)([" +
    templateSeparatorClass +
    "]*)$"
);
/** A written line that only divides: "-----", "=====", "· · ·" or an empty line. */
var templateDividerPattern = /^[\s\-–—_=*~·•|#+.]*$/;

/**
 * The parts of one line: text, values, optional parts and, with markdown, links.
 * Brackets nest. An opening bracket that is never closed is text.
 */
function parseTemplateParts_(line, markdown) {
  var position = 0;
  function sequence(inBracket) {
    var nodes = [],
      text = "";
    var flush = function () {
      if (text) nodes.push({ type: "text", text: text });
      text = "";
    };
    while (position < line.length) {
      var character = line.charAt(position),
        rest = line.slice(position);
      if (character == "\\" && /^\\[^\p{L}\p{N}\s]/u.test(rest)) {
        flush();
        nodes.push({ type: "text", text: line.charAt(position + 1), fixed: true });
        position += 2;
        continue;
      }
      var value = character == "{" && templateValuePattern.exec(rest);
      if (value) {
        flush();
        nodes.push({
          type: "value",
          name: value[1],
          format: value[2] || "",
          fallback: value[3] === undefined ? null : value[3],
          raw: value[0]
        });
        position += value[0].length;
        continue;
      }
      if (character == "[") {
        position++;
        var inner = sequence(true);
        if (!inner.closed) {
          text += "[";
          flush();
          nodes = nodes.concat(inner.nodes);
          continue;
        }
        flush();
        var link = markdown && templateLinkPattern.exec(line.slice(position));
        if (link) {
          position += link[0].length;
          nodes.push({ type: "link", children: inner.nodes, url: link[1] });
        } else nodes.push({ type: "group", children: inner.nodes });
        continue;
      }
      if (character == "]" && inBracket) {
        position++;
        flush();
        return { nodes: nodes, closed: true };
      }
      text += character;
      position++;
    }
    flush();
    return { nodes: nodes, closed: false };
  }
  return sequence(false).nodes;
}

var templateEmphasisRules = [
  ["b", /()\*\*(?=\S)([\s\S]*?\S)\*\*/],
  ["i", /()\*(?=[^\s*])([^*]*?[^\s*])\*/],
  ["i", /(^|[^\p{L}\p{N}_])_(?=[^\s_])([^_]*?[^\s_])_(?![\p{L}\p{N}_])/u]
];

/**
 * **fett** and *kursiv* (or _kursiv_) among the parts of a line. Only written text
 * can carry the marks; values and optional parts are single units between them.
 */
function templateEmphasis_(nodes) {
  var units = [],
    source = "";
  nodes.forEach(function (node) {
    if (node.type == "text" && !node.fixed) {
      source += node.text;
      return;
    }
    if (node.children) node.children = templateEmphasis_(node.children);
    source += String.fromCharCode(0xe000 + units.length);
    units.push(node);
  });
  function build(text) {
    var result = [];
    var plain = function (piece) {
      var buffer = "";
      for (var i = 0; i < piece.length; i++) {
        var unit = units[piece.charCodeAt(i) - 0xe000];
        if (!unit) {
          buffer += piece.charAt(i);
          continue;
        }
        if (buffer) result.push({ type: "text", text: buffer });
        buffer = "";
        result.push(unit);
      }
      if (buffer) result.push({ type: "text", text: buffer });
    };
    while (text) {
      var best = null;
      templateEmphasisRules.forEach(function (rule) {
        var match = rule[1].exec(text);
        if (!match) return;
        var start = match.index + match[1].length;
        if (!best || start < best.start)
          best = {
            type: rule[0],
            start: start,
            end: match.index + match[0].length,
            inner: match[2]
          };
      });
      if (!best) break;
      plain(text.slice(0, best.start));
      result.push({ type: best.type, children: build(best.inner) });
      text = text.slice(best.end);
    }
    plain(text);
    return result;
  }
  return build(source);
}

var templateBlockPatterns = [
  ["h", /^\s*#{1,3}\s+(\S.*)$/],
  ["ul", /^\s*[-*•]\s+(\S.*)$/],
  ["ol", /^\s*\d{1,3}[.)]\s+(\S.*)$/]
];

var templateParseCache = new Map();

/**
 * A template as lines of parts. With markdown, a line may be a heading or a list item,
 * and `formatted` says whether the template uses any formatting at all.
 */
function parseTemplate_(template, markdown) {
  var key = (markdown ? "m" : "p") + template;
  if (templateParseCache.has(key)) return templateParseCache.get(key);
  var formatted = false;
  var marked = function (nodes) {
    return nodes.some(function (node) {
      return /^(b|i|link)$/.test(node.type) || (node.children && marked(node.children));
    });
  };
  var lines = String(template)
    .replace(/[-]/g, "")
    .split("\n")
    .map(function (line) {
      var block = null,
        content = line;
      if (markdown && !templateDividerPattern.test(line))
        templateBlockPatterns.some(function (rule) {
          var match = rule[1].exec(line);
          if (match) {
            block = rule[0];
            content = match[1];
          }
          return !!match;
        });
      var nodes = parseTemplateParts_(content, markdown);
      if (markdown) nodes = templateEmphasis_(nodes);
      if (block || marked(nodes)) formatted = true;
      return { block: block, nodes: nodes };
    });
  var parsed = { formatted: formatted, lines: lines };
  if (templateParseCache.size > 50) templateParseCache.clear();
  templateParseCache.set(key, parsed);
  return parsed;
}

/** Every value a template asks for, including those inside link addresses. */
function templateValueNodes_(template, markdown) {
  var found = [];
  var walk = function (nodes) {
    nodes.forEach(function (node) {
      if (node.type == "value") found.push(node);
      if (node.children) walk(node.children);
      if (node.type == "link")
        node.url.replace(/\{[^{}]*\}/g, function (token) {
          var match = templateValuePattern.exec(token);
          if (match)
            found.push({ type: "value", name: match[1], format: match[2] || "", raw: token });
          return token;
        });
    });
  };
  parseTemplate_(template, markdown).lines.forEach(function (line) {
    walk(line.nodes);
  });
  return found;
}

/** What is wrong with a template, in the person's language; empty when it is fine. */
function templateProblems_(template, markdown) {
  var problems = [];
  var add = function (text) {
    if (problems.indexOf(text) == -1) problems.push(text);
  };
  templateValueNodes_(template, markdown).forEach(function (node) {
    var entry = templatePlaceholder_(node.name);
    if (!entry) {
      var suggestion = templateSuggestion_(node.name);
      add(
        "Unbekannter Platzhalter {" +
          node.name +
          "}." +
          (suggestion ? " Meintest du {" + suggestion + "}?" : "")
      );
    } else if (node.format && templateFormats_(entry).indexOf(node.format.toLowerCase()) == -1) {
      var formats = templateFormats_(entry);
      add(
        "{" +
          entry.name +
          "} kennt die Form „" +
          node.format +
          "“ nicht." +
          (formats.length
            ? " Möglich: " +
              formats
                .map(function (format) {
                  return "{" + entry.name + ":" + format + "}";
                })
                .join(", ") +
              "."
            : " Dieser Platzhalter hat keine weiteren Formen.")
      );
    }
  });
  return problems;
}

/** Whether a template asks for a placeholder, however it is written. */
function templateUsesPlaceholder_(template, name, markdown) {
  return templateValueNodes_(template, markdown).some(function (node) {
    var entry = templatePlaceholder_(node.name);
    return !!entry && entry.name == name;
  });
}

// ---------- Filling in the values ----------

function templateEntries_(value) {
  return (Array.isArray(value) ? value : value == null ? [] : String(value).split("\n"))
    .map(String)
    .filter(function (text) {
      return text.trim();
    });
}

/** The text of one value in one line; `index` picks the entry of {name:einzeln}. */
function templateValueText_(node, values, index) {
  var entry = templatePlaceholder_(node.name),
    format = String(node.format || "").toLowerCase(),
    text = "";
  if (entry) {
    var raw = values[entry.name];
    if (format == "anzahl") {
      var count = templateEntries_(raw).length;
      text = count ? String(count) : "";
    } else if (format == "einzeln") text = templateEntries_(raw)[index] || "";
    else if (format && values[entry.name + ":" + format] != null)
      text = String(values[entry.name + ":" + format]);
    else if (Array.isArray(raw))
      text = templateEntries_(raw).join(
        entry.name == "bemerkung" || entry.name == "hinweis" ? "\n" : ", "
      );
    else text = raw == null ? "" : String(raw);
  }
  text = text.replace(/[-]/g, "");
  return !text.trim() && node.fallback != null ? node.fallback : text;
}

/**
 * One line as runs of text, each with its formatting. An empty value or optional part
 * is a gap, and separators next to a gap go with it: "{a} · {b}" without b reads "A",
 * "{a} · {b} · {c}" without b reads "A · C". Separators between two values, and any
 * text with words, stay as written.
 */
function templateLineRuns_(nodes, values, index) {
  var items = [];
  var literal = function (text, marks, target) {
    var parts = templateEdgePattern.exec(text);
    [parts[1], parts[2], parts[3]].forEach(function (part) {
      if (part) target.push({ text: part, literal: true, marks: marks });
    });
  };
  var hasValue = function (list) {
    return list.some(function (node) {
      return node.type == "value" || (node.children && hasValue(node.children));
    });
  };
  var flatten = function (list, marks, target) {
    list.forEach(function (node) {
      if (node.type == "text") {
        if (node.fixed) target.push({ text: node.text, marks: marks });
        else literal(node.text, marks, target);
      } else if (node.type == "value") {
        var text = templateValueText_(node, values, index);
        target.push({ text: text, gap: !text.trim(), value: true, marks: marks });
      } else if (node.type == "b" || node.type == "i") {
        var style = Object.assign({}, marks);
        style[node.type] = true;
        flatten(node.children, style, target);
      } else {
        // An optional part or a link: both are left out while their values are empty.
        var linked = marks;
        if (node.type == "link")
          linked = Object.assign({}, marks, {
            href: node.url.replace(/\{[^{}]*\}/g, function (token) {
              var match = templateValuePattern.exec(token);
              return match
                ? encodeURIComponent(
                    templateValueText_(
                      { name: match[1], format: match[2], fallback: match[3] },
                      values,
                      index
                    )
                  )
                : token;
            })
          });
        var inner = [];
        flatten(node.children, linked, inner);
        var filled = inner.some(function (item) {
          return item.value && !item.gap;
        });
        if (!hasValue(node.children) && node.type == "group") {
          // Brackets without placeholders are text.
          target.push({ text: "[", marks: marks });
          inner.forEach(function (item) {
            target.push(item);
          });
          target.push({ text: "]", marks: marks });
        } else if (filled || (node.type == "link" && !hasValue(node.children)))
          inner.forEach(function (item) {
            target.push(item);
          });
        else target.push({ text: "", gap: true, marks: marks });
      }
    });
  };
  flatten(nodes, {}, items);
  var separator = function (item) {
    return item.literal && templateSeparatorPattern.test(item.text);
  };
  var kept = [];
  for (var i = 0; i < items.length;) {
    if (!items[i].gap && !separator(items[i])) {
      kept.push(items[i++]);
      continue;
    }
    // A run of separators and gaps: unchanged without a gap, otherwise one separator
    // between two values and nothing at either end of the line.
    var j = i,
      gap = false,
      first = null;
    for (; j < items.length && (items[j].gap || separator(items[j])); j++) {
      if (items[j].gap) gap = true;
      else if (first === null) first = items[j];
    }
    if (!gap) for (var k = i; k < j; k++) kept.push(items[k]);
    else if (i > 0 && j < items.length && first !== null) kept.push(first);
    i = j;
  }
  // Neighbours with the same formatting are one run.
  var runs = [];
  kept.forEach(function (item) {
    var last = runs[runs.length - 1],
      marks = item.marks || {};
    if (
      last &&
      !last.b == !marks.b &&
      !last.i == !marks.i &&
      (last.href || "") == (marks.href || "")
    )
      last.text += item.text;
    else if (item.text)
      runs.push({ text: item.text, b: !!marks.b, i: !!marks.i, href: marks.href || "" });
  });
  if (runs.length) {
    runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, "");
    if (!runs[runs.length - 1].text) runs.pop();
  }
  return runs;
}

function templateRunsText_(runs) {
  return runs
    .map(function (run) {
      return run.text;
    })
    .join("");
}

/**
 * A template with its values filled in: the remaining lines, each with its runs and,
 * for formatted templates, whether it is a heading ("h") or a list item ("ul", "ol").
 * A line that its empty placeholders leave blank goes, and so do dividers next to it:
 * at the start or end of the text, and all but one of those between two remaining
 * parts. A line with {name:einzeln} is written once per entry.
 */
function renderTemplateLines_(template, values, markdown) {
  var parsed = parseTemplate_(template, markdown),
    items = [];
  parsed.lines.forEach(function (line) {
    var single = [],
      dynamic = false;
    var walk = function (nodes) {
      nodes.forEach(function (node) {
        if (node.type == "value") {
          dynamic = true;
          if (String(node.format).toLowerCase() == "einzeln") single.push(node);
        }
        if (node.type == "link" && /\{[^{}]*\}/.test(node.url)) dynamic = true;
        if (node.children) walk(node.children);
      });
    };
    walk(line.nodes);
    var repeats = Math.max.apply(
      null,
      [1].concat(
        single.map(function (node) {
          var entry = templatePlaceholder_(node.name);
          return entry ? templateEntries_(values[entry.name]).length : 0;
        })
      )
    );
    for (var index = 0; index < repeats; index++) {
      var runs = templateLineRuns_(line.nodes, values, index),
        text = templateRunsText_(runs);
      if (dynamic && !text.trim()) items.push({ gap: true });
      else
        items.push({
          block: line.block,
          runs: runs,
          divider: !dynamic && !line.block && templateDividerPattern.test(text)
        });
    }
  });
  var lines = [];
  for (var i = 0; i < items.length;) {
    if (!items[i].gap && !items[i].divider) {
      lines.push(items[i++]);
      continue;
    }
    var j = i;
    while (j < items.length && (items[j].gap || items[j].divider)) j++;
    var run = items.slice(i, j),
      first = run.findIndex(function (item) {
        return item.gap;
      });
    if (first == -1)
      run.forEach(function (item) {
        lines.push(item);
      });
    else if (i > 0 && j < items.length) {
      // Keep the dividers written before the first gap, or else those after the last.
      var last = run.length - 1;
      while (!run[last].gap) last--;
      (first > 0 ? run.slice(0, first) : run.slice(last + 1)).forEach(function (item) {
        lines.push(item);
      });
    }
    i = j;
  }
  return { formatted: parsed.formatted, lines: lines };
}

/** The lines as plain text; list items keep a written marker. */
function templateLinesToText_(lines) {
  var number = 0;
  return lines
    .map(function (line) {
      number = line.block == "ol" ? number + 1 : 0;
      return (
        (line.block == "ul" ? "- " : line.block == "ol" ? number + ". " : "") +
        templateRunsText_(line.runs)
      );
    })
    .join("\n");
}

function templateEscape_(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/**
 * The lines as the HTML Google Calendar shows in a description: b, i, a, ul, ol, li
 * and br. Values are escaped, so nothing in a roster can turn into markup.
 */
function templateLinesToHtml_(lines) {
  var html = "",
    list = null,
    paragraph = false;
  lines.forEach(function (line) {
    var content = line.runs
      .map(function (run) {
        var text = templateEscape_(run.text).replace(/\n/g, "<br>");
        if (run.i) text = "<i>" + text + "</i>";
        if (run.b) text = "<b>" + text + "</b>";
        if (run.href)
          text =
            '<a href="' + templateEscape_(run.href).replace(/"/g, "&quot;") + '">' + text + "</a>";
        return text;
      })
      .join("");
    var kind = line.block == "ul" || line.block == "ol" ? line.block : null;
    if (list && list != kind) html += "</" + list + ">";
    if (kind) {
      if (list != kind) html += "<" + kind + ">";
      html += "<li>" + content + "</li>";
      paragraph = false;
    } else {
      if (paragraph) html += "<br>";
      html += line.block == "h" && content ? "<b>" + content + "</b>" : content;
      paragraph = true;
    }
    list = kind;
  });
  return html + (list ? "</" + list + ">" : "");
}

/** A template as plain text, without any formatting rules: what titles use. */
function renderTemplate_(template, values) {
  return templateLinesToText_(renderTemplateLines_(template, values, false).lines);
}

/** A title is one line, whatever the values contain. */
function renderTitleTemplate_(template, values) {
  return renderTemplate_(String(template).replace(/\n/g, " "), values)
    .replace(/\s*\n\s*/g, " ")
    .trim();
}

/**
 * A description: plain text as long as the template uses no formatting, otherwise the
 * HTML Google Calendar renders.
 */
function renderDescriptionTemplate_(template, values) {
  var rendered = renderTemplateLines_(template, values, true);
  return rendered.formatted
    ? templateLinesToHtml_(rendered.lines)
    : templateLinesToText_(rendered.lines);
}

/** Example duties for the preview on the settings page. */
function templateExamples_() {
  var base = {};
  templatePlaceholders.forEach(function (entry) {
    base[entry.name] = entry.example;
    Object.keys(entry.formats || {}).forEach(function (format) {
      base[entry.name + ":" + format] = entry.formats[format];
    });
  });
  var alone = { rolle: "", bemerkung: [], team: [], ablösung: [], übernahme: [] };
  return [
    { id: "own", title: "Eigener Dienst", values: base },
    {
      id: "bare",
      title: "Eigener Dienst ohne Team und Bemerkung",
      values: Object.assign({}, base, alone)
    },
    {
      id: "tentative",
      title: "Vorläufiger Dienst",
      tentative: true,
      values: Object.assign({}, base, {
        arbeitsplatz: "ITW (Tagdienst)",
        rolle: "",
        bemerkung: [],
        hinweis: [
          "Vorläufig aus der Teamübersicht: Der Dienstplan für diesen Monat ist noch nicht veröffentlicht."
        ]
      })
    },
    {
      id: "colleague",
      title: "Dienstplan einer anderen Person",
      colleague: true,
      values: Object.assign({}, base, {
        person: "Alex Meyer",
        arbeitsplatz: "ITW (Tagdienst)",
        rolle: "",
        bemerkung: [],
        hinweis: ["Planzeiten aus der Legende der Teamübersicht."]
      })
    },
    {
      id: "allday",
      title: "Ganztägiger Dienst ohne Uhrzeit",
      values: Object.assign({}, base, alone, {
        beginn: "",
        ende: "",
        dauer: "",
        hinweis: ["Flexible Dienstzeit laut Legende; ganztägig dargestellt."]
      })
    }
  ];
}
