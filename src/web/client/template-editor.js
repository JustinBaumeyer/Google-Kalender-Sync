/**
 * Editor for the title and description templates. It renders with the same code as the
 * server (src/shared/templates.js), so the preview is what the calendar will show.
 */

/** Rendered template lines as page content: the HTML of templateLinesToHtml_, built safely. */
function templateLinesToDom(lines) {
  const fragment = document.createDocumentFragment();
  let list = null,
    paragraph = false;
  lines.forEach((line) => {
    const content = document.createDocumentFragment();
    line.runs.forEach((run) => {
      let node = document.createDocumentFragment();
      run.text.split("\n").forEach((piece, index) => {
        if (index) node.append(element("br"));
        node.append(piece);
      });
      [
        [run.i, "i"],
        [run.b || line.block === "h", "b"]
      ].forEach(([on, tag]) => {
        if (!on) return;
        const wrapper = element(tag);
        wrapper.append(node);
        node = wrapper;
      });
      if (run.href) {
        const link = element("a");
        // The preview shows where a link leads without leaving the settings.
        link.href = run.href;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.append(node);
        node = link;
      }
      content.append(node);
    });
    const kind = line.block === "ul" || line.block === "ol" ? line.block : null;
    if (kind) {
      if (!list || list.localName !== kind) {
        list = element(kind);
        fragment.append(list);
      }
      const item = element("li");
      item.append(content);
      list.append(item);
      paragraph = false;
    } else {
      list = null;
      if (paragraph) fragment.append(element("br"));
      fragment.append(content);
      paragraph = true;
    }
  });
  return fragment;
}

function renderTemplateEditor() {
  const controls = {},
    examples = templateExamples_();
  let target = null,
    example = examples[0];
  const fields = [
    {
      name: "rosterTitleTemplate",
      title: "Titel eigener Dienste",
      help: "Auch für vorläufige Dienste; sie beginnen immer mit „Vorläufig:“."
    },
    {
      name: "colleagueTitleTemplate",
      title: "Titel für Dienstpläne anderer Personen",
      help: "Für Quellen „Dienstplan einer anderen Person“."
    },
    {
      name: "descriptionTemplate",
      title: "Beschreibung",
      help: "Für alle Dienst-Termine. Formatierung wie **fett** oder Listen zeigt Google Kalender an; ohne sie bleibt die Beschreibung reiner Text."
    }
  ];
  const markdown = (name) => name === "descriptionTemplate";
  const problems = (name) => templateProblems_(controls[name].value, markdown(name));
  const changed = (control) => control.dispatchEvent(new Event("input", { bubbles: true }));
  /** Replaces the selection; `select` marks a range inside the inserted text. */
  const insert = (control, text, select) => {
    const start = control.selectionStart ?? control.value.length,
      end = control.selectionEnd ?? start;
    control.setRangeText(text, start, end, "end");
    if (select) control.setSelectionRange(start + select[0], start + select[1]);
    control.focus();
    changed(control);
  };

  // ---------- Preview ----------
  const preview = $("templatePreview"),
    picker = select(
      examples.map((item) => [item.id, item.title]),
      example.id
    );
  picker.id = "templateExample";
  picker.setAttribute("aria-label", "Beispiel für die Vorschau");
  picker.onchange = () => {
    example = examples.find((item) => item.id === picker.value);
    update();
  };
  const card = element("div", undefined, "event-card"),
    notes = element("div", undefined, "template-notes");
  const head = element("div", undefined, "template-preview-head");
  head.append(element("span", "Vorschau", "template-preview-label"), picker);
  preview.replaceChildren(head, card, notes);
  const update = () => {
    const values = example.values,
      failed = fields.filter((item) => problems(item.name).length);
    notes.replaceChildren();
    failed.forEach((item) =>
      notes.append(
        element("p", item.title + ": " + problems(item.name).join(" "), "template-warning")
      )
    );
    card.classList.toggle("stale", failed.length > 0);
    if (failed.length) return;
    const title =
      renderTitleTemplate_(
        controls[example.colleague ? "colleagueTitleTemplate" : "rosterTitleTemplate"].value,
        values
      ) || values.code;
    const rendered = renderTemplateLines_(controls.descriptionTemplate.value, values, true);
    const description = element("div", undefined, "event-card-description");
    description.append(templateLinesToDom(rendered.lines));
    card.replaceChildren(
      element("strong", (example.tentative ? "Vorläufig: " : "") + title, "event-card-title"),
      element(
        "span",
        "Freitag, 20. November 2026 · " +
          (values.beginn ? values.beginn + "–" + values.ende : "ganztägig"),
        "event-card-when"
      ),
      description
    );
    if (!rendered.lines.length) description.append(element("span", "Keine Beschreibung", "muted"));
    if (rendered.formatted)
      notes.append(
        element(
          "p",
          "Die Beschreibung wird formatiert gespeichert. Google Kalender zeigt sie so an; andere Kalender-Apps zeigen dafür teils Zeichen wie <b>.",
          "muted"
        )
      );
  };

  // ---------- Suggestions while typing ----------
  const suggestions = element("ul", undefined, "template-suggestions");
  suggestions.id = "templateSuggestions";
  suggestions.setAttribute("role", "listbox");
  suggestions.setAttribute("aria-label", "Platzhalter");
  suggestions.hidden = true;
  let offered = [],
    active = 0;
  const closeSuggestions = () => {
    suggestions.hidden = true;
    offered = [];
    Object.values(controls).forEach((control) => control.removeAttribute("aria-activedescendant"));
  };
  const accept = (control, choice) => {
    const caret = control.selectionStart,
      closing = control.value.charAt(caret) === "}" ? 1 : 0;
    control.setRangeText(choice.text, choice.from, caret + closing, "end");
    closeSuggestions();
    changed(control);
  };
  const paint = (control) => {
    suggestions.replaceChildren(
      ...offered.map((choice, index) => {
        const item = element("li");
        item.id = "templateSuggestion" + index;
        item.setAttribute("role", "option");
        item.setAttribute("aria-selected", String(index === active));
        item.append(element("code", choice.text), element("span", choice.help));
        // Keep the caret in the field while choosing with the mouse.
        item.addEventListener("mousedown", (event) => event.preventDefault());
        item.onclick = () => accept(control, choice);
        return item;
      })
    );
    suggestions.hidden = !offered.length;
    if (offered.length) {
      // Directly under the field, above whatever follows it.
      control.after(suggestions);
      suggestions.style.top = control.offsetTop + control.offsetHeight + 4 + "px";
      control.setAttribute("aria-activedescendant", "templateSuggestion" + active);
    }
  };
  /** Offers placeholders after "{", and the forms of one after "{name:". */
  const suggest = (control) => {
    const caret = control.selectionStart,
      before = control.value.slice(0, caret),
      open = /\{([^{}|:\s]*)(?::([^{}|\s]*))?$/.exec(before);
    offered = [];
    active = 0;
    if (open && control.selectionEnd === caret) {
      const from = caret - open[0].length,
        typed = templateFold_(open[1]);
      if (open[2] === undefined) {
        const names = templatePlaceholders.map((entry) => [templateFold_(entry.name), entry]);
        offered = names
          .filter(([name]) => name.startsWith(typed))
          .concat(names.filter(([name]) => !name.startsWith(typed) && name.includes(typed)))
          .slice(0, 7)
          .map(([, entry]) => ({ from, text: "{" + entry.name + "}", help: entry.text }));
      } else {
        const entry = templatePlaceholder_(open[1]),
          help = {
            einzeln: "eine Zeile je Eintrag",
            anzahl: "Anzahl der Einträge",
            kurz: "Kurzform"
          };
        if (entry)
          offered = templateFormats_(entry)
            .filter((format) => format.startsWith(open[2].toLowerCase()))
            .map((format) => ({
              from,
              text: "{" + entry.name + ":" + format + "}",
              help: help[format] || ""
            }));
      }
    }
    paint(control);
  };

  // ---------- Fields ----------
  const box = $("templateSettings");
  fields.forEach((item) => {
    const wrapper = element("div", undefined, "template-field"),
      label = element("label", item.title),
      control = markdown(item.name) ? element("textarea") : input("text"),
      hint = element("small", item.help);
    control.id = "template-" + item.name;
    label.htmlFor = control.id;
    hint.id = control.id + "-help";
    control.value = current.settings[item.name];
    control.spellcheck = false;
    control.autocomplete = "off";
    control.dataset.preference = item.name;
    control.setAttribute("aria-describedby", hint.id);
    control.setAttribute("aria-autocomplete", "list");
    control.setAttribute("aria-controls", suggestions.id);
    wrapper.append(label);
    if (markdown(item.name)) {
      control.rows = 9;
      const toolbar = element("div", undefined, "template-toolbar");
      toolbar.setAttribute("role", "toolbar");
      toolbar.setAttribute("aria-label", "Beschreibung formatieren");
      const tool = (text, title, run, className, label) => {
        const button = element("button", text, "secondary" + (className ? " " + className : ""));
        button.type = "button";
        button.title = title;
        // A single letter needs a spoken name; the other buttons say what they do.
        if (label) button.setAttribute("aria-label", label);
        button.addEventListener("mousedown", (event) => event.preventDefault());
        button.onclick = run;
        toolbar.append(button);
      };
      const wrap = (before, after, filler) => () => {
        const chosen = control.value.slice(control.selectionStart, control.selectionEnd) || filler;
        insert(control, before + chosen + after, [before.length, before.length + chosen.length]);
      };
      tool("F", "Fett: **Text**", wrap("**", "**", "Text"), "tool-bold", "Fett");
      tool("K", "Kursiv: *Text*", wrap("*", "*", "Text"), "tool-italic", "Kursiv");
      tool("• Liste", "Liste: Zeilen mit „- “ beginnen", () => {
        const from = control.value.lastIndexOf("\n", control.selectionStart - 1) + 1,
          to = control.selectionEnd;
        const lines = control.value.slice(from, to).split("\n");
        control.setSelectionRange(from, to);
        insert(control, lines.map((line) => (/^\s*- /.test(line) ? line : "- " + line)).join("\n"));
      });
      tool(
        "[ ] Optional",
        "Optionaler Teil: entfällt, solange seine Platzhalter leer sind",
        wrap("[", "]", "Team: {team}")
      );
      toolbar.append(element("span", undefined, "template-toolbar-gap"));
      [
        ["team", "Teampartner"],
        ["ablösung", "Ablösung"],
        ["übernahme", "Übernahme"]
      ].forEach(([name, title]) =>
        tool("+ " + title, "Zeile für " + title + " anfügen", () => {
          if (!templateUsesPlaceholder_(control.value, name, true))
            control.value = control.value.replace(/\n*$/, "") + "\n" + templateCrewLines[name];
          changed(control);
        })
      );
      wrapper.append(toolbar);
    }
    wrapper.append(control, hint);
    box.append(wrapper);
    controls[item.name] = control;
    control.addEventListener("focus", () => {
      target = control;
      // Show the kind of event the field is for.
      const wanted =
        item.name === "colleagueTitleTemplate"
          ? "colleague"
          : item.name === "rosterTitleTemplate" && example.colleague
            ? "own"
            : example.id;
      if (wanted !== example.id) {
        picker.value = wanted;
        picker.onchange();
      }
    });
    control.addEventListener("input", () => {
      update();
      suggest(control);
    });
    control.addEventListener("click", () => suggest(control));
    control.addEventListener("blur", closeSuggestions);
    control.addEventListener("keydown", (event) => {
      if (suggestions.hidden) return;
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        active = (active + (event.key === "ArrowDown" ? 1 : offered.length - 1)) % offered.length;
        paint(control);
      } else if (event.key === "Enter" || event.key === "Tab") accept(control, offered[active]);
      else if (event.key === "Escape") closeSuggestions();
      else return;
      event.preventDefault();
    });
    readers.set(item.name, () => {
      control.setCustomValidity("");
      const found = problems(item.name);
      if (found.length) invalid(control, found.join(" "));
      return control.value;
    });
  });

  // ---------- Placeholder list ----------
  const palette = $("templateChips");
  Array.from(new Set(templatePlaceholders.map((entry) => entry.group))).forEach((group) => {
    const section = element("div", undefined, "template-group");
    section.append(element("h4", group));
    const list = element("ul");
    templatePlaceholders
      .filter((entry) => entry.group === group)
      .forEach((entry) => {
        const row = element("li"),
          chip = element("button", "{" + entry.name + "}", "template-chip");
        chip.type = "button";
        chip.setAttribute("aria-label", "{" + entry.name + "} einfügen: " + entry.text);
        chip.addEventListener("mousedown", (event) => event.preventDefault());
        chip.onclick = () => insert(target || controls.descriptionTemplate, "{" + entry.name + "}");
        row.append(chip, element("span", entry.text));
        list.append(row);
      });
    section.append(list);
    palette.append(section);
  });

  // ---------- Notation, shown with what it produces ----------
  const guide = $("templateSyntax"),
    sample = examples[0].values;
  [
    ["{rolle|ohne Rolle}", "Ersatztext, wenn der Wert leer ist", { rolle: "" }],
    ["[Team: {team}]", "Optionaler Teil: entfällt, solange seine Platzhalter leer sind"],
    [
      "{code} · {rolle} · {typ}",
      "Trennzeichen neben einem leeren Wert entfallen mit ihm",
      { rolle: "" }
    ],
    ["Team ({team:anzahl}): {team}", "Zählt die Einträge"],
    ["- {team:einzeln}", "Eine Zeile je Eintrag, hier als Liste"],
    ["{wochentag:kurz}, {datum:kurz}", "Kurzformen von Wochentag und Datum"],
    ["**Wichtig:** *bitte* lesen", "Fett und kursiv"],
    ["# Team", "Überschrift"],
    [
      "[Karte](https://maps.google.com/?q={arbeitsplatz})",
      "Link, auch mit Platzhaltern in der Adresse"
    ],
    ["\\[Notiz\\] \\*", "Mit \\ davor steht das Zeichen selbst da"]
  ].forEach(([template, help, change]) => {
    const row = element("div", undefined, "template-guide-row"),
      result = element("div", undefined, "template-guide-result");
    result.append(
      templateLinesToDom(
        renderTemplateLines_(template, Object.assign({}, sample, change), true).lines
      )
    );
    const text = element("div");
    text.append(element("code", template), element("small", help));
    row.append(text, result);
    guide.append(row);
  });

  $("resetTemplates").onclick = () => {
    fields.forEach((item) => {
      controls[item.name].value = templateDefaults[item.name];
      changed(controls[item.name]);
    });
    closeSuggestions();
  };
  update();
}
