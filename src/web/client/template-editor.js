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
  // The duty the last run saw comes first: a real one says more than an invented one.
  const real = current.previewDuty;
  if (real)
    examples.unshift({
      id: "real",
      title: "Mein nächster Dienst",
      tentative: real.tentative,
      values: real.values,
      crew: real.crew || {}
    });
  let target = null,
    example = examples[0];
  const fields = [
    {
      name: "rosterTitleTemplate",
      title: "Titel eigener Dienste"
    },
    {
      name: "colleagueTitleTemplate",
      title: "Titel für Dienstpläne anderer Personen"
    },
    {
      name: "descriptionTemplate",
      title: "Beschreibung"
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
        [values.wochentag, values.datum].filter(Boolean).join(", ") +
          " · " +
          (values.beginn ? values.beginn + "–" + values.ende : "ganztägig"),
        "event-card-when"
      ),
      description
    );
    if (!rendered.lines.length) description.append(element("span", "Keine Beschreibung", "muted"));
    // A real duty only knows the crew the templates asked for when it was read.
    const unknown = ["team", "ablösung", "übernahme"].filter(
      (name) =>
        example.crew &&
        !example.crew[name] &&
        fields.some((item) =>
          templateUsesPlaceholder_(controls[item.name].value, name, markdown(item.name))
        )
    );
    if (unknown.length)
      notes.append(
        element(
          "p",
          unknown.map((name) => "{" + name + "}").join(", ") +
            " erscheint hier erst nach dem nächsten Lauf mit dieser Vorlage.",
          "muted"
        )
      );
    if (rendered.formatted)
      notes.append(
        element(
          "p",
          "Formatiert. Andere Kalender-Apps als Google zeigen dafür teils Zeichen wie <b>.",
          "muted"
        )
      );
  };

  // ---------- Highlighting ----------
  /**
   * The text of a field with its parts marked: placeholders, optional parts and
   * formatting marks, and placeholders that do not exist. It is painted under the
   * field, whose own letters are transparent, so both always show the same text.
   */
  const highlight = (control, layer) => {
    const formatted = markdown(control.dataset.preference),
      token = /(\\[^\p{L}\p{N}\s])|(\{[^{}|:\s]*(?::[^{}|\s]*)?(?:\|[^{}]*)?\})|([[\]])|(\*\*)/gu;
    layer.replaceChildren();
    control.value.split("\n").forEach((line, index) => {
      if (index) layer.append("\n");
      let rest = line;
      const marker = formatted && /^\s*(?:#{1,3}|[-*•]|\d{1,3}[.)])\s+(?=\S)/.exec(line);
      if (marker && !/^[\s\-–—_=*~·•|#+.]*$/.test(line)) {
        layer.append(element("span", marker[0], "tpl-mark"));
        rest = line.slice(marker[0].length);
      }
      let last = 0,
        match;
      token.lastIndex = 0;
      while ((match = token.exec(rest))) {
        layer.append(rest.slice(last, match.index));
        const kind = match[2]
          ? templateProblems_(match[2], formatted).length
            ? "tpl-value tpl-bad"
            : "tpl-value"
          : match[4] && !formatted
            ? ""
            : "tpl-mark";
        layer.append(kind ? element("span", match[0], kind) : match[0]);
        last = token.lastIndex;
      }
      layer.append(rest.slice(last));
    });
    // A last empty line needs something to stand on.
    layer.append("\n");
    // The field grows with its text, so the two layers never scroll apart.
    control.style.height = "auto";
    control.style.height = control.scrollHeight + 2 + "px";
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
      const frame = control.parentElement;
      frame.after(suggestions);
      suggestions.style.top = frame.offsetTop + frame.offsetHeight + 4 + "px";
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
      frame = element("div", undefined, "template-input"),
      layer = element("pre", undefined, "template-highlight"),
      control = element("textarea");
    control.id = "template-" + item.name;
    label.htmlFor = control.id;
    layer.setAttribute("aria-hidden", "true");
    control.value = current.settings[item.name];
    control.rows = markdown(item.name) ? 8 : 1;
    control.spellcheck = false;
    control.autocomplete = "off";
    control.setAttribute("autocapitalize", "off");
    control.dataset.preference = item.name;
    control.setAttribute("aria-autocomplete", "list");
    control.setAttribute("aria-controls", suggestions.id);
    wrapper.append(label);
    if (markdown(item.name)) {
      frame.classList.add("with-toolbar");
      const toolbar = element("div", undefined, "template-toolbar");
      toolbar.setAttribute("role", "toolbar");
      toolbar.setAttribute("aria-label", "Beschreibung formatieren");
      const tool = (text, title, run, className) => {
        const button = element("button", text, "secondary" + (className ? " " + className : ""));
        button.type = "button";
        button.title = title;
        button.addEventListener("mousedown", (event) => event.preventDefault());
        button.onclick = run;
        toolbar.append(button);
      };
      const wrap = (before, after, filler) => () => {
        const chosen = control.value.slice(control.selectionStart, control.selectionEnd) || filler;
        insert(control, before + chosen + after, [before.length, before.length + chosen.length]);
      };
      tool("Fett", "**Text**", wrap("**", "**", "Text"), "tool-bold");
      tool("Kursiv", "*Text*", wrap("*", "*", "Text"), "tool-italic");
      tool("Liste", "Zeilen mit „- “ beginnen", () => {
        const from = control.value.lastIndexOf("\n", control.selectionStart - 1) + 1,
          to = control.selectionEnd;
        const lines = control.value.slice(from, to).split("\n");
        control.setSelectionRange(from, to);
        insert(control, lines.map((line) => (/^\s*- /.test(line) ? line : "- " + line)).join("\n"));
      });
      tool(
        "Optional",
        "[ … ] entfällt, solange seine Platzhalter leer sind",
        wrap("[", "]", "Team: {team}")
      );
      // Ready-made lines go below the line the caret is in.
      const lines = select(
        [
          ["", "Zeile einfügen …"],
          ["team", "Teampartner"],
          ["ablösung", "Ablösung"],
          ["übernahme", "Übernahme"]
        ],
        ""
      );
      lines.setAttribute("aria-label", "Zeile einfügen");
      lines.onchange = () => {
        const name = lines.value;
        lines.value = "";
        if (!name || templateUsesPlaceholder_(control.value, name, true)) return;
        const caret = target === control ? control.selectionEnd : control.value.length,
          end = control.value.indexOf("\n", caret),
          at = end === -1 ? control.value.length : end;
        control.setSelectionRange(at, at);
        insert(control, (control.value.trim() ? "\n" : "") + templateCrewLines[name]);
      };
      toolbar.append(lines);
      wrapper.append(toolbar);
    }
    frame.append(layer, control);
    wrapper.append(frame);
    box.append(wrapper);
    controls[item.name] = control;
    control.addEventListener("focus", () => {
      target = control;
      // Show the kind of event the field is for.
      const wanted =
        item.name === "colleagueTitleTemplate"
          ? "colleague"
          : item.name === "rosterTitleTemplate" && example.colleague
            ? examples[0].id
            : example.id;
      if (wanted !== example.id) {
        picker.value = wanted;
        picker.onchange();
      }
    });
    control.addEventListener("input", () => {
      // A title is one line.
      if (!markdown(item.name) && control.value.includes("\n")) {
        const caret = control.selectionStart;
        control.value = control.value.replace(/\n/g, " ");
        control.setSelectionRange(caret, caret);
      }
      highlight(control, layer);
      update();
      suggest(control);
      undo.hidden = true;
    });
    control.addEventListener("click", () => suggest(control));
    control.addEventListener("blur", closeSuggestions);
    control.addEventListener("keydown", (event) => {
      if (suggestions.hidden) {
        if (event.key === "Enter" && !markdown(item.name)) event.preventDefault();
        return;
      }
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
    ["{rolle|ohne Rolle}", "Ersatztext", { rolle: "" }],
    ["[Team: {team}]", "Optionaler Teil"],
    ["{code} · {rolle} · {typ}", "Leerer Wert", { rolle: "" }],
    ["Team ({team:anzahl}): {team}", "Anzahl"],
    ["- {team:einzeln}", "Zeile je Eintrag"],
    ["{wochentag:kurz}, {datum:kurz}", "Kurzform"],
    ["**Wichtig:** *bitte* lesen", "Fett, kursiv"],
    ["# Team", "Überschrift"],
    ["[Karte](https://maps.google.com/?q={arbeitsplatz})", "Link"],
    ["\\[Notiz\\] \\*", "Zeichen selbst"]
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

  // Restoring the defaults can be taken back until the next keystroke.
  const undo = $("undoTemplates");
  let before = null;
  const setAll = (values) => {
    fields.forEach((item) => {
      controls[item.name].value = values[item.name];
      changed(controls[item.name]);
    });
    closeSuggestions();
  };
  $("resetTemplates").onclick = () => {
    before = Object.fromEntries(fields.map((item) => [item.name, controls[item.name].value]));
    setAll(templateDefaults);
    undo.hidden = fields.every((item) => before[item.name] === templateDefaults[item.name]);
  };
  undo.onclick = () => {
    setAll(before);
    undo.hidden = true;
  };
  undo.hidden = true;
  // Sizes are only known once the fields are on the page and their tab is shown.
  const paintAll = () =>
    fields.forEach((item) =>
      highlight(controls[item.name], controls[item.name].previousElementSibling)
    );
  paintAll();
  new ResizeObserver(paintAll).observe(box);
  update();
}
