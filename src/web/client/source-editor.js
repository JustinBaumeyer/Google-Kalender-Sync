function editorRow(container, title, map) {
  const row = element("div", undefined, "row"),
    head = element("div", undefined, "row-head"),
    remove = element("button", "Entfernen", "remove");
  remove.type = "button";
  remove.setAttribute("aria-label", title + " entfernen");
  head.append(element("strong", title), remove);
  const grid = element("div", undefined, "grid");
  row.append(head, grid);
  container.append(row);
  remove.onclick = () => {
    map.delete(row);
    row.remove();
    setDirty();
  };
  return { row, grid };
}
/**
 * One source is one line: what it is and where it goes. The line opens to the fields
 * that change it.
 */
function sourceRow() {
  const row = element("details", undefined, "source-item"),
    summary = element("summary"),
    name = element("span", undefined, "source-name"),
    target = element("span", undefined, "source-target"),
    grid = element("div", undefined, "grid"),
    remove = element("button", "Quelle entfernen", "remove");
  summary.append(name, target);
  remove.type = "button";
  remove.onclick = () => {
    sourceReaders.delete(row);
    row.remove();
    setDirty();
  };
  row.append(summary, grid, remove);
  $("sources").append(row);
  return { row, grid, name, target };
}
function addSource(raw, open) {
  const { row, grid, name: rowName, target: rowTarget } = sourceRow();
  row.dataset.sourceRow = String(fieldCounter++);
  row.open = !!open;
  const kind = field(
    grid,
    "Quelle",
    select(
      [
        ["ROSTER", "Eigener DRK-Dienstplan"],
        ["TEAM_ROSTER", "Dienstplan einer anderen Person"],
        ["ICS", "Kalender-Abo (ICS)"]
      ],
      raw[0] === "ROSTER" ? "ROSTER" : raw[0].startsWith("TEAM_ROSTER:") ? "TEAM_ROSTER" : "ICS"
    )
  );
  kind.dataset.sourceKind = "";
  const url = field(
    grid,
    "Adresse des Kalender-Abos",
    input("text", /^(ROSTER$|TEAM_ROSTER:)/.test(raw[0]) ? "" : raw[0]),
    "https://… oder webcal://…"
  );
  url.inputMode = "url";
  const colleague = teamRosterPicker(grid, raw);
  const matching = calendarChoices.filter((cal) => cal.name === raw[1]);
  const selectedId = raw[3] || (matching.length === 1 ? matching[0].id : "__new");
  const options = calendarChoices.map((cal) => [
    cal.id,
    cal.name +
      (cal.primary ? " (Hauptkalender)" : "") +
      (calendarChoices.filter((other) => other.name === cal.name).length > 1
        ? " · " + cal.id.slice(0, 8) + "…"
        : "")
  ]);
  options.push(["__new", "Neuen Kalender anlegen"]);
  if (raw[3] && !calendarChoices.some((cal) => cal.id === raw[3]))
    options.unshift([raw[3], raw[1] + " (gespeicherter Kalender)"]);
  const target = field(grid, "Zielkalender", select(options, selectedId));
  const newName = field(grid, "Name des neuen Kalenders", input("text", raw[1]));
  target.dataset.calendarTarget = "";
  newName.dataset.calendarName = "";
  const targetVisibility = () => {
    newName.parentElement.hidden = target.value !== "__new";
  };
  target.onchange = targetVisibility;
  targetVisibility();
  const color = field(grid, "Terminfarbe", select(colors, raw[2] == null ? "" : raw[2]));
  const updateKind = () => {
    url.parentElement.hidden = kind.value !== "ICS";
    colleague.panel.hidden = kind.value !== "TEAM_ROSTER";
  };
  kind.onchange = updateKind;
  updateKind();
  // The closed line names the source and its calendar, also while they are edited.
  const describe = () => {
    const person = colleague.panel.querySelector("select").selectedOptions[0];
    rowName.textContent =
      kind.value === "ROSTER"
        ? "Eigener Dienstplan"
        : kind.value === "TEAM_ROSTER"
          ? person && person.value
            ? "Dienstplan von " + person.textContent.replace(/ · ID \d+$/, "")
            : "Dienstplan einer anderen Person"
          : (/^[a-z]+:\/\/(?:[^/?#]*@)?([^/?#]+)/i.exec(url.value.trim()) || [])[1] ||
            "Kalender-Abo";
    const chosen = calendarChoices.find((cal) => cal.id === target.value);
    rowTarget.textContent =
      target.value === "__new"
        ? newName.value.trim() || "neuer Kalender"
        : chosen
          ? chosen.name
          : raw[1];
  };
  ["input", "change"].forEach((type) => row.addEventListener(type, describe));
  describe();
  sourceReaders.set(row, () => {
    const person = kind.value === "TEAM_ROSTER" ? colleague.read() : null;
    const source = person
      ? "TEAM_ROSTER:" + person.id
      : kind.value === "ROSTER"
        ? "ROSTER"
        : url.value.trim();
    if (!source || (kind.value === "ICS" && !/^(https?|webcal):\/\//i.test(source)))
      invalid(url, "Bitte eine gültige Kalender-Adresse eingeben.");
    if (target.value === "__new" && !newName.value.trim())
      invalid(newName, "Bitte einen Namen für den neuen Kalender eingeben.");
    if (
      target.value === "__new" &&
      calendarChoices.some((cal) => cal.name === newName.value.trim())
    )
      invalid(
        newName,
        "Dieser Kalendername existiert bereits. Bitte den vorhandenen Kalender auswählen."
      );
    const selected = calendarChoices.find((cal) => cal.id === target.value);
    const name =
      target.value === "__new" ? newName.value.trim() : selected ? selected.name : raw[1];
    const id = target.value === "__new" ? "" : target.value;
    const selectedColor =
      color.value === String(raw[2] == null ? "" : raw[2])
        ? raw[2] === undefined
          ? null
          : raw[2]
        : color.value === ""
          ? null
          : /^\d+$/.test(color.value)
            ? Number(color.value)
            : color.value;
    return person
      ? [source, name, selectedColor, id, person.name]
      : [source, name, selectedColor, id];
  });
}
function normalizedDay(value) {
  if (typeof value === "number")
    return ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"][value - 1] || String(value);
  const names = {
    mo: "Mo",
    mon: "Mo",
    monday: "Mo",
    montag: "Mo",
    di: "Di",
    tue: "Di",
    tuesday: "Di",
    dienstag: "Di",
    mi: "Mi",
    wed: "Mi",
    wednesday: "Mi",
    mittwoch: "Mi",
    do: "Do",
    thu: "Do",
    thursday: "Do",
    donnerstag: "Do",
    fr: "Fr",
    fri: "Fr",
    friday: "Fr",
    freitag: "Fr",
    sa: "Sa",
    sat: "Sa",
    saturday: "Sa",
    samstag: "Sa",
    so: "So",
    sun: "So",
    sunday: "So",
    sonntag: "So"
  };
  return value == null ? "" : names[String(value).trim().toLowerCase()] || String(value);
}
function normalizedTime(value) {
  return value == null ? "" : String(value).replace(/^(\d):/, "0$1:");
}
// Keep the selection tied to its source row while the draft is edited. Only the
// position in the saved source list goes into a rule, never the subscription URL.
function ruleSourceOptions(control, selected = control.value) {
  const options = [new Option("Alle Quellen", "")];
  Array.from(sourceReaders.keys()).forEach((row, index) => {
    const name = row.querySelector(".source-name").textContent;
    const target = row.querySelector(".source-target").textContent;
    options.push(new Option(index + 1 + ". " + name + " → " + target, row.dataset.sourceRow));
  });
  if (selected && !options.some((option) => option.value === selected))
    options.push(new Option("Quelle entfernt – bitte neu wählen", selected));
  control.replaceChildren(...options);
  control.value = selected;
}
function addRule(raw = "") {
  if (raw == null) raw = "";
  const { row, grid } = editorRow($("rules"), "Ausblendregel", ruleReaders);
  row.dataset.ruleRow = "";
  const original = typeof raw === "string" || raw.$regex !== undefined ? { title: raw } : raw;
  const source = field(grid, "Kalenderquelle", element("select"));
  source.dataset.ruleSource = "";
  const selected = Array.from(sourceReaders.keys())[original.sourceIndex];
  ruleSourceOptions(source, selected ? selected.dataset.sourceRow : "");
  const from = field(grid, "Von", input("date", original.from));
  const to = field(grid, "Bis einschließlich", input("date", original.to));
  const pattern = original.title && typeof original.title === "object" ? original.title : null;
  const mode = field(
    grid,
    "Titelsuche",
    select(
      [
        ["text", "Titel enthält"],
        ["regex", "Regulärer Ausdruck (erweitert)"]
      ],
      pattern ? "regex" : "text"
    )
  );
  const title = field(
    grid,
    "Titel oder Suchmuster",
    input("text", pattern ? pattern.$regex : original.title || ""),
    "Leer lassen, wenn der Titel keine Rolle spielt."
  );
  const flags = field(
    grid,
    "Suchoptionen",
    input("text", pattern ? pattern.$flags : "i"),
    "i ignoriert Groß- und Kleinschreibung."
  );
  const day = field(grid, "Wochentag", select(weekdays, normalizedDay(original.weekday)));
  const start = field(grid, "Beginn um", input("time", normalizedTime(original.start)));
  const end = field(grid, "Ende um", input("time", normalizedTime(original.end)));
  const updateMode = () => {
    flags.parentElement.hidden = mode.value !== "regex";
  };
  mode.onchange = updateMode;
  updateMode();
  const view = () => [
    from.value,
    to.value,
    mode.value,
    title.value,
    flags.value,
    day.value,
    start.value,
    end.value
  ];
  const initial = JSON.stringify(view());
  ruleReaders.set(row, () => {
    const sourceIndex = source.value
      ? Array.from(sourceReaders.keys()).findIndex(
          (item) => item.dataset.sourceRow === source.value
        )
      : undefined;
    if (sourceIndex === -1)
      invalid(source, "Bitte eine neue Kalenderquelle wählen oder die Ausblendregel entfernen.");
    if (to.value && !from.value) invalid(from, "Bitte ein Anfangsdatum wählen.");
    if (from.value && !to.value) invalid(to, "Bitte ein Enddatum wählen.");
    if (to.value < from.value) invalid(to, "Das Enddatum darf nicht vor dem Anfangsdatum liegen.");
    if (
      !source.value &&
      !from.value &&
      !title.value.trim() &&
      !day.value &&
      !start.value &&
      !end.value
    )
      invalid(title, "Bitte mindestens ein Kriterium für die Ausblendregel angeben.");
    let match = title.value;
    if (mode.value === "regex" && match) {
      try {
        new RegExp(match, flags.value);
      } catch (_) {
        invalid(title, "Der reguläre Ausdruck oder seine Suchoptionen sind ungültig.");
      }
      match = { $regex: match, $flags: flags.value };
    }
    if (JSON.stringify(view()) === initial && sourceIndex === original.sourceIndex)
      return copy(raw);
    const result = {};
    if (sourceIndex !== undefined) result.sourceIndex = sourceIndex;
    if (from.value) {
      result.from = from.value;
      result.to = to.value;
    }
    if (title.value.trim()) result.title = match;
    if (day.value) result.weekday = day.value;
    if (start.value) result.start = start.value;
    if (end.value) result.end = end.value;
    return Object.keys(result).length === 1 && result.title !== undefined ? result.title : result;
  });
  return source;
}
/**
 * Roster settings only appear while a roster is among the sources: "own" needs the own
 * roster, "any" also accepts another person's. The connection is offered as well while
 * there is no source at all, because that is where a new setup starts.
 */
function updateRosterVisibility() {
  const kinds = Array.from(
    $("sources").querySelectorAll("[data-source-kind]"),
    (control) => control.value
  );
  const own = kinds.includes("ROSTER"),
    any = own || kinds.includes("TEAM_ROSTER"),
    show = { own, any, connection: any || !kinds.length };
  document.querySelectorAll("#preferences [data-roster]").forEach((node) => {
    node.hidden = !show[node.dataset.roster];
  });
  $("rules")
    .querySelectorAll("[data-rule-source]")
    .forEach((control) => ruleSourceOptions(control));
  // An area that just went away hands over to the sources.
  showTab(settingsTab);
}
function renderLists() {
  sourceReaders.clear();
  ruleReaders.clear();
  $("sources").replaceChildren();
  $("rules").replaceChildren();
  // Each line is closed until it is needed: a calendar that still has to be chosen opens it.
  current.settings.sourceCalendars.forEach((row) =>
    addSource(row, !!current.needsCalendarSelection && !row[3])
  );
  updateRosterVisibility();
  current.settings.ignoreEvents.forEach(addRule);
  const codes = input("text", current.settings.rosterIgnoreList.join(", "));
  codes.dataset.preference = "rosterIgnoreList";
  field(
    $("shiftCodes"),
    "Ignorierte Dienstkürzel",
    codes,
    "Mehrere Kürzel mit Komma trennen, zum Beispiel: -, UL. Groß- und Kleinschreibung beachten."
  );
  const codeText = codes.value;
  readers.set("rosterIgnoreList", () =>
    codes.value === codeText
      ? copy(current.settings.rosterIgnoreList)
      : codes.value
          .split(",")
          .map((v) => v.trim())
          .filter(Boolean)
  );
  readers.set("sourceCalendars", () => Array.from(sourceReaders.values(), (read) => read()));
  readers.set("ignoreEvents", () => Array.from(ruleReaders.values(), (read) => read()));
}
