function renderFields() {
  const schedule = $("schedule"),
    roster = $("rosterSettings"),
    events = $("eventSettings"),
    advanced = $("advancedSettings");
  const frequencies = [5, 10, 15, 30].concat(Array.from({ length: 24 }, (_, i) => (i + 1) * 60));
  simple(
    schedule,
    "howFrequent",
    "Automatisch synchronisieren",
    "number",
    "Bei eigenen bisherigen Intervallen wird auf den nächsten unterstützten Wert aufgerundet.",
    frequencies.map((v) => [
      String(v),
      v < 60 ? "Alle " + v + " Minuten" : v === 60 ? "Stündlich" : "Alle " + v / 60 + " Stunden"
    ])
  );
  simple(schedule, "rosterTimeZone", "Zeitzone des Dienstplans", "text", undefined, [
    ["Europe/Berlin", "Deutschland · Europe/Berlin"],
    ["Europe/Vienna", "Österreich · Europe/Vienna"],
    ["Europe/Zurich", "Schweiz · Europe/Zurich"],
    ["UTC", "UTC"]
  ]);
  const emailMode = field(
    $("emailSettings"),
    "E-Mail bei Fehlern",
    select(
      [
        ["off", "Keine E-Mail"],
        ["self", "An meine Google-Adresse (empfohlen)"],
        ["custom", "An eine andere Adresse"]
      ],
      current.settings.errorNotificationEmail === false
        ? "off"
        : current.settings.errorNotificationEmail === true
          ? "self"
          : "custom"
    ),
    "Warnt, wenn die Synchronisierung länger als eine Stunde gestört ist, der Dienstplan-Zugang abläuft oder keine Läufe mehr stattfinden. Danach höchstens alle drei Tage eine Erinnerung und eine Nachricht, wenn es wieder läuft."
  );
  const email = field(
    $("emailSettings"),
    "E-Mail-Adresse",
    input(
      "email",
      typeof current.settings.errorNotificationEmail === "string"
        ? current.settings.errorNotificationEmail
        : ""
    )
  );
  const emailVisibility = () => {
    email.parentElement.hidden = emailMode.value !== "custom";
  };
  emailMode.onchange = emailVisibility;
  emailVisibility();
  readers.set("errorNotificationEmail", () =>
    emailMode.value === "off" ? false : emailMode.value === "self" ? true : email.value.trim()
  );
  [
    ["addRosterToCal", "Eigenen Dienstplan übernehmen"],
    ["addRosterRequests", "Einsatzwünsche anzeigen"],
    ["addAbsences", "Abwesenheiten anzeigen"],
    ["oncallAsFree", "Rufbereitschaft als verfügbar markieren"],
    [
      "addTentativeRoster",
      "Vorläufige Dienste übernehmen",
      "Für Monate, deren Dienstplan noch nicht veröffentlicht ist: Deine Dienste aus der Teamübersicht erscheinen mit „Vorläufig:“ im Titel und mit Planzeiten aus der Legende. Nach der Veröffentlichung ersetzt der echte Dienstplan sie."
    ]
  ].forEach((args) => toggle(roster, ...args));
  [
    ["addEventsToCalendar", "Neue Termine hinzufügen"],
    ["modifyExistingEvents", "Geänderte Termine aktualisieren"],
    [
      "removeEventsFromCalendar",
      "Nicht mehr vorhandene Termine entfernen",
      "Betrifft nur Termine, die diese App für dich angelegt hat."
    ],
    [
      "removePastEventsFromCalendar",
      "Auch vergangene Termine entfernen",
      "Nur aktivieren, wenn du abgeschlossene Termine nicht behalten möchtest."
    ],
    ["onlyFutureEvents", "Nur zukünftige Termine importieren"],
    ["consolidateEvents", "Zusammenhängende Termine zusammenfassen"]
  ].forEach((args) => toggle(events, ...args));
  simple(
    events,
    "consolidateMaxGapMinutes",
    "Erlaubte Lücke beim Zusammenfassen (Minuten)",
    "number",
    "0 verbindet nur direkt angrenzende oder überlappende Termine."
  );
  toggle(
    advanced,
    "addRosterSinceStart",
    "Gesamte Dienstplan-Historie importieren",
    "Der erste Import kann länger dauern. Zum Nachtragen alter Dienste vorübergehend aktivieren."
  );
  toggle(advanced, "addCalToTitle", "Quellkalender im Termintitel nennen");
  simple(advanced, "overrideVisibility", "Sichtbarkeit der Termine", "text", undefined, [
    ["", "Wie in der Quelle"],
    ["default", "Kalender-Standard"],
    ["public", "Öffentlich"],
    ["private", "Privat"],
    ["confidential", "Vertraulich"]
  ]);
  simple(
    advanced,
    "defaultAllDayReminder",
    "Erinnerung für ganztägige Termine",
    "number",
    undefined,
    [
      [-1, "Keine Erinnerung"],
      [0, "Zu Tagesbeginn"],
      [30, "30 Minuten vorher"],
      [60, "1 Stunde vorher"],
      [1440, "1 Tag vorher"],
      [2880, "2 Tage vorher"],
      [10080, "1 Woche vorher"]
    ]
  );
  const groups = field(
    advanced,
    "Planungsgruppen",
    input("text", current.settings.rosterPlanningGroups.join(", ")),
    "Leer lassen: automatisch ermitteln. Mehrere Nummern mit Komma trennen."
  );
  groups.dataset.preference = "rosterPlanningGroups";
  const groupText = groups.value;
  readers.set("rosterPlanningGroups", () => {
    if (groups.value === groupText) return copy(current.settings.rosterPlanningGroups);
    const values = groups.value
      .split(",")
      .map((v) => v.trim())
      .filter(Boolean);
    if (!values.every((v) => /^\d+$/.test(v)))
      invalid(groups, "Planungsgruppen müssen Nummern sein, getrennt durch Kommas.");
    return values.map(Number);
  });
  renderTemplateEditor();
  simple(advanced, "rosterUrl", "Adresse des Dienstplan-Servers", "url");
  toggle(advanced, "showSkipMessage", "Unveränderte Termine im Protokoll anzeigen");
}

/**
 * Editor for the title and description templates. The same renderer as on the server
 * previews them with example values, and unknown placeholders are refused on saving.
 */
function renderTemplateEditor() {
  const box = $("templateSettings"),
    controls = {};
  let target = null;
  const fields = [
    ["rosterTitleTemplate", "Titel eigener Dienste", "Auch für vorläufige Dienste."],
    [
      "colleagueTitleTemplate",
      "Titel für Dienstpläne anderer Personen",
      "Für Quellen „Dienstplan einer anderen Person“."
    ],
    ["descriptionTemplate", "Beschreibung", "Für alle Dienst-Termine."]
  ];
  const unknown = (control) =>
    unknownTemplatePlaceholders_(control.value).map((name) => "{" + name + "}");
  const update = () => {
    const values = templateExampleValues_();
    const preview = $("templatePreview");
    preview.replaceChildren(
      element("span", "Vorschau mit Beispielwerten", "template-preview-label")
    );
    const problems = fields.filter(([name]) => unknown(controls[name]).length);
    if (problems.length) {
      problems.forEach(([name, title]) =>
        preview.append(
          element(
            "p",
            title + ": unbekannte Platzhalter " + unknown(controls[name]).join(", "),
            "template-warning"
          )
        )
      );
      return;
    }
    preview.append(
      element("strong", renderTitleTemplate_(controls.rosterTitleTemplate.value, values)),
      element("pre", renderTemplate_(controls.descriptionTemplate.value, values)),
      element(
        "small",
        "Dienstplan einer anderen Person: " +
          renderTitleTemplate_(controls.colleagueTitleTemplate.value, values)
      )
    );
  };
  fields.forEach(([name, title, help]) => {
    const control = name === "descriptionTemplate" ? element("textarea") : input("text");
    control.value = current.settings[name];
    control.spellcheck = false;
    control.dataset.preference = name;
    if (name === "descriptionTemplate") {
      control.rows = 10;
    }
    field(box, title, control, help);
    if (name === "descriptionTemplate") control.parentElement.classList.add("wide");
    control.addEventListener("focus", () => (target = control));
    control.addEventListener("input", update);
    controls[name] = control;
    readers.set(name, () => {
      control.setCustomValidity("");
      const names = unknown(control);
      if (names.length) invalid(control, "Unbekannte Platzhalter: " + names.join(", "));
      return control.value;
    });
  });
  templatePlaceholders.forEach(([name, help]) => {
    const chip = element("button", "{" + name + "}", "template-chip");
    chip.type = "button";
    chip.title = help;
    chip.setAttribute("aria-label", "{" + name + "} einfügen: " + help);
    // Keep the caret in the field the person was typing in.
    chip.addEventListener("mousedown", (event) => event.preventDefault());
    chip.onclick = () => {
      const control = target || controls.descriptionTemplate;
      const start = control.selectionStart ?? control.value.length,
        end = control.selectionEnd ?? start,
        text = "{" + name + "}";
      control.setRangeText(text, start, end, "end");
      control.focus();
      control.dispatchEvent(new Event("input", { bubbles: true }));
    };
    $("templateChips").append(chip);
  });
  const lines = $("templateCrewLines");
  [
    ["team", "Teampartner"],
    ["ablösung", "Ablösung"],
    ["übernahme", "Übernahme"]
  ].forEach(([name, title]) => {
    const button = element("button", "+ " + title, "secondary");
    button.type = "button";
    button.onclick = () => {
      const control = controls.descriptionTemplate,
        line = templateCrewLines[name];
      if (!control.value.includes("{" + name + "}"))
        control.value = control.value.replace(/\n*$/, "") + "\n" + line;
      control.dispatchEvent(new Event("input", { bubbles: true }));
    };
    lines.append(button);
  });
  $("resetTemplates").onclick = () => {
    fields.forEach(([name]) => {
      controls[name].value = templateDefaults[name];
      controls[name].dispatchEvent(new Event("input", { bubbles: true }));
    });
  };
  update();
}
