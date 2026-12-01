/**
 * The bar at the bottom of the settings is there when something waits to be saved or a
 * message has to be read, and gone otherwise.
 */
function updateSavebar() {
  const first = !!current && !current.hasSavedPreferences,
    calendars = !!current && !!current.needsCalendarSelection,
    unsaved = dirty || first || calendars;
  $("save").hidden = !unsaved;
  $("dirtyHint").hidden = !unsaved;
  $("dirtyHint").textContent = dirty
    ? "Änderungen noch nicht gespeichert."
    : first
      ? "Diese Einstellungen sind noch nicht gespeichert."
      : "Bitte speichern, damit die Kalenderauswahl übernommen wird.";
  $("savebar").hidden = !unsaved && !$("message").textContent;
}
function setDirty(value = true) {
  dirty = value;
  if (value && !$("message").classList.contains("error")) $("message").textContent = "";
  updateSavebar();
}
let messageTimer = 0;
function message(text, error = false) {
  clearTimeout(messageTimer);
  // A finished action is confirmed briefly; errors and running actions stay.
  if (text && !error && !/…$/.test(text))
    messageTimer = setTimeout(() => {
      if ($("message").textContent !== text) return;
      $("message").textContent = "";
      updateSavebar();
    }, 8000);
  $("message").textContent = $("preferences").hidden ? "" : text;
  $("globalMessage").textContent = $("preferences").hidden ? text : "";
  $("message").className = error ? "error" : "";
  $("globalMessage").className = error ? "flash error" : "flash";
  $("initialError").textContent = "";
  updateSavebar();
}
function busy(value) {
  ["settingsFields", "adminFields", "migrationFields", "annualFields"].forEach(
    (id) => ($(id).disabled = value)
  );
  document
    .querySelectorAll("#overview button, #closeSettings, #migrationShortcut, #repairTriggers")
    .forEach((button) => (button.disabled = value));
}
let settingsTab = "sources";
/**
 * Shows one area of the settings. An area that does not apply right now (no roster
 * among the sources) falls back to the sources.
 */
function showTab(name) {
  const tabs = Array.from($("sectionNav").querySelectorAll("[data-tab]"));
  if (!tabs.some((tab) => tab.dataset.tab === name && !tab.hidden)) name = "sources";
  settingsTab = name;
  tabs.forEach((tab) => {
    const selected = tab.dataset.tab === name;
    tab.setAttribute("aria-selected", String(selected));
    tab.tabIndex = selected ? 0 : -1;
  });
  // Not `hidden`: fields of the other areas still count when the settings are checked.
  document
    .querySelectorAll("#preferences [data-panel]")
    .forEach((panel) => panel.toggleAttribute("data-inactive", panel.dataset.panel !== name));
}
function showSettings(show) {
  $("preferences").hidden = !show;
  $("overview").hidden = show;
}
/** A run that was cut off by Google never reports its end; do not wait for it forever. */
function isActiveRun(progress) {
  return (
    !!progress &&
    progress.status === "running" &&
    (!progress.updatedAt || Date.now() - progress.updatedAt < 420000)
  );
}
function showProgress(progress) {
  if (!progress) return;
  // Neither an interrupted run nor a result from an earlier visit is current progress.
  const recent = !progress.updatedAt || Date.now() - progress.updatedAt < 600000;
  if (
    (progress.status === "running" && !isActiveRun(progress)) ||
    (progress.status === "complete" && !recent)
  ) {
    $("syncPanel").hidden = true;
    return;
  }
  if (progress.status === "paused" || progress.status === "failed") {
    // A failed run is reported by the status card; the progress bar only shows live work.
    progressEpoch++;
    clearTimeout(progressTimer);
    $("syncPanel").hidden = true;
    return;
  }
  $("syncPanel").hidden = false;
  $("syncPhase").textContent = progress.phase;
  if (progress.total > 0 && Number.isFinite(progress.completed)) {
    $("syncProgress").max = progress.total;
    $("syncProgress").value = progress.completed;
    $("syncCount").textContent =
      progress.status === "complete"
        ? "Alle Schritte abgeschlossen."
        : progress.completed + " von " + progress.total + " im aktuellen Schritt";
  } else {
    $("syncProgress").removeAttribute("value");
    $("syncCount").textContent =
      progress.status === "pending"
        ? "Der nächste Lauf ist geplant. Du kannst die Seite schließen."
        : "Bitte warten …";
  }
  if (progress.status === "complete") {
    progressEpoch++;
    clearTimeout(progressTimer);
    if (current) {
      current.pending = false;
      // Show the result at once; the full state follows with the next server answer.
      renderStatus(
        Object.assign({}, dashboardState || current, {
          pending: false,
          progress: progress,
          lastError: "",
          stalled: false,
          lastSync: new Date(progress.updatedAt || Date.now()).toISOString()
        })
      );
    }
  }
}
function pollProgress(epoch = progressEpoch) {
  clearTimeout(progressTimer);
  call("getSyncProgress")
    .then((progress) => {
      if (epoch !== progressEpoch) return;
      // A fresh request may still see the previous run before its handler starts.
      if (
        progress &&
        (!syncRequestActive || isActiveRun(progress) || progress.status === "pending")
      )
        showProgress(progress);
      if (!syncRequestActive && progress && ["complete", "failed"].includes(progress.status)) {
        const finishedEpoch = progressEpoch;
        call("getAppState")
          .then((state) => {
            if (finishedEpoch !== progressEpoch) return;
            if (!dirty) render(state);
            else {
              renderDashboard(state);
              current.pending = state.pending;
              current.enabled = state.enabled;
            }
          })
          .catch(() => {});
      }
      if (syncRequestActive || isActiveRun(progress) || (progress && progress.status === "pending"))
        progressTimer = setTimeout(
          () => pollProgress(epoch),
          progress && progress.status === "pending" ? 10000 : 2000
        );
    })
    .catch(() => {
      if (epoch === progressEpoch && (syncRequestActive || (current && current.pending)))
        progressTimer = setTimeout(() => pollProgress(epoch), 3000);
    });
}
