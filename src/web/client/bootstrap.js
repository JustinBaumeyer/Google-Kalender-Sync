function initialize() {
  return whileBusy(
    async () => {
      const [choices, state] = await Promise.all([call("getCalendarChoices"), call("getAppState")]);
      calendarChoices = choices;
      render(state);
      if (state.triggersRepairedAt && Date.now() - Date.parse(state.triggersRepairedAt) < 600000)
        message(
          "Die automatische Synchronisierung lief seit einiger Zeit nicht mehr und wurde beim Öffnen neu eingerichtet."
        );
    },
    (text) => message(text, true)
  );
}
$("themeChoice").value = savedTheme();
$("themeChoice").onchange = () => applyTheme($("themeChoice").value);
$("copyErrorReport").onclick = copyErrorReport;
$("annualYear").value = new Date().getFullYear() - 1;
annualRegions.forEach(([code, name]) => $("annualRegion").add(new Option(name, code)));
$("annualOpen").onclick = openAnnual;
$("annualOpenSettings").onclick = openAnnual;
$("annualClose").onclick = () => {
  $("annualPanel").hidden = true;
};
$("annualLoad").onclick = loadAnnualReport;
$("annualDownload").onclick = downloadAnnualCsv;
$("annualPrint").onclick = printAnnualReport;
window.addEventListener("beforeprint", expandAnnualForPrint);
window.addEventListener("afterprint", restoreAnnualAfterPrint);
$("annualFirstStation").oninput = markAnnualStationChanges;
$("annualSaveStations").onclick = saveAnnualStations;
$("annualDutyFilter").onchange = changeAnnualDutyFilter;
$("annualDutyPrevious").onclick = () => changeAnnualDutyPage(-1);
$("annualDutyNext").onclick = () => changeAnnualDutyPage(1);
$("annualAddHoliday").onclick = addAnnualHoliday;
$("annualNightStart").onchange = () => {
  if (annualReport) renderAnnualReport(annualReport);
};
["annualYear", "annualRegion", "annualFuture"].forEach(
  (id) => ($(id).onchange = annualOptionsChanged)
);
$("preferences").addEventListener("input", (event) => {
  if (event.target.setCustomValidity) event.target.setCustomValidity("");
  setDirty();
});
$("preferences").addEventListener("change", () => setDirty());
$("preferences").addEventListener("submit", (event) => {
  event.preventDefault();
  action("saveAppSettings", "Einstellungen gespeichert.");
});
// Which settings apply depends on the kinds of sources, also while they are edited.
["input", "change"].forEach((type) => $("sources").addEventListener(type, updateRosterVisibility));
new MutationObserver(updateRosterVisibility).observe($("sources"), { childList: true });
$("addSource").onclick = () => {
  addSource(["", ""], true);
  setDirty();
};
$("addDateRange").onclick = () => {
  addDateRange().focus();
  setDirty();
};
$("addRule").onclick = () => {
  addRule();
  setDirty();
};
$("editSettings").onclick = () => showSettings(true);
$("closeSettings").onclick = () => showSettings(false);
function editConnection(field = "employee") {
  $("connectionFields").hidden = false;
  $("connectionSummary").hidden = true;
  $("editConnection").hidden = true;
  $(field).focus();
}
$("editConnection").onclick = () => editConnection();
$("enterToken").onclick = () => {
  showSettings(true);
  showTab("roster");
  editConnection("token");
};
$("testConnection").onclick = () => diagnostic("test");
$("preview").onclick = () => diagnostic("preview");
$("dashboardPreview").onclick = () => diagnostic("preview");
$("dashboardSync").onclick = () => action("startSync", "Sync beendet.", true);
$("dashboardPause").onclick = () => action("stopSync", "Automatischer Sync pausiert.");
$("dashboardEnable").onclick = () => action("install", "Automatischer Sync aktiviert.", true);
$("repairTriggers").onclick = () => action("install", "Auslöser neu eingerichtet.");
$("sectionNav").onclick = (event) => {
  const tab = event.target.closest("[data-tab]");
  if (tab) showTab(tab.dataset.tab);
};
// Arrow keys move between the tabs, as in any tab list.
$("sectionNav").onkeydown = (event) => {
  if (event.key !== "ArrowRight" && event.key !== "ArrowLeft") return;
  const tabs = Array.from($("sectionNav").querySelectorAll("[data-tab]:not([hidden])")),
    index = tabs.findIndex((tab) => tab.dataset.tab === settingsTab),
    next = tabs[(index + (event.key === "ArrowRight" ? 1 : tabs.length - 1)) % tabs.length];
  showTab(next.dataset.tab);
  next.focus();
  event.preventDefault();
};
// Relative times ("vor 10 Minuten") age while the page stays open.
setInterval(() => {
  if (dashboardState && !document.hidden) renderStatus(dashboardState);
}, 60000);
$("manageAccess").onclick = openInvitations;
$("addInvite").onclick = () => {
  if (!$("inviteEmail").value || !$("inviteEmail").reportValidity()) return;
  updateInvitations(invitations.emails.concat($("inviteEmail").value));
};
$("migrationShortcut").onclick = openMigration;
$("openMigration").onclick = openMigration;
$("copyMigration").onclick = copyMigration;
$("importMigration").onclick = importMigration;
$("enable").onclick = () => action("install", "Automatischer Sync aktiviert.", true);
$("sync").onclick = () => action("startSync", "Sync beendet.", true);
$("stop").onclick = () => {
  if (!dirty || confirm("Synchronisierung pausieren und ungespeicherte Änderungen verwerfen?"))
    action("stopSync", "Automatischer Sync pausiert. Die Einstellungen bleiben gespeichert.");
};
$("disconnect").onclick = () => {
  if (
    confirm(
      "Deine gespeicherten Zugangsdaten und Einstellungen wirklich löschen? Bereits importierte Kalendertermine bleiben erhalten."
    )
  )
    action("disconnectApp", "Gespeicherte Daten gelöscht.");
};
window.addEventListener("beforeunload", (event) => {
  if (dirty) {
    event.preventDefault();
    event.returnValue = "";
  }
});
initialize();
