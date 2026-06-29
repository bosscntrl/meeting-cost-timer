// Konfigurationsseite für den konfigurierbaren Meeting-Tab.
// Teams ruft diese Seite auf, wenn die App zu einem Meeting hinzugefügt wird.
// Wir setzen die Inhalts-URL (index.html) und schalten den "Speichern"-Button frei.
// Keine Datenabfrage, keine Berechtigungen.

var BASE = "https://bosscntrl.github.io/meeting-cost-timer/";
var statusEl = document.getElementById("status");

var teams = window.microsoftTeams;
if (teams && teams.app && typeof teams.app.initialize === "function") {
  teams.app.initialize().then(function () {
    teams.pages.config.registerOnSaveHandler(function (saveEvent) {
      teams.pages.config.setConfig({
        contentUrl: BASE + "index.html",
        websiteUrl: BASE,
        suggestedDisplayName: "Cost Timer",
        entityId: "meetingCostTimer"
      }).then(function () {
        saveEvent.notifySuccess();
      }).catch(function () {
        saveEvent.notifyFailure("Konfiguration konnte nicht gespeichert werden.");
      });
    });

    // Sofort gültig: es gibt nichts auszuwählen -> "Speichern" wird aktiv.
    teams.pages.config.setValidityState(true);
    if (statusEl) statusEl.textContent = "Bereit. Klicke auf „Speichern“.";
  }).catch(function () {
    if (statusEl) statusEl.textContent = "Außerhalb von Teams geöffnet – hier gibt es nichts einzurichten.";
  });
} else {
  if (statusEl) statusEl.textContent = "Außerhalb von Teams geöffnet – hier gibt es nichts einzurichten.";
}
