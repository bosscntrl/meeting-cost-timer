// Meeting Cost Timer - reines Vanilla-JS, kein Build, kein Backend, keine Telemetrie.
//
// Funktioniert in drei Kontexten:
//   1. Im Teams-Meeting (Seitenpanel / Bühne)  -> "In-Meeting"-Modus
//   2. Als Meeting-Chat-/Detail-Tab            -> "Meeting"-Modus
//   3. Als persönlicher Tab oder normale Seite -> Fallback-Modus
//
// Datenschutz: Die App liest NIEMALS Namen, E-Mails, Identitäten, Chat,
// Aufzeichnungen oder eine Teilnehmerliste. Teams stellt clientseitig auch
// gar keine Teilnehmer-ANZAHL bereit (das ginge nur über einen Bot-Backend
// mit Lese-Rechten auf Teilnehmer-Identitäten - das wollen wir bewusst nicht).
// Deshalb wird die Teilnehmerzahl manuell eingegeben.

// --- DOM-Referenzen ---
var rateInput = document.getElementById("rate");
var peopleInput = document.getElementById("people");
var costEl = document.getElementById("cost");
var elapsedEl = document.getElementById("elapsed");
var startStopBtn = document.getElementById("startStop");
var resetBtn = document.getElementById("reset");
var modeEl = document.getElementById("mode");
var peopleHintEl = document.getElementById("peopleHint");

// --- Zustand ---
var running = false;
var startTime = 0; // Zeitpunkt des (Wieder-)Starts in ms
var accumulatedMs = 0; // bereits gelaufene Zeit vor dem letzten Start
var tickId = null;

// Währungsformat (de-DE, z.B. "1.234,56 €")
var euro = new Intl.NumberFormat("de-DE", {
  style: "currency",
  currency: "EUR",
});

// Kernberechnung: Kosten = Rate (€/h) * Teilnehmer * Zeit (h)
function calcCost(rate, people, elapsedMs) {
  var hours = elapsedMs / 3600000; // ms -> Stunden
  return rate * people * hours;
}

// Aktuell verstrichene Zeit in ms
function currentElapsedMs() {
  return accumulatedMs + (running ? Date.now() - startTime : 0);
}

// Zeit als HH:MM:SS formatieren
function formatTime(ms) {
  var totalSec = Math.floor(ms / 1000);
  var h = String(Math.floor(totalSec / 3600)).padStart(2, "0");
  var m = String(Math.floor((totalSec % 3600) / 60)).padStart(2, "0");
  var s = String(totalSec % 60).padStart(2, "0");
  return h + ":" + m + ":" + s;
}

// Anzeige aktualisieren
function render() {
  var elapsedMs = currentElapsedMs();
  var rate = parseFloat(rateInput.value) || 0;
  var people = parseInt(peopleInput.value, 10) || 0;
  costEl.textContent = euro.format(calcCost(rate, people, elapsedMs));
  elapsedEl.textContent = formatTime(elapsedMs);
}

// Timer-Schleife (alle 200 ms aktualisieren -> flüssig, aber sparsam)
function startTicking() {
  tickId = setInterval(render, 200);
}
function stopTicking() {
  clearInterval(tickId);
  tickId = null;
}

// Start/Stop umschalten
function toggle() {
  if (running) {
    accumulatedMs = currentElapsedMs();
    running = false;
    stopTicking();
    startStopBtn.textContent = "Start";
    startStopBtn.classList.remove("running");
  } else {
    startTime = Date.now();
    running = true;
    startTicking();
    startStopBtn.textContent = "Stop";
    startStopBtn.classList.add("running");
  }
  render();
}

// Zurücksetzen
function reset() {
  running = false;
  stopTicking();
  accumulatedMs = 0;
  startTime = 0;
  startStopBtn.textContent = "Start";
  startStopBtn.classList.remove("running");
  render();
}

// Stundensatz transparent lokal merken (nur localStorage, nichts verlässt das Gerät).
var RATE_KEY = "mct.rate";
function loadRate() {
  try {
    var v = window.localStorage.getItem(RATE_KEY);
    if (v !== null && v !== "") rateInput.value = v;
  } catch (e) { /* localStorage evtl. gesperrt -> egal */ }
}
function saveRate() {
  try { window.localStorage.setItem(RATE_KEY, rateInput.value); } catch (e) { /* egal */ }
}

// --- Teams-Kontext clientseitig erkennen (ohne jegliche Lese-Berechtigungen) ---
// Setzt nur die Anzeige/Hinweise je nach Oberfläche. Keine Datenabfrage.
function applyMode(label, cssClass, hintText) {
  if (modeEl) {
    modeEl.textContent = label;
    modeEl.className = "mode " + cssClass;
  }
  if (hintText && peopleHintEl) {
    peopleHintEl.firstChild.nodeValue = hintText + " ";
  }
}

function initTeams() {
  var teams = window.microsoftTeams;
  if (!teams || !teams.app || typeof teams.app.initialize !== "function") {
    return; // Nicht in Teams gehostet -> Fallback-Modus, App läuft normal weiter.
  }
  teams.app.initialize().then(function () {
    return teams.app.getContext();
  }).then(function (ctx) {
    var frame = ctx && ctx.page ? ctx.page.frameContext : undefined;
    var inMeeting = !!(ctx && ctx.meeting && ctx.meeting.id);

    if (frame === "sidePanel" || frame === "meetingStage") {
      // Live im laufenden Meeting (Seitenpanel oder Bühne)
      applyMode(
        frame === "meetingStage" ? "Meeting-Bühne" : "Im Meeting",
        "mode--meeting",
        "Stundensatz eingeben - der Timer läuft live mit. Teilnehmerzahl bitte manuell setzen (Datenschutz)."
      );
      document.body.classList.add("in-meeting");
    } else if (inMeeting || frame === "content") {
      // Meeting-Chat-/Detail-Tab oder generischer Tab-Inhalt
      applyMode(inMeeting ? "Meeting-Tab" : "Tab", "mode--meeting");
    } else {
      applyMode("Persönlicher Tab", "mode--personal");
    }

    // Optional: an Teams-Theme (dunkel/hell/kontrast) anpassen - rein kosmetisch.
    if (ctx && ctx.app && ctx.app.theme) applyTheme(ctx.app.theme);
    if (teams.app.registerOnThemeChangeHandler) {
      teams.app.registerOnThemeChangeHandler(applyTheme);
    }
  }).catch(function () {
    /* Kontext nicht verfügbar -> Fallback-Modus, kein Problem. */
  });
}

function applyTheme(theme) {
  document.body.setAttribute("data-theme", theme || "default");
}

// --- Events ---
startStopBtn.addEventListener("click", toggle);
resetBtn.addEventListener("click", reset);
rateInput.addEventListener("input", function () { saveRate(); render(); });
peopleInput.addEventListener("input", render);

// Initialisierung
loadRate();
render();
initTeams();

// Für Tests exportieren (nur in Node/Test-Umgebung vorhanden)
if (typeof module !== "undefined" && module.exports) {
  module.exports = { calcCost: calcCost, formatTime: formatTime };
}
