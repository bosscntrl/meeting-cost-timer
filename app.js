// Meeting Cost Timer - reines Vanilla-JS, kein Build, kein Backend.

// Teams SDK initialisieren (schlaegt ausserhalb von Teams still fehl -> App
// funktioniert trotzdem als normale Webseite zum lokalen Testen).
if (typeof window !== "undefined" && window.microsoftTeams) {
  microsoftTeams.app.initialize().catch(function () {
    /* Nicht in Teams gehostet - ignorieren. */
  });
}

// --- DOM-Referenzen ---
var rateInput = document.getElementById("rate");
var peopleInput = document.getElementById("people");
var costEl = document.getElementById("cost");
var elapsedEl = document.getElementById("elapsed");
var startStopBtn = document.getElementById("startStop");
var resetBtn = document.getElementById("reset");

// --- Zustand ---
var running = false;
var startTime = 0; // Zeitpunkt des (Wieder-)Starts in ms
var accumulatedMs = 0; // bereits gelaufene Zeit vor dem letzten Start
var tickId = null;

// Waehrungsformat (de-DE, z.B. "1.234,56 EUR")
var euro = new Intl.NumberFormat("de-DE", {
  style: "currency",
  currency: "EUR",
});

// Kernberechnung: Kosten = Rate (EUR/h) * Teilnehmer * Zeit (h)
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

// Timer-Schleife (alle 200 ms aktualisieren -> fluessig, aber sparsam)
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
    // Stoppen: gelaufene Zeit sichern
    accumulatedMs = currentElapsedMs();
    running = false;
    stopTicking();
    startStopBtn.textContent = "Start";
    startStopBtn.classList.remove("running");
  } else {
    // Starten
    startTime = Date.now();
    running = true;
    startTicking();
    startStopBtn.textContent = "Stop";
    startStopBtn.classList.add("running");
  }
  render();
}

// Zuruecksetzen
function reset() {
  running = false;
  stopTicking();
  accumulatedMs = 0;
  startTime = 0;
  startStopBtn.textContent = "Start";
  startStopBtn.classList.remove("running");
  render();
}

// --- Events ---
startStopBtn.addEventListener("click", toggle);
resetBtn.addEventListener("click", reset);
// Bei geaenderten Eingaben sofort neu rechnen
rateInput.addEventListener("input", render);
peopleInput.addEventListener("input", render);

// Initiale Anzeige
render();

// Fuer Tests exportieren (nur in Node/Test-Umgebung vorhanden)
if (typeof module !== "undefined" && module.exports) {
  module.exports = { calcCost: calcCost, formatTime: formatTime };
}
