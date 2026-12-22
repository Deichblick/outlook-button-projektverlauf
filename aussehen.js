/* Hell oder dunkel, wie im Deichblick OS: setzt data-theme an <html>, die Farben dazu stehen in stil.css.
   "auto" folgt Outlook, falls es seine Farben verrät, sonst dem Rechner. Outlook tut das laut Microsoft nicht
   verlässlich bei Add-ins, die auch beim Senden laufen, darum gibt es oben rechts den Knopf zum Umschalten.
   Wird im <head> geladen, damit das Fenster nicht erst hell aufblitzt. */
var Aussehen = (function () {
  var SCHLUESSEL = "pv:aussehen";
  var ARTEN = ["auto", "light", "dark"];
  var TEXT = { auto: "Automatisch", light: "Hell", dark: "Dunkel" };
  var ZEICHEN = {
    auto: '<circle cx="12" cy="12" r="8.5"/><path d="M12 3.5a8.5 8.5 0 0 1 0 17z" fill="currentColor"/>',
    light: '<circle cx="12" cy="12" r="4"/><path d="M12 3v2M12 19v2M3 12h2M19 12h2M5.6 5.6 7 7M17 17l1.4 1.4M5.6 18.4 7 17M17 7l1.4-1.4"/>',
    dark: '<path d="M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.5 10.5z"/>'
  };
  var system = window.matchMedia("(prefers-color-scheme: dark)");
  var outlookDunkel = null; /* null = Outlook verrät es nicht */
  var wahl = "auto";
  try { if (ARTEN.indexOf(localStorage.getItem(SCHLUESSEL)) >= 0) wahl = localStorage.getItem(SCHLUESSEL); } catch (e) { /* Speicher gesperrt: automatisch */ }

  function anwenden() {
    var dunkel = wahl === "auto" ? (outlookDunkel === null ? system.matches : outlookDunkel) : wahl === "dark";
    document.documentElement.setAttribute("data-theme", dunkel ? "dark" : "light");
  }

  function istDunkel(farbe) {
    var m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(farbe || ""));
    if (!m) return null;
    return 0.299 * parseInt(m[1], 16) + 0.587 * parseInt(m[2], 16) + 0.114 * parseInt(m[3], 16) < 128;
  }

  function ausOutlook(thema) {
    outlookDunkel = istDunkel(thema && thema.bodyBackgroundColor);
    anwenden();
  }

  /* Nach Office.onReady aufrufen; ein Fehler hier darf das Fenster nie aufhalten */
  function outlookFolgen() {
    try {
      if (!Office.context.requirements.isSetSupported("Mailbox", "1.14")) return;
      ausOutlook(Office.context.officeTheme);
      Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, function (e) {
        ausOutlook((e && e.officeTheme) || Office.context.officeTheme);
      });
    } catch (e) { /* dann gilt das Aussehen des Rechners */ }
  }

  function knopf(el) {
    function zeichnen() {
      var text = "Aussehen: " + TEXT[wahl];
      el.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + ZEICHEN[wahl] + "</svg>";
      el.title = text + " (klicken zum Wechseln)";
      el.setAttribute("aria-label", text);
    }
    el.onclick = function () {
      wahl = ARTEN[(ARTEN.indexOf(wahl) + 1) % ARTEN.length];
      try { localStorage.setItem(SCHLUESSEL, wahl); } catch (e) { /* gilt dann nur, bis das Fenster zugeht */ }
      anwenden();
      zeichnen();
    };
    zeichnen();
  }

  if (system.addEventListener) system.addEventListener("change", anwenden);
  anwenden();
  return { outlookFolgen: outlookFolgen, knopf: knopf };
})();
