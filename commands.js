/* Deichblick Projektverlauf – läuft beim Senden einer Mail.
   Regel: Externe Empfänger + erkanntes Projekt  ->  pm@ ins BCC.
   Im Fenster beim Verfassen gewählt  ->  Projekt wird vorgemerkt, pm@ ins BCC.
   Im Fenster abgeschaltet, kein Projekt erkannt oder irgendein Fehler  ->  Mail geht ganz normal raus. */
var PV_CLIENT_ID = "36a25845-b33e-477a-aabc-dd17d2500731";
var PV_TENANT_ID = "c579b08f-a929-415e-879f-05ff3bfe38ee";
var PV_API = "https://automatisierung.deichserver.site/webhook/projekt-button/api";
var PV_PM = "pm@deichblick.com";
var pvPca = null;

function pvAsync(starter) {
  return new Promise(function (resolve, reject) {
    starter(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value); else reject(r.error);
    });
  });
}

function pvToken() {
  if (typeof msal === "undefined") return Promise.reject(new Error("keine Anmeldung möglich"));
  var start = pvPca ? Promise.resolve(pvPca) : msal.createNestablePublicClientApplication({
    auth: { clientId: PV_CLIENT_ID, authority: "https://login.microsoftonline.com/" + PV_TENANT_ID }
  });
  return start.then(function (pca) {
    pvPca = pca;
    return pca.acquireTokenSilent({ scopes: ["User.Read", "Mail.Read"] });
  }).then(function (r) { return r.accessToken; });
}

function pvApi(token, body) {
  return fetch(PV_API, {
    method: "POST",
    headers: { "Content-Type": "application/json", "Authorization": "Bearer " + token },
    body: JSON.stringify(body)
  }).then(function (res) { return res.json(); });
}

function pvRun() {
  if (typeof msal === "undefined" || typeof fetch === "undefined") return Promise.resolve();
  var item = Office.context.mailbox.item;
  var wahl = null;
  var empf = [];
  var betreff = "";

  var wahlLaden = (item.sessionData && item.sessionData.getAsync)
    ? pvAsync(function (cb) { item.sessionData.getAsync("pmWahl", cb); })
        .then(function (v) { try { wahl = JSON.parse(v); } catch (e) { wahl = null; } })
        .catch(function () { wahl = null; })
    : Promise.resolve();

  return wahlLaden.then(function () {
    if (wahl && wahl.modus === "aus") return null;
    return Promise.all([
      pvAsync(function (cb) { item.to.getAsync(cb); }),
      pvAsync(function (cb) { item.cc.getAsync(cb); }),
      pvAsync(function (cb) { item.bcc.getAsync(cb); }),
      pvAsync(function (cb) { item.subject.getAsync(cb); })
    ]).then(function (r) {
      empf = [].concat(r[0] || [], r[1] || [], r[2] || []).map(function (x) {
        return String((x && x.emailAddress) || "").toLowerCase();
      }).filter(function (x) { return !!x; });
      betreff = r[3] || "";
      var pmSchonDrin = empf.indexOf(PV_PM) >= 0;
      var extern = empf.some(function (x) { return x.slice(-15) !== "@deichblick.com"; });
      var ziel = (wahl && wahl.modus === "ziel" && wahl.ziel) ? wahl.ziel : null;
      if (!ziel && (pmSchonDrin || !extern)) return null;

      return pvToken().then(function (token) {
        if (ziel) {
          return pvApi(token, { aktion: "vormerken", subject: betreff, ziel: ziel }).then(function () { return !pmSchonDrin; });
        }
        return pvApi(token, {
          aktion: "vorschlag", subject: betreff, empfaenger: empf,
          conversationId: item.conversationId || ""
        }).then(function (j) { return !!(j && j.vorschlag); });
      }).then(function (bcc) {
        if (!bcc) return null;
        return pvAsync(function (cb) { item.bcc.addAsync([PV_PM], cb); });
      });
    });
  });
}

function onMessageSendHandler(event) {
  var fertig = false;
  function weiter() {
    if (fertig) return;
    fertig = true;
    event.completed({ allowEvent: true });
  }
  setTimeout(weiter, 20000);
  try {
    pvRun().then(weiter, weiter);
  } catch (e) {
    weiter();
  }
}

Office.onReady(function () {});
if (Office.actions && Office.actions.associate) {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
