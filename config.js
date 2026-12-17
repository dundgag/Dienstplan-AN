/* Einstellungen für die Dienstplan-App.
   clientId:      OAuth-Client-ID aus der Google Cloud Console (siehe README, Schritt 2).
                  Leer lassen = App läuft im Demo-Modus.
   spreadsheetId: ID eurer Google-Tabelle (der lange Teil in der Adresse zwischen /d/ und /edit).
                  Leer lassen = die App fragt beim ersten Öffnen nach dem Link.
   Beides ist kein Geheimnis: Zugriff hat nur, wem die Tabelle in Google freigegeben ist. */
window.DP_CONFIG = {
  clientId: '',
  spreadsheetId: ''
};
