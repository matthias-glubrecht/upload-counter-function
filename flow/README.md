# Variante C — Power-Automate-Cloud-Flow

Diese Variante ist die **einfachste** der drei Trigger-Varianten und eignet sich gut für den Workshop-Einstieg. Sie zeigt ausserdem schön, wie sich die Verantwortung verschiebt: Der Trigger weiss bereits, **wer** etwas hochgeladen hat — die Function muss daher kein ChangeLog mehr lesen.

## Architektur (kompakt)

```mermaid
flowchart LR
    LIB[(Bibliothek<br/>WorkshopUploads)] -- Datei erstellt --> FLOW[Power-Automate-Flow]
    FLOW -- POST userUpn, ... --> EP[Function: FlowEndpoint]
    EP -- inkrementiert --> LIST[(Liste<br/>UploadCounters)]
```

## Voraussetzungen

- Function App + `FlowEndpoint`-Function sind deployed.
- `FlowEndpoint`-Funktions-Schlüssel ist bekannt:
  ```pwsh
  az functionapp function keys list `
      --name <function-app-name> `
      --resource-group <rg> `
      --function-name FlowEndpoint
  ```
- Power-Automate-Lizenz auf dem genutzten Konto.

## Schritt-für-Schritt im Designer

1. **Make.Power-Automate öffnen** → *Create* → *Automated cloud flow*.
2. **Trigger auswählen:**
   - SharePoint → **„When a file is created (properties only)"**
   - **Site Address:** Workshop-Site
   - **Library Name:** `WorkshopUploads`
3. **Action hinzufügen:** *HTTP* → **HTTP**
   - **Method:** `POST`
   - **URI:** `https://<function-app>.azurewebsites.net/api/FlowEndpoint?code=<function-key>`
   - **Headers:** `Content-Type` = `application/json`
   - **Body:** (über *Insert dynamic value* aus Trigger-Outputs)
     ```json
     {
       "userUpn":         "@{triggerOutputs()?['body/Author/DisplayName']}",
       "userDisplayName": "@{triggerOutputs()?['body/Author/DisplayName']}",
       "uploadTime":      "@{triggerOutputs()?['body/Created']}"
     }
     ```
     > **Hinweis:** Als `userUpn` wird bewusst der **Anzeigename** (`Author/DisplayName`) verwendet, nicht `Author/Email`. Reine Cloud-/Gastkonten haben oft kein `mail`-Attribut — `Author/Email` wäre dann leer, und `FlowEndpoint` würde die Anfrage mit `BadRequest` ablehnen (Pflichtfeld `userUpn`). Der Anzeigename ist immer gefüllt. Das entspricht der Identitäts-Logik in `ProcessUpload`.
4. **Speichern → Testen** mit „Manually" → Datei in der Bibliothek hochladen → Run sollte grün durchlaufen → Counter in `UploadCounters` ist aktualisiert.

## Sicherheit

Der Function-Key liegt in der URL — das ist im Workshop-Kontext akzeptabel. Für Produktion würde man stattdessen:

- **Easy Auth (Microsoft Entra ID)** an der Function App aktivieren und im Flow eine HTTP-Action mit *Active Directory OAuth*-Authentifizierung verwenden, oder
- die Function hinter API Management mit zertifikat-basierter Auth schützen.

## Referenz: `flow-definition.json`

Im selben Ordner liegt eine exportierte Flow-Definition als Referenz — sie kann in Power Automate via *My flows* → *Import* → *Package (.json)* importiert und angepasst werden. Beim Import müssen die Connections (SharePoint) und der Function-URL/Key überschrieben werden.
