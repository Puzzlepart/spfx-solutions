# Pzl.Ext.Notification – Teams-varsling for driftsmeldinger og nyheter

Valgfritt tillegg til [Driftsmeldinger (Pzl.Part.Announcement)](../Pzl.Part.Announcement/README.md). En timer-trigget Azure Function sender varsler i Teams-aktivitetsfeeden (bjella) når

- en **nyhetsside** publiseres på et konfigurert område, og
- en **driftsmelding** blir aktiv og enten har et meldingsnivå som er satt opp under «Nivåer som alltid varsles» for området, eller har «Varsle i Teams» satt. Driftsmeldinger som allerede er *Løst*, varsles ikke, og
- en redaktør setter **«Varsle på nytt»** på en driftsmelding (ved vesentlige endringer, eller når saken er løst).

Tittelen i bjella sier hva slags varsel det er:

| Varsel | Tittel i bjella |
|---|---|
| Første varsel, status *Pågår* | «Driftsmelding: <tittel>» |
| Første varsel, status *Planlagt* | «Planlagt: <tittel>» |
| «Varsle på nytt», status *Løst* | «Løst: <tittel>» |
| «Varsle på nytt», ellers | «Oppdatert: <tittel>» |
| Nyhet | «<tittel>» |

Varslene respekterer **målgruppestyring**: har elementet målgrupper, varsles medlemmene i de gruppene. Ellers varsles standardgruppene for området. Klikk på et driftsmeldingsvarsel åpner en Teams-fane som viser intranettet, med detaljene for meldingen åpne. Klikk på et nyhetsvarsel åpner samme fane, og customizer-en **NotificationDeepLink** i SPFx-pakken til dette tillegget (se [steg 4](#steg-4-teams-appen)) sender brukeren rett til nyhetssiden. Stage view ble prøvd for nyheter og forkastet: artikkelen åpnet i et vindu uten intranettets navigasjon, og mobil støtter det ikke. Graph krever at lenkene er Teams-deep-linker, så fanen er enten varsel-appens egen fane (standard) eller en fane i intranettets egen Teams-app.

Lista og webdelen fungerer uten dette tillegget. Kolonnene tjenesten bruker (`PzlNotifyTeams` «Varsle i Teams», `PzlNotifyAgain` «Varsle på nytt» og `PzlNotifiedAt` «Varslet i Teams») legges til driftsmeldingslista med malen `Templates/AnnouncementFields.xml` i dette tillegget, se [steg 3](#steg-3-sharepoint).

Denne README-en handler om oppsett og drift av tjenesten. Hvordan de som skriver driftsmeldinger bruker varslingen i webdelen, står i [README for Driftsmeldinger](../Pzl.Part.Announcement/README.md#teams-notifications-in-the-dialogs), og i veiledningen på siden *Driftsmeldinger* som installasjonsskriptet oppretter på intranettet.

## Innhold

| Mappe | Hva |
|---|---|
| `src/`, `config/`, `sharepoint/` | SPFx-pakken `pzl-ext-notification.sppkg` med customizer-en **NotificationDeepLink** (videresending av nyhetsvarsler). |
| `function/` | Azure Function (TypeScript, Node 20+, Functions v4). Kjører hvert minutt. |
| `teams-app/` | Manifest-mal og ikoner for Teams-appen som eier varslene. |
| `scripts/` | `Install-Notification.ps1` (alt under i ett, se [Installer med skript](#installer-med-skript)), `Deploy-NotificationInfrastructure.ps1` (Azure-ressurser), `Grant-NotificationPermissions.ps1` (app-rettigheter), `New-NotificationTeamsApp.ps1` (Teams-app-pakke), `Publish-NotificationFunction.ps1` (bygg og deploy) og `Get-NotificationLog.ps1` (logg fra Application Insights). |
| `Templates/AnnouncementFields.xml` | PnP-mal som legger varslingskolonnene til driftsmeldingslista. |
| `Templates/NotificationConfig.xml` | PnP-mal for konfigurasjonslista `Varslingskonfigurasjon`. |
| `Templates/DeepLinkCustomAction.xml` | PnP-mal som registrerer **NotificationDeepLink** på ett område (ved tenant-distribusjon). |

## Slik virker det

```
Timer (1 min)
  └─ Les aktive rader i Varslingskonfigurasjon (CONFIG_SITE_URL)
       └─ Per område
            ├─ Driftsmeldinger: PzlStartDate <= nå, PzlEndDate >= nå, og enten
            │     • PzlNotifyAgain = ja (nytt varsel), eller
            │     • PzlNotifiedAt tom, PzlStatus ikke Løst, og (PzlSeverity i radens
            │       «Nivåer som alltid varsles» eller PzlNotifyTeams = ja),
            │       og ny siden varslingen startet for området (første varsel)
            │     → sett PzlNotifiedAt og PzlNotifyAgain = nei (claim) → send
            │     → ved feil: sett feltene tilbake
            └─ Nyheter: PromotedState = 2, FirstPublishedDate innen NEWS_LOOKBACK_DAYS
                  og etter at nyhetsvarslingen startet for området,
                  publisert (hovedversjon, godkjent), ikke registrert i Table Storage
                  → registrer i tabellen (claim) → send → ved feil: fjern raden
```

- **Det som lå der fra før, varsles ikke.** Første gang tjenesten kjører for et område uten `DRY_RUN`, lagrer den tidspunktet i tabellen `NotificationState` (radene `news-start` og `announcement-start`). Bare det som er nytt etter det varsles, så det å slå på tjenesten, eller å legge til et område senere, gir ingen varsler om nyhetene og driftsmeldingene som alt ligger der.
  - Nyheter: publisert etter starten.
  - Driftsmeldinger: opprettet etter starten, eller med startdato etter starten (en planlagt melding som blir aktiv senere). «Varsle på nytt» sender uansett.
  - En testkjøring (`DRY_RUN=true`) før starten viser det som ligger der med mottakerantall, og sier at det ikke blir varslet. For å teste selve sendingen må nyheten eller driftsmeldingen opprettes etter at `DRY_RUN` er slått av.

- Mottakere: `transitiveMembers` på gruppene via Graph, dedupliserte, uten deaktiverte kontoer og (som standard) uten gjester.
- Sending: `POST /teamwork/sendActivityNotificationToRecipients` i grupper på 100, med retry ved 429/5xx.
- Nyhetssider skrives aldri til. En feltoppdatering på en publisert side ville gitt en ny versjon og «upubliserte endringer», så sendt-status for sider ligger i Table Storage i Function-appens lagringskonto.
- Timer-triggere kjører som singleton, og claim-før-send gjør at overlappende kjøringer uansett ikke dobbeltsender.

## Forutsetninger

- Driftsmeldinger (Pzl.Part.Announcement) 2.0.0 eller nyere, med hovedmalen kjørt. Med eldre lister uten *Status* behandles alle driftsmeldinger som *Pågår*.
- Azure-abonnement, og rettigheter til å opprette ressurser og tildele app-roller i Entra (Global Administrator eller Privileged Role Administrator for steg 2).
- Verktøy: [Azure CLI](https://learn.microsoft.com/cli/azure/), [Azure Functions Core Tools](https://learn.microsoft.com/azure/azure-functions/functions-run-local) v4, PnP.PowerShell, Microsoft.Graph PowerShell. Node 20 eller 22 trengs bare når funksjonen bygges fra kildekoden, altså ikke med en release-pakke der funksjonen ligger ferdig bygget (se [steg 5](#steg-5-deploy-function-appen)).

## Installer med skript

`scripts/Install-Notification.ps1` gjør steg 1, 2, 4 og 5 under, pluss tilgangen per område fra steg 2, i én kjøring. Skriptet kan kjøres på nytt ved hver oppgradering og installerer ingen verktøy. SharePoint-delen (steg 3 og SPFx-pakken) gjøres med `Pzl.Part.Announcement/scripts/Install-Driftsmeldinger.ps1 -EnableTeamsNotifications`.

```powershell
.\scripts\Install-Notification.ps1 -TenantId <tenant-id> -SubscriptionId <abonnement> `
  -ResourceGroupName rg-intranet-notification -FunctionAppName func-intranet-notification `
  -StorageAccountName stintranetnotify01 -ConfigSiteUrl https://<tenant>.sharepoint.com `
  -AnnouncementSiteUrls https://<tenant>.sharepoint.com -NewsSiteUrls https://<tenant>.sharepoint.com/sites/nyheter `
  -AppName "<Intranett> varsler" -DeveloperName "<organisasjon>"
```

| Steg | Hva skriptet gjør |
|---|---|
| 1. Azure | Kjører `Deploy-NotificationInfrastructure.ps1`. Teams-app-ID-en, hvilken fane varslene åpner, `DRY_RUN` og listetitlene leses fra den eksisterende Function-appen og beholdes. `-DryRun On/Off` overstyrer. Nye installasjoner starter med `DRY_RUN=true`. |
| 2. Entra | Kjører `Grant-NotificationPermissions.ps1` med identitetens principal ID. |
| Tilgang per område | `Write` på `-AnnouncementSiteUrls` (standard: konfigurasjonsområdet), `Read` på konfigurasjonsområdet og `-NewsSiteUrls`. Eksisterende tilganger heves, men senkes aldri. Bruker PnP.PowerShell (lastet i økten, via `Import-PnPPowerShell` eller installert) med PP365-appen som standard `-ClientId`. |
| 4. Teams-appen | Bygger pakken med `New-NotificationTeamsApp.ps1` og laster den opp til organisasjonens appkatalog med Graph: ny app første gang, ny versjon (patch-nummeret økes) ved oppgradering. `-SkipTeamsAppUpload` bygger bare pakken. |
| 5. Funksjonen | Kjører `Publish-NotificationFunction.ps1`, som bygger funksjonen, eller legger ut den ferdig bygde fra en release-pakke. |

**Preflight.** Før noe opprettes eller endres, viser skriptet en oppsummering og spør om det skal fortsette:

- miljøet: tenant, Azure-konto, abonnement, Graph-konto og intranettområde
- hva hvert steg gjør: hvilke Azure-ressurser som finnes og hvilke som opprettes, `DRY_RUN`, app-rollene, tilgangen per område, Teams-appen og hvilken fane varslene åpner
- advarsler: ressursleverandører som ikke er registrert i abonnementet (sjekkes når noe skal opprettes), opptatt navn på lagringskontoen, ressursgruppe som mangler og ikoner som ikke finnes

Er ikke Azure CLI logget inn mot tenanten, kjører skriptet `az login --tenant <tenant-id>` selv. Med `-Force` stopper det i stedet.

`-PreflightOnly` viser oppsummeringen og stopper, og logger ikke inn i Microsoft Graph. `-Force` hopper over spørsmålet, for kjøring uten bruker. Svaret er nei som standard. Advarslene stopper ikke skriptet: en ressursleverandør som mangler, registreres av Azure CLI ved første bruk når kontoen har rettigheter på abonnementet. Med rettigheter bare på ressursgruppa må en eier av abonnementet kjøre `az provider register -n <navnerom>` først.

**Områder du ikke administrerer.** Å gi identiteten tilgang til et område krever at du er områdeadministrator der. På et område som nekter, legger skriptet kontoen din til som områdeadministrator, gir tilgangen og fjerner deg igjen. Det krever at rollen SharePoint Administrator eller Global Administrator er aktiv. Preflighten sier fra om dette før noe gjøres.

**Pålogging til Microsoft Graph.** Skriptet åpner et påloggingsvindu. Vinduet har uteblitt mens skriptet hang uten å svare på Ctrl+C: lukk da terminalen (ingenting er endret før preflighten er bekreftet). Vinduet er Windows-påloggingen (WAM), som Graph-modulen ikke lar deg slå av, og den trenger et terminalvindu å vise seg i. Prøv derfor først i et vanlig PowerShell-vindu, ikke en terminal inne i et annet program. Hjelper ikke det, kjør med `-GraphFromAzureCli`, som bruker påloggingen fra Azure CLI. Har den ikke tilgang til appkatalogen i Teams, bygger skriptet pakken, og du laster den opp for hånd. `-GraphDeviceCode` gir en kode å taste inn på microsoft.com/devicelogin, men mange tenanter sperrer den påloggingen. En økt som alt er logget inn mot tenanten med de nødvendige tilgangene, brukes uten ny pålogging.

**Har intranettet en egen Teams-app**, legg til `-TeamsDeepLinkAppId <intranett-appens ID> -TeamsDeepLinkEntityId <fanens entityId>`. Varslene åpner da fanen i den appen, se [steg 4](#steg-4-teams-appen). Verdiene beholdes ved senere kjøringer.

Skriptet holder varsel-appens ID og appen varslene åpner fra hverandre:

- Varsel-appens ID lagres i app-innstillingen `TEAMS_APP_MANIFEST_ID`, som bare skriptet leser, og hentes derfra ved neste kjøring.
- Finnes appen i appkatalogen fra før, laster skriptet bare opp en ny versjon når avsenderen i manifestet er varslingsidentiteten. Oppgir ikke Graph avsenderen, må navnet være likt `-AppName`.
- På en installasjon fra før denne innstillingen fantes, der varslene alt åpner en intranett-app, stopper skriptet og ber om `-TeamsAppId <varsel-appens ID>` én gang.

Roller: Owner (eller Contributor + User Access Administrator) på abonnementet, Global Administrator eller Privileged Role Administrator, Teams Administrator og SharePoint Administrator. Hvert steg kan hoppes over med `-Skip…`. For hånd gjenstår app setup policy i Teams admin center, radene i **Varslingskonfigurasjon** og testvarselet. Skriptet skriver dem ut til slutt.

## Steg 1: Azure-ressurser

`scripts/Deploy-NotificationInfrastructure.ps1` oppretter alt som trengs, idempotent (kan kjøres på nytt): ressursgruppe, user-assigned managed identity, lagringskonto, Application Insights, rolletildelinger for identiteten på lagringskontoen, Function-app på Flex Consumption (Node 22) med identitetsbasert tilgang til lagring, og app-innstillingene fra steg 5. Krever Azure CLI 2.70+ innlogget med rettigheter til å opprette ressurser og rolletildelinger.

```powershell
az login --tenant <tenant-id>
.\scripts\Deploy-NotificationInfrastructure.ps1 `
  -SubscriptionId <abonnement> `
  -ResourceGroupName rg-intranet-notification `
  -Location norwayeast `
  -FunctionAppName func-intranet-notification `
  -StorageAccountName stintranetnotify01 `
  -ConfigSiteUrl https://<tenant>.sharepoint.com
```

Standardregionen er Norway East. Regionen må støtte Flex Consumption (`az functionapp list-flexconsumption-locations`), og skriptet sjekker det før noe opprettes. Azure kan også avvise en region for abonnementet («The selected region is currently not accepting new customers», sett i West Europe). Velg da en annen med `-Location`, f.eks. `swedencentral`. Valgfrie parametere: `-TeamsDeepLinkAppId`, `-TeamsDeepLinkEntityId`, `-ConfigListTitle`, `-AnnouncementListTitle`, `-DryRun` (standard `$true`).

Scriptet skriver ut **client ID** og **principal ID** for identiteten til slutt. De brukes i de neste stegene.

## Steg 2: Rettigheter i Entra

Tjenesteidentiteten trenger disse applikasjonstillatelsene:

| Ressurs | Tillatelse | Brukes til |
|---|---|---|
| Microsoft Graph | `TeamsActivity.Send` | Sende aktivitetsvarsler |
| Microsoft Graph | `GroupMember.Read.All` | Finne medlemmer i mottakergruppene |
| Microsoft Graph | `Sites.Selected` | Kreves sammen med SharePoint-rollen under |
| SharePoint Online | `Sites.Selected` | Lese lister via SharePoint REST, skrive `PzlNotifiedAt` |

```powershell
.\scripts\Grant-NotificationPermissions.ps1 -TenantId <tenant-id> -ServicePrincipalObjectId <principal-id fra steg 1>
```

Deretter gis tilgang per område. Konfigurasjonsområdet trenger `Read`, hvert område med driftsmeldinger trenger `Write` (for `PzlNotifiedAt`), og områder med bare nyheter trenger `Read`:

```powershell
Connect-PnPOnline -Url https://<tenant>.sharepoint.com -Interactive -ClientId <pnp-client-id>
Grant-PnPAzureADAppSitePermission -AppId <MI_CLIENT> -DisplayName "Intranett-varsling" -Site https://<tenant>.sharepoint.com -Permissions Write
Grant-PnPAzureADAppSitePermission -AppId <MI_CLIENT> -DisplayName "Intranett-varsling" -Site https://<tenant>.sharepoint.com/sites/<annet-omraade> -Permissions Read
```

## Steg 3: SharePoint

Steg 1 til 3 under (og SPFx-pakken fra steg 4) kan gjøres med `Pzl.Part.Announcement/scripts/Install-Driftsmeldinger.ps1 -EnableTeamsNotifications`, se [README for Driftsmeldinger](../Pzl.Part.Announcement/README.md#with-the-install-script-new-installation-and-upgrade). Med `-EnableTeamsNotifications` får også siden *Driftsmeldinger* på intranettet en seksjon om varsling i Teams (se [Information page](../Pzl.Part.Announcement/README.md#information-page)). Radene i konfigurasjonslista og målgruppestyring gjøres for hånd.

1. Legg varslingskolonnene til driftsmeldingslista på hvert område tjenesten skal varsle fra. Malen bygger på innholdstypen fra hovedmalen, så kjør den etter `Announcement.xml`, og kjør den på nytt hver gang hovedmalen er kjørt på nytt:

   ```powershell
   Connect-PnPOnline -Url https://<tenant>.sharepoint.com -Interactive -ClientId <pnp-client-id>
   Invoke-PnPSiteTemplate -Path .\Templates\AnnouncementFields.xml
   ```

   Webdelen viser da «Varsle i Teams» i skjemaet for ny driftsmelding, og «Varsle i Teams», «Varsle på nytt» og «Varslet i Teams» under «Handlinger og varsling» i detaljdialogen, for brukere med redigeringsrett på lista. Se [README for Driftsmeldinger](../Pzl.Part.Announcement/README.md#teams-notifications-in-the-dialogs). Legg gjerne kolonnene til visningen av lista.

   Webdelen leser «Nivåer som alltid varsles» fra **Varslingskonfigurasjon** (se punkt 3) og viser «Varsle i Teams» som valgt og låst for disse nivåene, siden tjenesten varsler om dem uansett. Lista letes etter på området med driftsmeldingene og deretter på rotområdet. Ligger den et annet sted, settes «Område for varslingskonfigurasjon» i egenskapene til webdelen. Redaktørene må ha lesetilgang til lista.
2. Opprett konfigurasjonslista på området som skal eie konfigurasjonen (typisk rot- eller hub-området):

   ```powershell
   Connect-PnPOnline -Url https://<tenant>.sharepoint.com -Interactive -ClientId <pnp-client-id>
   Invoke-PnPSiteTemplate -Path .\Templates\NotificationConfig.xml
   ```

3. Legg inn én rad per område i **Varslingskonfigurasjon**:

   | Kolonne | Verdi |
   |---|---|
   | Tittel | Visningsnavn, brukes i loggen (og under varselet hvis områdets tittel ikke kan leses) |
   | Områdeadresse | Full URL til området |
   | Varsle nyheter | Ja/nei |
   | Varsle driftsmeldinger | Ja/nei |
   | Nivåer som alltid varsles | Meldingsnivåer som varsles uten at «Varsle i Teams» er satt på driftsmeldingen, typisk «Kritisk». Tom betyr at driftsmeldinger bare varsles når «Varsle i Teams» er satt. Verdiene tolkes uavhengig av språk, og 1.x-verdien «Varsel» betyr «Kritisk». |
   | Standard mottakergrupper | Objekt-ID for én eller flere Entra-grupper, én per linje. Brukes når elementet ikke har målgruppe. Skriv gjerne navnet på gruppa etter ID-en: tjenesten bruker bare ID-ene, og skjemaet for ny driftsmelding (Driftsmeldinger 2.3.0) viser navnet hvis gruppa ikke kan slås opp. Lim ikke inn lenker eller andre ID-er: alt som ser ut som en GUID, brukes som gruppe. |
   | Driftsmeldingsliste | Tom for standard (`Driftsmeldinger`), ellers tittel på lista |
   | Aktiv | Ja |

   Et område med egen mottakergruppe (for eksempel en lederportal) får en egen rad med den gruppa som standard. Bruk gruppa som gir tilgang til området. Ellers får noen varsler om nyheter de ikke kan åpne.

   Mangler kolonnen «Nivåer som alltid varsles», eller er den tom, varsles driftsmeldinger bare når «Varsle i Teams» er satt.

4. Aktiver målgruppestyring på Site Pages-biblioteket og driftsmeldingslista der målgrupper skal brukes. Uten målgruppestyring brukes alltid standardgruppene.

### Legge til et område senere

1. Gi tjenesteidentiteten tilgang til området: `Read` for bare nyheter, `Write` hvis området har egen driftsmeldingsliste. Client ID-en er `IdentityClientId` fra steg 1, og står også som `AZURE_CLIENT_ID` i Function-appens innstillinger.

   ```powershell
   Connect-PnPOnline -Url https://<tenant>.sharepoint.com -Interactive -ClientId <pnp-client-id> -Tenant <tenant-id>
   Grant-PnPAzureADAppSitePermission -AppId <MI_CLIENT> -DisplayName "Intranett-varsling" -Site https://<tenant>.sharepoint.com/sites/<omraade> -Permissions Read
   ```

   `Install-Notification.ps1` gjør det samme med `-NewsSiteUrls` og `-AnnouncementSiteUrls` (legg til `-SkipInfrastructure -SkipPermissions -SkipTeamsApp -SkipFunction` for bare dette steget).
2. Legg inn en rad for området i **Varslingskonfigurasjon**.

Uten tilgangen logger tjenesten `HTTP 403 … Attempted to perform an unauthorized operation` for raden hvert minutt, mens de andre områdene varsles som før. Nyheter og driftsmeldinger som lå på området før raden ble lagt til, varsles ikke.

## Steg 4: Teams-appen

Aktivitetsvarsler må sendes fra en Teams-app der `webApplicationInfo.id` er client ID til avsenderen. Intranett-appen som bruker SharePoint-SSO kan ikke endre det feltet, derfor en egen, minimal app.

1. Bygg pakken med `scripts/New-NotificationTeamsApp.ps1`. Den fyller inn malen i `teams-app/manifest.json` og zipper den med ikonene til `teams-app/dist/`:

   ```powershell
   .\scripts\New-NotificationTeamsApp.ps1 `
     -NotificationClientId <client-id fra steg 1> `
     -SiteUrl https://<tenant>.sharepoint.com `
     -AppName "Intranett-varsler" `
     -DeveloperName "<organisasjon>"
   ```

   Anbefalte verdier i produksjon:

   | Parameter | Anbefaling |
   |---|---|
   | `-AppName` | Intranettets navn pluss «varsler», f.eks. «Svaneposten varsler». Navnet vises i bjella og i applisten. |
   | `-DeveloperName` | Organisasjonen som eier intranettet, f.eks. kommunens navn. |
   | `-ColorIcon` / `-OutlineIcon` | Intranett-appens egne ikoner (192x192 farge, 32x32 transparent), så varslene får samme ikon som intranettet. |
   | `-AppId` | Ny GUID første gang. Ta vare på den og bruk samme ved oppdateringer. |
   | `-Version` | Øk ved hver opplasting, f.eks. 1.0.0, 1.0.1. |

   Tekstene i `activityTypes` i `teams-app/manifest.json` er det brukeren ser i bjella og kan tilpasses før bygging. Begge typene viser bare `{title}`: for driftsmeldinger setter tjenesten selv inn prefikset («Driftsmelding:», «Planlagt:», «Oppdatert:» eller «Løst:», se tabellen øverst), og for nyheter framgår typen av aktivitetstypens beskrivelse («Nyhet») og forhåndsvisningen. Linjen under varselet viser tittelen på området varselet kommer fra (områdets navn i SharePoint, lest fra `web/Title` ved hver kjøring). Kan ikke tittelen leses, brukes tittelen på konfigurasjonsraden i steg 3 i stedet.

2. Last opp zip-fila i Teams admin center (Teams apps > Manage apps > Upload new app).
3. Lag en **app setup policy** som installerer appen for mottakerne (uten å feste den i appfeltet), og tildel den til samme grupper som i konfigurasjonen. Start med en testgruppe.
4. Pek varslene på en Teams-fane. Graph godtar bare Teams-deep-linker som `webUrl`, så dette er påkrevd. Enklest er varsel-appens egen fane, som åpner intranettet:

   ```bash
   az functionapp config appsettings set -g <ressursgruppe> -n <function-app> --settings TEAMS_DEEPLINK_APP_ID=<Teams-app-ID fra punkt 1> TEAMS_DEEPLINK_ENTITY_ID=intranet
   ```

   Fanen i varsel-appen sender `{subEntityId}` videre til intranettet som `?driftsmelding=`. Webdelen leser `driftsmelding:<id>` og åpner detaljene for driftsmeldingen, så den må ligge på siden fanen åpner, normalt forsiden. Fra Driftsmeldinger 2.2.0 gjør banneret det samme. SharePoint laster ikke en webdel før den nærmer seg den synlige delen av siden. Ligger webdelen i høyre kolonne, havner den under de andre kolonnene på en liten skjerm, og brukeren ser ikke meldingen før hen scroller ned. Registrer da banneret på forsiden, så åpnes meldingen med en gang, se [Banner](../Pzl.Part.Announcement/README.md#banner-application-customizer). Er begge på siden, åpnes dialogen én gang. `page:<url>` (nyheter) håndteres ikke av webdelen eller banneret, men av customizer-en under.

   Videresendingen for nyheter gjøres av application customizer-en **NotificationDeepLink** (komponent-ID `1e8a8edf-84b4-4a5e-9fcc-5ec33e34a509`) i SPFx-pakken til dette tillegget, så den skjer før sideinnholdet lastes og uavhengig av hvilke webdeler siden har. Bygg pakken med `npm i` og `npm run package` i denne mappa (Node 22), og last opp `sharepoint/solution/pzl-ext-notification.sppkg` til appkatalogen. Customizer-en registreres som custom action på området når pakken legges til fra en områdesamlings-appkatalog. Er pakken distribuert for hele tenanten, kjør malen på området fanen åpner:

   ```powershell
   Connect-PnPOnline -Url https://<tenant>.sharepoint.com -Interactive -ClientId <pnp-client-id>
   Invoke-PnPSiteTemplate -Path .\Templates\DeepLinkCustomAction.xml
   ```

   Teams holder siden i live når brukeren klikker på et nytt varsel i aktivitetsfeeden, og sender siden en `load`-melding med fanens adresse i stedet for å laste den på nytt. Customizer-en (fra 1.0.1) lytter på meldingen og sender brukeren til nyhetssiden da også. Står brukeren på en annen side enn forsiden når et driftsmeldingsvarsel klikkes, sendes de til forsiden, der webdelen eller banneret åpner meldingen. Dette gjelder sider på området der customizer-en er registrert: har Teams sendt brukeren til en nyhet på et annet område, fanger ingen opp neste varsel før fanen lastes på nytt. Kjør derfor malen på hvert område som sender nyhetsvarsler, for eksempel en lederportal.

   Før customizer-en sender brukeren til en nyhet, spør den SharePoint om brukeren kan lese siden (fra 1.0.2). Har brukeren ikke tilgang, eller finnes ikke siden, blir brukeren stående og får en melding nederst i vinduet (fra 1.0.3; i 1.0.2 lå den øverst og dekket banneret med driftsmeldinger). Uten sjekken havnet fanen på `AccessDenied.aspx`. Den siden svarer ikke på `load`-meldingen fra Teams, så neste varsel hang i 10–20 sekunder, Teams meldte at appen hadde problemer, og fanen viste fortsatt siden brukeren ikke hadde tilgang til. Sjekken er ett kall til SharePoint, bare når et nyhetsvarsel åpnes. Svarer ikke SharePoint innen 5 sekunder, eller svarer uventet, åpnes nyheten som før.

   Sjekk med `Get-PnPCustomAction -Scope Site`. Customizer-en gjør ingenting på sider som åpnes uten `driftsmelding=page:`-parameteren. Bare samme-opprinnelse `.aspx`-stier godtas, og andre URL-parametere (som `app=portals` fra Teams-fanen) beholdes.

   **Har intranettet en egen Teams-app** med SharePoint-SSO, pek varslene dit i stedet. Det er anbefalt der den finnes, siden varsel-appen ikke garanterer stille pålogging på desktop og mobil:

   1. Legg `{subEntityId}` inn i fanens `contentUrl` i intranett-appens manifest, som URL-parameter `driftsmelding` på siden `dest` peker til. Har siden allerede parametere, legg den til med `%26` (URL-kodet `&`):

      ```text
      https://<tenant>.sharepoint.com/_layouts/15/teamslogon.aspx?spfx=true&dest=https%3A%2F%2F<tenant>.sharepoint.com%2F%3Fapp%3Dportals%26driftsmelding%3D{subEntityId}
      ```

   2. Øk versjonen, last opp manifestet som oppdatering, og la brukerne logge ut og inn av Teams under test (se punkt 5).
   3. Sett `TEAMS_DEEPLINK_APP_ID` til intranett-appens app-ID og `TEAMS_DEEPLINK_ENTITY_ID` til fanens `entityId`: med `-TeamsDeepLinkAppId` og `-TeamsDeepLinkEntityId` på `Install-Notification.ps1`, eller med `az functionapp config appsettings set` som over.

   Varsel-appen må uansett finnes og være installert for mottakerne: Graph krever at avsenderens identitet står i `webApplicationInfo.id` i appen varselet vises for, og intranett-appen må ha SharePoints app-ID der for SSO. `subPageId` fra Teams-konteksten når ikke fram til webdelen i fanen, så URL-parameteren er eneste pålitelige vei.

5. Ved oppdatering av manifestet (ny versjon lastet opp i admin center): Teams-klientene beholder den gamle app-definisjonen til de henter på nytt, som kan ta timer. Logg ut og inn av Teams for å tvinge det fram under test.

> **Managed identity som avsender** (`webApplicationInfo.id`) er verifisert med per-bruker-endepunktet i én tenant (november 2026). Test likevel tidlig med én mottaker.
>
> **Vent etter installasjon.** Graph svarer `403` «Ensure that the expected Teams app is installed» en stund etter at appen er installert for brukeren, også når `installedApps` viser den. I testen gikk det rundt 13 minutter fra installasjonen var synlig til varselet ble godtatt. Masse-endepunktet svarer `ok` i mellomtiden uten å levere.

## Steg 5: Deploy Function-appen

`scripts/Publish-NotificationFunction.ps1` bygger prosjektet, pakker det og deployer med Azure CLI zip-deploy, uten bygging i Azure. Azure Functions Core Tools trengs ikke.

**Ferdig bygget funksjon.** Ligger `function/notification-function.zip` i mappa og `function/src` ikke gjør det, legger skriptet ut den fila som den er. Da trengs verken Node eller npm. Slik er en release-pakke til en kunde satt sammen. Fila lages med `-PackageOnly`, som bygger pakken og skriver ut stien uten å legge den ut. `-PackagePath <zip>` legger ut en gitt pakke på samme måte.

```powershell
.\scripts\Publish-NotificationFunction.ps1 -ResourceGroupName rg-intranet-notification -FunctionAppName func-intranet-notification
```

App-innstillingene ble satt i steg 1, bortsett fra `TEAMS_DEEPLINK_APP_ID`, som settes i steg 4 når Teams-appen finnes. Endre innstillinger senere med `az functionapp config appsettings set`.

| Innstilling | Standard | Beskrivelse |
|---|---|---|
| `AZURE_CLIENT_ID` | | Client ID til managed identity (settes i steg 1) |
| `CONFIG_SITE_URL` | *(påkrevd)* | Område med konfigurasjonslista |
| `CONFIG_LIST_TITLE` | `Varslingskonfigurasjon` | Tittel på konfigurasjonslista |
| `ANNOUNCEMENT_LIST_TITLE` | `Driftsmeldinger` | Standard tittel på driftsmeldingslista |
| `NEWS_LOOKBACK_DAYS` | `7` | Hvor langt tilbake nye nyheter hentes, men aldri lenger tilbake enn til nyhetsvarslingen startet for området |
| `INCLUDE_GUESTS` | `false` | Ta med gjestebrukere som mottakere |
| `TEAMS_DEEPLINK_APP_ID` | *(påkrevd)* | Teams-app som varslene åpner: varsel-appen selv (steg 4) eller intranett-appen. Uten denne sendes ingenting, og loggen sier hvorfor. |
| `TEAMS_DEEPLINK_ENTITY_ID` | `intranet` | `entityId` for fanen i den appen. `intranet` er varsel-appens fane. |
| `TEAMS_NOTIFICATION_APP_ID` | *(tom)* | Sendes til Graph som `teamsAppId`. Trengs bare når en mottaker har flere Teams-apper med samme avsender-identitet (`409` «Found multiple applications with the same AAD App ID»). Prøv verdien med `&teamsAppId=` på test-endepunktet før den settes. |
| `TEAMS_APP_MANIFEST_ID` | *(settes av skriptet)* | Varsel-appens ID i manifestet. Leses bare av `Install-Notification.ps1`, ikke av tjenesten. |
| `STATE_STORAGE_ACCOUNT_NAME` | Function-appens konto | Lagringskonto for sendt-status for sider |
| `STATE_TABLE_NAME` | `NotificationState` | Tabellnavn |
| `TIMER_SCHEDULE` | `0 * * * * *` | NCRONTAB, hvert minutt |
| `DRY_RUN` | `false` | Logg hva som ville blitt sendt, uten å sende eller skrive |

Start med `DRY_RUN=true` og se i loggen at riktige elementer og mottakerantall plukkes opp. Det loggen viser i denne testkjøringen, blir ikke varslet når `DRY_RUN` slås av («Not notified when DRY_RUN is turned off»): bare det som kommer til etterpå. Flex Consumption har ingen logstream (`az webapp log tail` gir 404), så bruk `scripts/Get-NotificationLog.ps1`, som spør Application Insights, eller Invocations på funksjonen i portalen. Loggene kommer med ett til noen minutters forsinkelse.

```powershell
.\scripts\Get-NotificationLog.ps1 -ResourceGroupName rg-intranet-notification -FunctionAppName func-intranet-notification -Minutes 30
```

Sett så `DRY_RUN=false`.

## Steg 6: Test og pilot

Send først et testvarsel til én bruker med test-endepunktet i Function-appen. Det bruker Graphs per-bruker-endepunkt, som rapporterer leveringsfeil, i motsetning til masse-endepunktet timeren bruker:

```powershell
$key = az functionapp keys list -g rg-intranet-notification -n func-intranet-notification --query functionKeys.default -o tsv
$userId = az ad user show --id bruker@tenant.onmicrosoft.com --query id -o tsv
Invoke-RestMethod -Method Post -Uri "https://func-intranet-notification.azurewebsites.net/api/test-notification?userId=$userId&type=announcement" -Headers @{ 'x-functions-key' = $key } | ConvertTo-Json -Depth 6
```

Svaret inneholder `ok` og eventuell Graph-feil (`graphStatus` og `graphError`). `ConvertTo-Json` trengs for å se feilteksten, ellers viser PowerShell bare `@{error=}`. `403` betyr som regel at Teams-appen ikke er installert for brukeren ennå, eller at den nettopp ble det (se «Vent etter installasjon» i steg 4): vent på setup policy, eller legg til appen selv i Teams (Apper > Bygd for organisasjonen). Varselet skal dukke opp i bjella innen sekunder. `type=news` tester nyhetsvarianten. Legg til `&bulk=1` for å sende via masse-endepunktet, og `&teamsAppId=<id>` for å sende en Teams-app-ID til Graph (se `TEAMS_NOTIFICATION_APP_ID`). Et mislykket kall viser også hvilken app-ID, tenant og hvilke roller Graph-tokenet har (`token`). `&installationId=<id>` bruker brukerens installasjon av appen som emne i stedet for tekst og lenke (ID-en fra `GET /users/{id}/teamwork/installedApps`), for å skille feil i installasjonen fra feil i lenken.

> **Malparametere må stemme nøyaktig** med plassholderne i `templateText` i manifestet (`{title}`). Masse-endepunktet godtar ekstra parametere, men leverer da ingenting, uten feil. Per-bruker-endepunktet svarer «Incorrect template parameter arity». Endrer du `templateText`, må `templateParameters` i `announcements.ts`/`news.ts` endres tilsvarende.


1. Konfigurasjonsrad mot en testgruppe, setup policy mot samme gruppe.
2. Test variantene, med nyheter og driftsmeldinger opprettet etter at `DRY_RUN` ble slått av (det som lå der fra før, varsles ikke): nyhet, driftsmelding med et nivå fra «Nivåer som alltid varsles», driftsmelding med «Varsle i Teams», driftsmelding med status *Planlagt*, og «Varsle på nytt» på en driftsmelding som er satt til *Løst*.
3. Klikk varselet på desktop, web og mobil og se at riktig side/driftsmelding åpnes.
4. Sjekk at `PzlNotifiedAt` settes på driftsmeldingen og vises som «Varslet i Teams» under «Handlinger og varsling» i detaljdialogen (for en bruker med redigeringsrett på lista).
5. Bytt standardgruppe og setup policy til produksjonsgruppene.

## Lokal kjøring

Kopier `function/local.settings.json.example` til `local.settings.json`. Lokalt brukes `DefaultAzureCredential`, så enten `az login` med en bruker som har tilgangene (ikke anbefalt for app-roller) eller en app-registrering med `AZURE_TENANT_ID`, `AZURE_CLIENT_ID` og `AZURE_CLIENT_SECRET` som har fått de samme rollene som i steg 2. Sett `STATE_STORAGE_ACCOUNT_NAME` til en ekte lagringskonto, Azurite støtter ikke identitetsbasert tilgang. Kjør `npm start`.

## Kjente funn fra `npm audit`

`@azure/identity` (siste 4.x) avhenger av `@azure/msal-node` 6.x, som har et høyt funn (GHSA-xcx6-jx8p-x3h5, rettet i msal-node 7.1.0). Sårbarheten ligger i authorization code-flyten for interaktiv pålogging, som tjenesten ikke bruker: i Azure autentiserer den med managed identity, lokalt med client credentials. Ingen utgave av `@azure/identity` bruker msal-node 7 ennå, og å tvinge det inn via `overrides` er en ustøttet kombinasjon. Kjør `npm audit` før deploy og oppdater `@azure/identity` når en versjon med msal-node 7 finnes.

## Feilsøking

| Symptom | Sjekk |
|---|---|
| `RequestDisallowedByAzure` («not accepting new customers») i steg 1 | Azure tar ikke imot nye kunder i regionen for dette abonnementet. Kjør på nytt med en annen `-Location`. Ressursgruppa som alt er opprettet, kan beholdes |
| `AppendPoliciesFieldsExist` for `Microsoft.Web/sites/httpsOnly` i steg 1 | En Azure-policy legger til krav om HTTPS, og forespørselen sa noe annet. Skriptet oppretter Function-appen med `--https-only true` fra og med denne rettingen. Kjør skriptet på nytt: ressursene som alt er opprettet, beholdes |
| `401`/`403` fra SharePoint | App-rollen `Sites.Selected` på **SharePoint Online** (ikke bare Graph), og `Grant-PnPAzureADAppSitePermission` på riktig område med riktig nivå |
| `403` fra `transitiveMembers` | `GroupMember.Read.All` tildelt, og at admin consent er gitt (scriptet tildeler app-roller direkte, consent er implisitt) |
| `400` «Invalid 'webUrl' specified» fra `sendActivityNotificationToRecipients` | `TEAMS_DEEPLINK_APP_ID` mangler eller er ikke en Teams-app-ID. Lenken må være `https://teams.microsoft.com/l/...` |
| `400`/`403` ellers fra `sendActivityNotificationToRecipients` | `TeamsActivity.Send`, at Teams-appen er installert for mottakeren (setup policy), og at `webApplicationInfo.id` i manifestet er client ID til identiteten som sender |
| `403` «App is blocked by app permission policy» når appen installeres for en bruker | Appen er ikke tilgjengelig for brukeren. Sett «Tilgjengelig til» på appsiden i Teams admin center (fanen Users and groups), eller tillat egendefinerte apper i tillatelsespolicyen som gjelder brukeren |
| `409` «Found multiple applications with the same AAD App ID» | Mottakeren har flere Teams-apper med avsender-identiteten i `webApplicationInfo.id`, typisk en eldre eller personlig opplastet utgave av varsel-appen. Fjern den gamle appen hos mottakeren (Teams > Apper > Administrer appene dine), eller sett `TEAMS_NOTIFICATION_APP_ID` |
| Klikk på et varsel gir «Du trenger tilgang», og neste varsel henger og viser samme side | Brukeren fikk et nyhetsvarsel fra et område hen ikke har tilgang til. Teams åpner det øverste varselet i aktivitetsfeeden av seg selv. Oppgrader til 1.0.2, som blir stående på forsiden og viser en melding. Sett mottakergruppa for området til gruppa som gir tilgang til det |
| Klikk på varselet gir «Finner ikke denne appen» | Teams-klienten har ikke fått med seg at appen er installert, selv om varselet kom fram. Åpne appen fra Apper i Teams og velg Legg til, eller logg ut og inn. Deretter åpner lenken fanen |
| Ingen mottakere | Gruppe-ID-ene i konfigurasjonen, og at gruppa har medlemmer som ikke er deaktivert/gjester |
| Loggen sier «Sent … to N recipients», men ingenting i bjella | Appen var ikke installert for mottakeren da det ble sendt (setup policy tar tid), eller `templateParameters` matcher ikke `templateText`. Send et testvarsel med `/api/test-notification` til én bruker for å få feilen. |
| Nyheter varsles ikke | `PromotedState = 2`, publisert hovedversjon, innenfor `NEWS_LOOKBACK_DAYS`, publisert etter at nyhetsvarslingen startet for området (raden `news-start` i tabellen `NotificationState`), og ikke allerede en rad i tabellen |
| Driftsmeldinger varsles ikke | Startdato passert, sluttdato ikke passert, `PzlNotifiedAt` tom, status ikke *Løst*, nivå/«Varsle i Teams», og opprettet eller aktiv etter at varslingen startet for området (raden `announcement-start` i tabellen `NotificationState`; loggen teller dem som «from before the notifications started»). For nytt varsel: «Varsle på nytt» satt (kolonnen fra `AnnouncementFields.xml`) |
| «Varsle på nytt» ga ikke noe varsel | Meldingen må fortsatt være aktiv når tjenesten kjører (hvert minutt). «Avslutt melding» i webdelen setter sluttdatoen til nå, så en melding som avsluttes før varselet er sendt, varsles ikke. Vent til «Varslet i Teams» har fått nytt tidspunkt før meldingen avsluttes |
| Forhåndsvisningen i varselet viser tegnkoder som `&#58;` | Function-appen er eldre enn rettingen for rik tekst. Publiser den på nytt med `Publish-NotificationFunction.ps1` |
| Dobbelt varsel | Viva Connections kan også varsle om nyheter. Skru av det ene. |
