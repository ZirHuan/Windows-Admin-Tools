# Inventory - Invoke-ServerInventory.ps1 v1.0.0

En **read-only** första genomgång av Windows-servrar (2016 och nyare): vad som finns, hur
patchat det är, vilka tjänster som körs och i vilken version, och vilka fel loggarna visar.
Resultatet är en mapp med en `REPORT.md` plus CSV/JSON som är gjord för att lämnas vidare
till Claude (eller en människa) för en djupare uppföljning. Ingenting ändrar tillstånd.

## Vad som körs mot vad

| Läge | Mål |
|------|-----|
| `-ComputerName` angivet | De servrarna |
| Domänansluten, inget `-ComputerName` | Alla **aktiverade** datorobjekt i AD med OS `Windows Server*` som loggat in senaste `-InactiveDays` (90). Inaktiva rapporteras men skannas inte. |
| Ej domänansluten | Bara den lokala maskinen |

Fjärrinsamling sker över WinRM (`Invoke-Command`, parallellt med `-ThrottleLimit`, 16).
Den lokala maskinen samlas in direkt utan WinRM.

## Sektioner (hoppa över med `-Skip`)

| Sektion | Innehåll |
|---------|----------|
| (alltid) | OS, build + UBR, upptid, hårdvara, ledigt diskutrymme |
| AD | Domän/skog, DC:er, FSMO, replikeringsfel, alla datorobjekt: OS, senaste inloggning, inaktiva, OS utan support |
| UPDATES | Installerade KB, ålder på senaste patch, väntande omstart, WSUS/WU-policy, misslyckade uppdateringar senaste 30 d |
| SERVICES | Alla tjänster: status, starttyp, konto, binär + filversion (svchost-tjänster löses till sin ServiceDll). Flaggar automatiska tjänster som är stoppade (trigger-start och kända ofarliga undantas), ociterade sökvägar, tjänster som kör som användarkonto |
| SOFTWARE | Installerade program från Uninstall-nycklarna (aldrig `Win32_Product`) |
| FEATURES | Installerade roller/funktioner |
| EVENTS | System + Application, Critical/Error senaste `-EventHoursBack` (72) h, grupperat per källa/ID. Kända viktiga händelser märks: oväntad omstart, bugcheck, disk/NTFS, WHEA, tjänstekrascher, uppdateringsfel, Netlogon/Kerberos, GPO, tid |
| DEFENDER | Defender-status och signaturålder |
| CERTS | Certifikat i LocalMachine\My som går ut inom 30 d / redan gått ut |

## Användning

```powershell
# Domänansluten: alla aktiva servrar i AD
.\Invoke-ServerInventory.ps1

# Utvalda servrar med annat konto
.\Invoke-ServerInventory.ps1 -ComputerName SRV01,SRV02 -Credential (Get-Credential)

# En OU, utan programlista, en veckas loggar, semikolon för svensk Excel
.\Invoke-ServerInventory.ps1 -SearchBase 'OU=Servers,DC=contoso,DC=local' -Skip SOFTWARE -EventHoursBack 168 -CsvDelimiter ';'
```

Krav: PowerShell 5.1+ på maskinen som kör; WinRM + lokal admin på målen; RSAT
`ActiveDirectory`-modulen för AD-sektionen (saknas den rapporteras det som UNVERIFIED).

## Utdata

`C:\Logs\ServerInventory\<yyyyMMdd-HHmmss>\`

| Fil | Innehåll |
|-----|----------|
| `REPORT.md` | Börja här: översikt, fynd per allvarlighetsgrad, servertabell, AD, topp-händelser |
| `findings.csv` | Alla fynd: Severity, Target, Section, Code, Message |
| `servers.csv` | En rad per server |
| `services.csv`, `software.csv`, `hotfixes.csv`, `events.csv`, `features.csv` | Detaljer per server |
| `ad-computers.csv`, `ad-dcs.csv` | AD-datorobjekt och domänkontrollanter |
| `raw\<server>.json` | Allt som samlats in från servern |

Allvarlighetsgrad: **FAIL > WARN > UNVERIFIED > INFO**. UNVERIFIED betyder att en kontroll
inte kunde köras - det räknas aldrig som "OK".

## Avgränsning

Det här är en lätt första genomgång. För en fullständig domängranskning (replikering, DNS,
LDAPS/CA, privilegierade konton, LAPS, delegering) kör
`DomainScanner\Invoke-DomainHealthAudit.ps1`. Patchåldern bygger på senaste KB i
`Get-HotFix` och bevisar inte att senaste kumulativa uppdatering finns - jämför Build.UBR
med Microsofts aktuella release för OS:et.
