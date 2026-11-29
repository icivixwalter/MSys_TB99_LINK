---
titolo: Link dal catalogo TB99 (RicostruisciDaCatalogo)
menu: Link dal catalogo TB99
descrizione: ricostruzione dei collegamenti dalla query catalogo ed esito in Verifica_s (ex modulo Mdl01)
---
> **Cosa fa.** Per ogni riga di una query catalogo (in TB99: `Msys_TB99_LINK_Qry99_01_SELECT_Archivio`)
> controlla il database madre della tabella, ricrea il collegamento nel database in uso e scrive l'esito nella riga.
> Non mostra messaggi: le conferme e il riepilogo a video li fa chi chiama.

```
n = oDb.RicostruisciDaCatalogo(nomeQuery, [campoNome = "Name"], [campoPercorso = "DB_COMPLETO"], _
                               [campoTipo = "Type"], [campoEsito = "Verifica_s"], [campoProgetto = "COD_SUB_PROGETTO_s"])
```

Restituisce quanti collegamenti sono **OK**; `-1` se la query non esiste o c'e' un errore. Il riepilogo (totali per
esito e durata) e' in `UltimoReport`.

## I passi per ogni riga  (#11.01.03#)

1. `Type` diverso da 6 (non e' una tabella collegata) -> **NOT_REGISTERED**.
2. Percorso vuoto o senza unita' (es. manca `C:\`) -> **INVALID_PATH**.
3. Il file del database madre non esiste -> **MISSING**.
4. La tabella non c'e' nel database madre (`TabellaEsisteInDb`) -> **NOT_REGISTERED**.
5. `CollegaTabella` cancella il vecchio collegamento e lo ricrea -> **OK**; se non riesce (es. tabella locale
   con lo stesso nome) -> **NOT_REGISTERED**.

Poi (#11.01.04#) scrive l'esito nel campo `Verifica_s` e, se `COD_SUB_PROGETTO_s` e' vuoto, ci mette i primi
9 caratteri del nome della tabella (i codici gia' presenti non vengono toccati).

> [!ATTENZIONE] Gli esiti in `Verifica_s` sono letti anche dalla form di invio dei link
> (`Msys_TB99_LINK_FrmS06_INVIA_LINK`): una tabella con esito diverso da OK risulta `CATALOGO_NON_OK`.

## Da Access (con conferma e messaggi)

| Dove | Cosa richiama |
|---|---|
| form `Msys_TB99_LINK_FrmS01_ESPORTA_DATI_BACKUP`, pulsante di ricostruzione | `TB99_RicostruisciLink_pf` (modulo Mdl03) |
| form `Msys_TB99_LINK_FrmS02_IMPORTA_NOMI_OGGETTI` | `TB99_RicostruisciLink_pf` |
| macro `COLLEGA_Mcr01_Msys_TB99_LINK_ Mdl01_RICOSTRUICI_LINK_TABELLE` | `TB99_RicostruisciLink_pf()` |
| form S01, pulsante di cancellazione; macro `CANCELLA_Mcr01_MSys_TB99_UTIL_DeleteTuttiLinkTABLES` | `TB99_CancellaLink_pf` -> `CancellaCollegamenti` |

## Dal codice

```
Dim oDb As New MSys_TB12_Cls03_DATABASE, n As Long
oDb.LogDettagliato = True                         ' nel log anche una riga per ogni tabella
n = oDb.RicostruisciDaCatalogo("Msys_TB99_LINK_Qry99_01_SELECT_Archivio")
If n < 0 Then MsgBox oDb.UltimoErrore, vbCritical Else MsgBox oDb.UltimoReport, vbInformation
```

## Log

`<cartella del database>\Logs\MSys_TB12_Cls03_DATABASE_AAAA_MM_GG.txt`: una riga di INIZIO, una per ogni collegamento
ricreato, una di FINE con il riepilogo (con `LogDettagliato = True` anche l'esito di ogni riga del catalogo).

## Differenze rispetto al vecchio modulo Mdl01

- Il log non e' piu' un file per esecuzione (`..._TB99_Link_Rebuild_Log.txt`) ma il log giornaliero della classe.
- La tabella nel database madre si cerca tra le sue tabelle (`TableDefs`) aprendo il database in sola lettura.
- Gli esiti scritti nel catalogo sono gli stessi di prima.
