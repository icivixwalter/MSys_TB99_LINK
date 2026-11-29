---
titolo: Classe DATABASE - i metodi
menu: Metodi
descrizione: connessione, lettura, scrittura, controlli, elenchi di query, transazioni, collegamenti
---
## Connessione  (#03#)

| Metodo | Cosa fa |
|---|---|
| `Apri([percorso], [solaLettura])` | senza percorso usa il database corrente; con percorso apre un `.mdb`/`.accdb` esterno |
| `GetDatabase()` | il database in uso (apre il corrente se serve) |
| `Chiudi` | chiude il database esterno |

## Lettura  (#04#) e scrittura  (#05#)

| Metodo | Cosa fa |
|---|---|
| `ApriRecordset(sql, [db], [tipo])` | recordset su SQL, tabella o query; `Nothing` in caso di errore |
| `ContaRecord(origine, [criterio])` | numero di record di una tabella o query (criterio = WHERE senza la parola WHERE); `-1` se errore |
| `ValoreSQL(sql, [valoreSeVuoto])` | primo campo del primo record (come `DLookup`, anche su database esterni) |
| `EseguiSQL(sql, [db])` | INSERT, UPDATE, DELETE, CREATE...; righe toccate in `RecordInteressati` |
| `EseguiQuery(nomeQuery, [usaDoCmd])` | esegue una query di comando salvata |

## Controlli  (#06#)

| Metodo | Cosa fa |
|---|---|
| `QueryEsiste(nome)` | `True` se la query esiste |
| `TabellaEsiste(nome)` | `True` se la tabella (locale o collegata) esiste |
| `CampoEsiste(tabella, campo)` | `True` se il campo esiste |
| `TabellaEsisteInDb(percorsoDb, tabella)` | **nuovo 1.1** - `True` se la tabella esiste in un **altro** database (aperto in sola lettura e richiuso) |

## Elenco di query  (#07#) e transazioni  (#08#)

| Metodo | Cosa fa |
|---|---|
| `AggiungiQuery elenco, nomeQuery, [descrizione]` | aggiunge una query all'elenco (crea la `Collection` se serve) |
| `EseguiElencoQuery(elenco, [mostraReport], [usaDoCmd])` | esegue le query dell'elenco nell'ordine; `True` se tutte riuscite; report in `UltimoReport` |
| `IniziaTransazione`, `ConfermaTransazione`, `AnnullaTransazione` | transazione sul database in uso |

## Collegamenti  (#09#)

| Metodo | Cosa fa |
|---|---|
| `CollegaTabella(percorsoDb, tabella, [nomeLocale])` | crea il collegamento; se c'e' gia' lo ricrea. Se esiste una tabella **locale** con lo stesso nome si ferma (`False`) |
| `RicollegaTabelle(nuovoPercorso, [filtroNome], [vecchioPercorso])` | punta a un nuovo database i collegamenti che corrispondono al filtro; restituisce quanti |
| `ElencoCollegamenti([filtroNome])` | `Collection` di testi "nome" + barra verticale + "percorso del database" |
| `CancellaCollegamenti([filtroNome = "*"])` | **nuovo 1.1** - cancella i collegamenti (le tabelle vere restano); restituisce quanti, `-1` se errore; riepilogo in `UltimoReport` |

## Manutenzione  (#10#)

| Metodo | Cosa fa |
|---|---|
| `CompattaDatabase(sorgente, destinazione)` | compatta un database **chiuso** in un nuovo file |

## Link dal catalogo  (#11#) - nuovo 1.1

Vedi la pagina [Link dal catalogo TB99](MSys_TB12_Cls03_DATABASE_HELP_02_CATALOGO_TB99.md).
