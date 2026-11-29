---
titolo: Classe DATABASE - cosa fa
menu: Indice
descrizione: database corrente o esterno con DAO: recordset, SQL, query, transazioni, tabelle collegate e link dal catalogo TB99
guida: Guida della classe MSys_TB12_Cls03_DATABASE
sottotitolo: Modulo di classe <b>MSys_TB12_Cls03_DATABASE</b> - mini-progetto TB12 - <a href="../../INDICE_MODULE.html" style="color:#fff">tutte le classi</a>
versione: 1.1 del 22/11/2026 (1.0 del 15/11/2026)
---
> **A cosa serve.** Lavora sul **database corrente** o su un **database esterno** con DAO: recordset, conteggi,
> SQL di comando, query salvate (singole o in elenco), controlli di esistenza, transazioni, **tabelle collegate**,
> compattazione. Dalla versione 1.1 contiene anche il **motore di ricostruzione dei link dal catalogo TB99**,
> che prima era nel modulo `Msys_TB99_LINK_ Mdl01_RICOSTRUICI_LINK_TABELLE` (cancellato il 22/11/2026).
> Sostituisce anche `Msys_TB12_FILES_CLASSE_clsDatabase` e `Msys_TB12_FILES_CLASSE_ClsManager`.

## Database corrente o esterno

- Senza fare nulla la classe lavora sul **database corrente**.
- `Apri "C:\...\altro.mdb"` la fa lavorare su un database esterno (anche in sola lettura); `Chiudi` lo chiude.
  Alla fine (`Set oDb = Nothing`) il database esterno si chiude da solo e una transazione rimasta aperta viene annullata.

## Proprieta'

| Proprieta' | Significato |
|---|---|
| `DatabaseDAO` | l'oggetto `DAO.Database` in uso |
| `Percorso` | percorso del database in uso |
| `RecordInteressati` | righe toccate dall'ultimo `EseguiSQL` / `EseguiQuery` |
| `UltimoReport` | riepilogo in testo dell'ultima operazione lunga (elenco di query, link dal catalogo, cancellazione link) |
| `CartellaLog`, `LogAttivo`, `LogDettagliato`, `UltimoErrore` | log `MSys_TB12_Cls03_DATABASE_AAAA_MM_GG.txt` ed ultimo errore |

## Le pagine della guida

{{SCHEDE}}

## Chi la usa in questo database

| Chi | Cosa |
|---|---|
| modulo `Msys_TB99_LINK_ Mdl03_ESPORTA_DATI_IN_BACKUP` | `TB99_RicostruisciLink_pf`, `TB99_CancellaLink_pf`, `TB99_QueryEsiste_pf`: conferma e messaggi, poi la classe |
| form `Msys_TB99_LINK_FrmS01_ESPORTA_DATI_BACKUP` | pulsanti di ricostruzione e di cancellazione dei link |
| form `Msys_TB99_LINK_FrmS02_IMPORTA_NOMI_OGGETTI` | pulsante di ricostruzione dei link |
| macro `COLLEGA_Mcr01_...` e `CANCELLA_Mcr01_...` | ricostruzione e cancellazione dei link |

## Dipendenze

Riferimento **DAO** (*Microsoft Office Access database engine Object Library*). Nessuna classe.
