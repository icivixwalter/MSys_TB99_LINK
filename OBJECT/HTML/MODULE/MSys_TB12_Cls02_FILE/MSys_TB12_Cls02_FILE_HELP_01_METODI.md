---
titolo: Classe FILE - i metodi
menu: Metodi
descrizione: verifiche, percorsi, cartelle, file, attributi, apertura, finestre di dialogo
---
I metodi che fanno qualcosa restituiscono `True` se riusciti; in caso contrario `UltimoErrore` dice dove e perche'.

## Verifiche  (#03#)

| Metodo | Cosa fa |
|---|---|
| `FileEsiste(percorso)` | `True` se il file esiste (anche oltre 260 caratteri) |
| `CartellaEsiste(percorso)` | `True` se la cartella esiste |
| `IsLongPath(percorso)` | `True` se il percorso supera 260 caratteri |

## Percorsi  (#04#)

| Metodo | Cosa fa |
|---|---|
| `NormalizzaPercorso(percorso)` | percorso assoluto con prefisso `\\?\` (o `\\?\UNC\` per la rete) |
| `PercorsoSenzaPrefisso(percorso)` | toglie il prefisso, per mostrarlo o passarlo a funzioni classiche |
| `PercorsoBreve(percorso)` | percorso breve 8.3 (es. `C:\PROGRA~1\...`) |
| `GetFileName`, `GetFolderPath`, `GetFileExtension` | nome del file, cartella, estensione (solo testo) |
| `UnisciPercorso(cartella, nome)` | unisce cartella e nome, aggiungendo la `\` se la cartella non la ha |

## Cartelle  (#05#)

| Metodo | Cosa fa |
|---|---|
| `CreaCartella(percorso)` | crea la cartella e tutti i livelli mancanti |
| `EliminaCartella(percorso, [forza = False])` | elimina la cartella; con `forza = True` anche tutto il contenuto |
| `ElencoFile(cartella, [filtro = "*"], [ricorsivo = False])` | `Collection` dei percorsi dei file (filtro stile `Like`, es. `"*.mdb"`) |
| `ElencoCartelle(cartella, [filtro], [ricorsivo])` | `Collection` dei percorsi delle sottocartelle |

## File  (#06#)

| Metodo | Cosa fa |
|---|---|
| `CopiaFile(origine, destinazione, [sovrascrivi = True])` | copia; se la destinazione e' una cartella mantiene il nome; crea le cartelle mancanti |
| `SpostaFile(origine, destinazione, [sovrascrivi = False])` | sposta o rinomina, anche tra dischi diversi |
| `EliminaFile(percorso)` | elimina, anche se in sola lettura |

## Attributi e proprieta'  (#07#)

| Metodo | Cosa fa |
|---|---|
| `AttributiFile`, `AttributiTesto` | attributi come numero o testo (es. "Sola lettura, Archivio") |
| `DimensioneFile`, `GetFileSizeFormatted` | dimensione in byte o in testo (KB, MB...) |
| `DataCreazione`, `DataModifica`, `DataUltimoAccesso` | date del file |
| `ProprietaFile(percorso)` / `MostraProprietaFile(percorso)` | scheda proprieta' in testo / in una finestra |

## Apertura  (#08#) e finestre di dialogo  (#09#)

| Metodo | Cosa fa |
|---|---|
| `ApriFile(percorso)` | apre il file con l'applicazione associata |
| `ApriCartella(percorso)` | apre la cartella in Esplora file |
| `SelezionaFile([descrizione], [estensione], [cartellaIniziale], [titolo])` | un file; stringa vuota se annullato |
| `SelezionaFileMultipli(...)` | piu' file; `Collection` vuota se annullato |
| `SelezionaCartella([cartellaIniziale], [titolo])` | una cartella; stringa vuota se annullato |
| `SalvaFile(...)` | percorso scelto per salvare |
