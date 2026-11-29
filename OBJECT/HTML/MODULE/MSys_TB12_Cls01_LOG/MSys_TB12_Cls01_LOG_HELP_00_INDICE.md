---
titolo: Classe LOG - cosa fa
menu: Indice
descrizione: log del codice applicativo in file di testo giornalieri (errori e passi con la posizione nel codice)
guida: Guida della classe MSys_TB12_Cls01_LOG
sottotitolo: Modulo di classe <b>MSys_TB12_Cls01_LOG</b> - mini-progetto TB12 - <a href="../../INDICE_MODULE.html" style="color:#fff">tutte le classi</a>
versione: 1.1 del 22/11/2026
---
> **A cosa serve.** Scrive il log del codice applicativo (form, moduli, altre classi): gli **errori** con la posizione
> esatta nel codice e i **passi** di una procedura. Ogni riga va identica nel file e in `Debug.Print`.
> Unifica le vecchie classi `Msys_TB12_FILES_CLASSE_clsLogger` e `CLASSE_clsLogger` (stessi nomi pubblici).

## Dove scrive

- Cartella: `<cartella del database>\Logs` (o quella impostata in `CartellaLog`, creata se manca).
- File del giorno: `<NomeBase>_ERRORI_AAAA_MM_GG.txt` e `<NomeBase>_INFO_AAAA_MM_GG.txt`.
- Riga: `data ora | Origine: ... | Funzione: ... | Pos: SS.PP.ss | Esito: ... | testo`.
- Un errore va nel file **ERRORI** e in copia nel file **INFO**, cosi' nel file INFO si legge tutta la sequenza.
- Se il file non e' scrivibile la riga va in `%TEMP%\MSys_TB12_Cls01_LOG_EMERGENZA.txt`, senza messaggi a video.

## Proprieta'

| Proprieta' | Valore predefinito | Significato |
|---|---|---|
| `CartellaLog` | `<db>\Logs` | cartella dei file |
| `NomeBase` | `MSys_TB12_Cls01_LOG` | prima parte del nome dei file (es. il nome del modulo che scrive) |
| `Origine` | `MSys_TB12_Cls01_LOG` | colonna "Origine" della riga (es. `Form_M02`) |
| `Attivo` | `True` | `False` = non scrive nulla |
| `ScriviAVideo` | `True` | `False` = niente `Debug.Print` |
| `UltimoErrore` | (sola lettura) | ultimo errore scritto, con la posizione |

## Le pagine della guida

{{SCHEDE}}

## Chi la usa in questo database

- form `UTILITA_Msys_Frm21_IMPORTA_OGGETTI` (`ScriviErrore`, `ScriviLogEvento`).
