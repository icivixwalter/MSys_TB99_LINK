---
titolo: Classe FILE - cosa fa
menu: Indice
descrizione: file e cartelle con le API Windows Unicode, anche oltre 260 caratteri; finestre di selezione
guida: Guida della classe MSys_TB12_Cls02_FILE
sottotitolo: Modulo di classe <b>MSys_TB12_Cls02_FILE</b> - mini-progetto TB12 - <a href="../../INDICE_MODULE.html" style="color:#fff">tutte le classi</a>
versione: 1.0 del 22/11/2026
---
> **A cosa serve.** Lavora su **file e cartelle**: esistenza, creazione (anche di piu' livelli), copia, spostamento,
> eliminazione, elenchi, attributi, date, dimensioni, apertura con l'applicazione predefinita e finestre di scelta
> di file e cartelle. Usa le API Windows **Unicode** a 32 e 64 bit, quindi funziona anche con percorsi oltre i
> **260 caratteri** (prefisso `\\?\`) e con nomi accentati.
> Sostituisce `Msys_TB12_FILES_CLASSE_clsFileSystem` e `CLASSE_clsFileSystem` (stessi nomi pubblici).

## Quando usarla al posto delle istruzioni VBA

- `Dir`, `MkDir`, `FileCopy`, `Kill` si fermano a 260 caratteri e non creano cartelle intermedie: la classe si'.
- `CreaCartella` crea tutti i livelli mancanti; `CopiaFile` crea anche la cartella di destinazione.
- `ElencoFile` e `ElencoCartelle` restituiscono una `Collection` di percorsi completi, anche nelle sottocartelle.

## Proprieta'

| Proprieta' | Valore predefinito | Significato |
|---|---|---|
| `CartellaLog` | `<db>\Logs` | cartella del log `MSys_TB12_Cls02_FILE_AAAA_MM_GG.txt` |
| `LogAttivo` | `True` | `False` = nessun log |
| `LogDettagliato` | `False` | `True` = anche i passi intermedi |
| `UltimoErrore` | (sola lettura) | posizione e testo dell'ultimo errore |

## Le pagine della guida

{{SCHEDE}}

## Dipendenze

Nessuna: la classe si importa da sola in qualsiasi progetto Access (Office 2007 e successivi, 32 o 64 bit).
