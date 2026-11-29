---
titolo: Le classi MSys_TB12 (LOG, FILE, DATABASE, OGGETTI)
---
> **Le 4 classi del mini-progetto TB12** sono gli attrezzi comuni dei progetti MSYS: si importano in
> qualsiasi database Access e si usano da form, moduli e altre classi. Ognuna fa un solo mestiere.

| Classe | Mestiere | Usala per |
|---|---|---|
| [MSys_TB12_Cls01_LOG](MODULE/MSys_TB12_Cls01_LOG/MSys_TB12_Cls01_LOG_HELP_00_INDICE.html) | log del codice applicativo | scrivere errori e passi di una procedura in file di testo giornalieri |
| [MSys_TB12_Cls02_FILE](MODULE/MSys_TB12_Cls02_FILE/MSys_TB12_Cls02_FILE_HELP_00_INDICE.html) | file e cartelle | controllare, creare, copiare, spostare, elencare, aprire file e cartelle, anche oltre 260 caratteri |
| [MSys_TB12_Cls03_DATABASE](MODULE/MSys_TB12_Cls03_DATABASE/MSys_TB12_Cls03_DATABASE_HELP_00_INDICE.html) | database con DAO | recordset, SQL, query, transazioni, **tabelle collegate** e ricostruzione dei link dal catalogo TB99 |
| [MSys_TB12_Cls04_OGGETTI](MODULE/MSys_TB12_Cls04_OGGETTI/MSys_TB12_Cls04_OGGETTI_HELP_00_INDICE.html) | oggetti Access tra database | elencare, importare, esportare form, query, report, macro e moduli |

## Regole comuni

```
Dim oDb As MSys_TB12_Cls03_DATABASE
Set oDb = New MSys_TB12_Cls03_DATABASE      ' pronta: nessuna inizializzazione obbligatoria
```

- **Si creano con `New`** e non hanno bisogno di inizializzazioni: i valori predefiniti vanno gia' bene.
- **Nessun messaggio a video** nei metodi di lavoro: restituiscono `True`/`False` o un numero (spesso `-1` = errore).
  Le conferme e i `MsgBox` li fa chi chiama (form o modulo).
- **`UltimoErrore`**: dopo un esito negativo contiene la posizione nel codice (es. `#09.01.02#`) e il testo dell'errore.
- **Log**: ogni classe scrive in `<cartella del database>\Logs\<NomeClasse>_AAAA_MM_GG.txt`, una riga per operazione,
  identica in `Debug.Print`. `LogAttivo = False` lo spegne, `LogDettagliato = True` aggiunge i passi intermedi.
  La classe LOG ha in piu' il nome del file (`NomeBase`) e l'origine (`Origine`) scelti da chi la usa.
- **Indice nel codice**: ogni classe ha in testa l'indice delle sezioni `#01#`, `#02#`... ; nel codice si cerca l'etichetta
  (es. `#11.01.03#`) per arrivare al punto esatto citato da un errore nel log.

## Portare le classi in un altro progetto

1. Importare il modulo di classe (da Access o dal file in `OBJECT\MODULES`).
2. LOG e FILE non hanno dipendenze. DATABASE e OGGETTI chiedono il riferimento **DAO**
   (*Microsoft Office Access database engine Object Library*), gia' presente nei database Access.
3. Copiare anche la cartella del suo help: `OBJECT\HTML\MODULE\<NomeClasse>\`.

> [!NOTA] Questo indice e' generato da `OBJECT\HTML\MODULE\_INDICE.md` e dai file `.md` delle classi:
> si modificano i `.md` e si lancia `OBJECT\HTML\GENERA_HELP_HTML.bat`.
