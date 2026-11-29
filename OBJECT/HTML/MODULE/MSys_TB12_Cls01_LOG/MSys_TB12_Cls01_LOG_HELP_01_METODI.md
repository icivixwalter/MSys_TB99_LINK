---
titolo: Classe LOG - i metodi
menu: Metodi
descrizione: scrittura, percorsi dei file e manutenzione dei log
---
## Scrittura  (sezione #03# del codice)

| Metodo | Cosa fa |
|---|---|
| `Scrivi funzione, posizione, esito, testo` | riga generica; esito `INIZIO`, `OK`, `INFO`, `AVVISO`, `ERRORE`, `FINE`. `ERRORE` va nel file ERRORI (+ copia in INFO), gli altri nel file INFO |
| `ScriviErrore funzione, posizione, numero, descrizione` | errore con la posizione nel codice del chiamante (es. `"18.06"`); aggiorna `UltimoErrore` |
| `ScriviLogErrore funzione, numero, descrizione [, riga]` | compatibile con le vecchie classi (la riga e' `Erl`) |
| `ScriviInfo funzione, messaggio` | messaggio informativo nel file INFO |
| `ScriviLogEvento funzione, messaggio` | come `ScriviInfo` (nome della vecchia classe) |
| `ScriviLogPersonalizzato funzione, messaggio, nomeFile` | riga in un file scelto da chi chiama, dentro la cartella dei log |
| `Separatore [titolo]` | riga di separazione, utile all'inizio di una procedura lunga |

## File di log  (sezione #04#)

| Metodo | Cosa fa |
|---|---|
| `CartellaLogs()` | cartella dei log (creata se manca) |
| `PercorsoFile([tipo], [giorno])` | percorso del file del giorno; tipo `ERRORI` o `INFO` |

## Manutenzione  (sezione #05#)

Il parametro `filtro` accetta un filtro di file (es. `"*.txt"`) oppure i vecchi valori `"ERRORI"`, `"INFO"`, `"TUTTI"`.

| Metodo | Cosa fa |
|---|---|
| `PulisciLog([giorni = 30], [filtro])` | elimina i file piu' vecchi di N giorni; restituisce quanti ne ha eliminati |
| `DimensioneLog([filtro])` | byte occupati dai file |
| `ContaRigheLog([filtro])` | righe nei file (`ContaLinieLog` = stesso metodo, nome vecchio) |
| `VisualizzaLog([tipo = "ERRORI"])` | apre il file di oggi con il Blocco note o l'applicazione predefinita |
