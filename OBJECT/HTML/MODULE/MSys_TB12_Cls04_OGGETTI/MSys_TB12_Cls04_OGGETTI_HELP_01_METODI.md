---
titolo: Classe OGGETTI - i metodi
menu: Metodi
descrizione: elenco, esistenza, importazione ed esportazione, inventario, conversioni
---
Il parametro `percorsoDb` vuoto vuol dire **database corrente**.

## Elenco ed esistenza  (#03#, #04#)

| Metodo | Cosa fa |
|---|---|
| `ElencoOggetti([tipo = "TUTTI"], [filtroNome = "*"], [percorsoDb], [escludiSistema = True])` | `Collection` di testi `TIPO` + barra verticale + `NOME` |
| `ContaOggetti([tipo], [filtroNome], [percorsoDb])` | quanti oggetti corrispondono |
| `OggettoEsiste(nome, tipo, [percorsoDb])` | `True` se esiste (confronto esatto: `#`, `?`, `[` nel nome non fanno da filtro) |

## Importazione ed esportazione  (#05#)

| Metodo | Cosa fa |
|---|---|
| `ImportaOggetto(sorgente, tipo, nome, [nomeDestinazione], [sovrascrivi = False])` | copia un oggetto da un altro database nel database corrente |
| `EsportaOggetto(destinazione, tipo, nome, [nomeDestinazione])` | copia un oggetto del database corrente in un altro database (che non deve essere aperto in modo esclusivo) |
| `AccodaOggetti(sorgente, [tipo], [filtroNome], [sovrascrivi])` | importa tutti gli oggetti che corrispondono a tipo e filtro; restituisce quanti |

> [!ATTENZIONE] Le **tabelle** importate con `ImportaOggetto` diventano tabelle vere (copie). Per usare i dati di un
> altro database senza copiarli si **collegano** con la classe DATABASE (`CollegaTabella`).

## Inventario  (#06#)

| Metodo | Cosa fa |
|---|---|
| `AccodaElencoInTabella(codiceProgetto, [percorsoDb], [tipo], [filtroNome])` | scrive gli oggetti in `TabellaElenco` per il progetto, senza doppioni; restituisce quanti ne ha aggiunti |
| `AccodaTuttiGliOggetti(codiceProgetto, [mostraReport = True])` | compatibile con la vecchia classe: tabelle, query e form del database corrente |

## Conversioni  (#07#)

| Metodo | Cosa fa |
|---|---|
| `TipoAccess(tipo)` | costante di Access: TABLE 0, QUERY 1, FORMS 2, REPORTS 3, MACRO 4, MODULI 5; `-1` se sconosciuto |
| `TipoValido(tipo)` | `True` se il testo e' un tipo riconosciuto |
