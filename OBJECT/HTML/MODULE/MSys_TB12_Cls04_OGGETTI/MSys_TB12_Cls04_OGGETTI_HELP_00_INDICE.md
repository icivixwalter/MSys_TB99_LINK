---
titolo: Classe OGGETTI - cosa fa
menu: Indice
descrizione: oggetti Access tra database: elenco, esistenza, importazione, esportazione, inventario in tabella
guida: Guida della classe MSys_TB12_Cls04_OGGETTI
sottotitolo: Modulo di classe <b>MSys_TB12_Cls04_OGGETTI</b> - mini-progetto TB12 - <a href="../../INDICE_MODULE.html" style="color:#fff">tutte le classi</a>
versione: 1.0 del 22/11/2026
---
> **A cosa serve.** Lavora sugli **oggetti di Access** (tabelle, query, form, report, macro, moduli) del database
> corrente o di un database esterno: li **elenca**, controlla se **esistono**, li **importa** ed **esporta** uno per uno
> o a gruppi (filtro sul nome) e scrive l'elenco in una **tabella di inventario** senza doppioni.
> Sostituisce `Msys_TB12_FILES_CLASSE_clsDBInspector` e `CLASSE_CLASSE_clsDBInspector`.

## I tipi di oggetto

Si indicano con un testo, come nella tabella `MSys_DF02_TIPO_OGGETTO`:

| Tipo | Oggetto Access |
|---|---|
| `TABLE` | tabelle |
| `QUERY` | query |
| `FORMS` | maschere |
| `REPORTS` | report |
| `MACRO` | macro |
| `MODULI` | moduli (anche di classe) |
| `TUTTI` | tutti i tipi insieme (dove ha senso) |

## Proprieta'

| Proprieta' | Valore predefinito | Significato |
|---|---|---|
| `TabellaElenco` | `Msys_TB03_ELENCO_ObjProgetti` | tabella di inventario (locale o collegata) |
| `CampoProgetto` | `COD_PROGETTO_s` | campo del codice progetto |
| `CampoTipo` | `TIPOGGETTO_s` | campo del tipo |
| `CampoNome` | `NOMEOGGETTO_s` | campo del nome |
| `CampoData` | `DATAINS_d` | campo della data di inserimento |
| `CartellaLog`, `LogAttivo`, `LogDettagliato`, `UltimoErrore` | | log `MSys_TB12_Cls04_OGGETTI_AAAA_MM_GG.txt` ed ultimo errore |

## Le pagine della guida

{{SCHEDE}}

## Chi la usa in questo database

- form `UTILITA_Msys_Frm21_IMPORTA_OGGETTI` (importazione degli oggetti di un mini-progetto).

## Dipendenze

Riferimento **DAO**. Nessuna classe.
