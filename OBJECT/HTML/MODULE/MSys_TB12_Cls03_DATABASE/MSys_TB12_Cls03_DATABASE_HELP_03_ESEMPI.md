---
titolo: Classe DATABASE - come usarla
menu: Esempi
descrizione: esempi pronti da copiare
---
## Conteggio e valore singolo

```
Dim oDb As New MSys_TB12_Cls03_DATABASE
Debug.Print oDb.ContaRecord("Msys_TB99_LINK", "Verifica_s <> 'OK'") & " tabelle da controllare"
Debug.Print oDb.ValoreSQL("SELECT Max(DATA_INVIO_d) FROM Msys_TB99_LINK_PATH_DB", "mai")
```

## Aggiornamento in una transazione

```
Dim oDb As New MSys_TB12_Cls03_DATABASE
oDb.IniziaTransazione
If oDb.EseguiSQL("UPDATE Msys_TB99_LINK_PATH_DB SET Scel_b = False") Then
    oDb.ConfermaTransazione
    Debug.Print oDb.RecordInteressati & " righe aggiornate"
Else
    oDb.AnnullaTransazione
    MsgBox oDb.UltimoErrore, vbCritical
End If
```

## Elenco di query da eseguire in ordine

```
Dim oDb As New MSys_TB12_Cls03_DATABASE, elenco As Collection
oDb.AggiungiQuery elenco, "Qry01_DELETE_TEMP", "svuota la tabella di appoggio"
oDb.AggiungiQuery elenco, "Qry02_APPEND_DATI", "carica i dati"
If Not oDb.EseguiElencoQuery(elenco) Then MsgBox oDb.UltimoReport, vbExclamation
```

## Lavorare su un database esterno

```
Dim oDb As New MSys_TB12_Cls03_DATABASE
If oDb.Apri("C:\CASA\LINGUAGGI\ACCESS\PROGETTI_MDB\MSYS\MSys_DF01\MDB\MSys_DF01.mdb", True) Then
    Debug.Print oDb.TabellaEsiste("MSys_DF01_COMANDI")
    oDb.Chiudi
End If
```

## Collegamenti

```
Dim oDb As New MSys_TB12_Cls03_DATABASE, v As Variant
oDb.CollegaTabella "C:\...\MSys_DF01.mdb", "MSys_DF01_COMANDI"           ' crea o ricrea il link
Debug.Print oDb.RicollegaTabelle("C:\NUOVA\MSys_DF01.mdb", "MSys_DF01_*") ' sposta i link su un nuovo file
For Each v In oDb.ElencoCollegamenti("MSys_DF*")
    Debug.Print v                                                         ' nome|percorso
Next v
```
