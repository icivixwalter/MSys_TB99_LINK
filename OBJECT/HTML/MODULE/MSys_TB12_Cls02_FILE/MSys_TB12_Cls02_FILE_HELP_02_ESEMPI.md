---
titolo: Classe FILE - come usarla
menu: Esempi
descrizione: esempi pronti da copiare
---
## Copia di un database in una cartella di backup con la data

```
Dim oFile As MSys_TB12_Cls02_FILE, sDest As String
Set oFile = New MSys_TB12_Cls02_FILE
sDest = oFile.UnisciPercorso(CurrentProject.Path, "BACKUP_" & Format(Now, "yyyy_mm_dd_hh_nn_ss"))
If oFile.CreaCartella(sDest) Then
    If Not oFile.CopiaFile("C:\CASA\...\MSys_DF01.mdb", sDest) Then MsgBox oFile.UltimoErrore, vbCritical
End If
```

## Tutti i database di un albero di cartelle

```
Dim oFile As New MSys_TB12_Cls02_FILE, v As Variant
For Each v In oFile.ElencoFile("C:\CASA\LINGUAGGI\ACCESS\PROGETTI_MDB\MSYS", "*.mdb", True)
    Debug.Print oFile.GetFileName(v), oFile.GetFileSizeFormatted(v), oFile.DataModifica(v)
Next v
```

## Scelta di un file da parte dell'utente

```
Dim oFile As New MSys_TB12_Cls02_FILE, sFile As String
sFile = oFile.SelezionaFile("Database Access", "*.mdb;*.accdb", CurrentProject.Path, "Scegli il database sorgente")
If Len(sFile) = 0 Then Exit Sub            ' annullato
Me.sourceDBPath_s_Txt = sFile
```

## Aprire un documento o una cartella

```
Dim oFile As New MSys_TB12_Cls02_FILE
oFile.ApriFile CurrentProject.Path & "\Logs\MSys_TB12_Cls02_FILE_" & Format(Date, "yyyy_mm_dd") & ".txt"
oFile.ApriCartella CurrentProject.Path
```
