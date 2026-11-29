---
titolo: Classe OGGETTI - come usarla
menu: Esempi
descrizione: esempi pronti da copiare
---
## Elenco delle form di un altro database

```
Dim oOgg As New MSys_TB12_Cls04_OGGETTI, v As Variant
For Each v In oOgg.ElencoOggetti("FORMS", "MSys_DF01_*", "C:\...\MSys_DF01.mdb")
    Debug.Print Split(v, "|")(1)                 ' solo il nome
Next v
```

## Importare le query di un mini-progetto

```
Dim oOgg As New MSys_TB12_Cls04_OGGETTI, n As Long
n = oOgg.AccodaOggetti("C:\...\MSys_DF01.mdb", "QUERY", "MSys_DF01_*", sovrascrivi:=True)
If n < 0 Then MsgBox oOgg.UltimoErrore, vbCritical Else MsgBox n & " query importate"
```

## Una sola form, controllando prima se c'e'

```
Dim oOgg As New MSys_TB12_Cls04_OGGETTI
If Not oOgg.OggettoEsiste("MSys_DF01_FrmM01_COMANDI", "FORMS") Then
    oOgg.ImportaOggetto "C:\...\MSys_DF01.mdb", "FORMS", "MSys_DF01_FrmM01_COMANDI"
End If
```

## Inventario in una tabella diversa da quella predefinita

```
Dim oOgg As New MSys_TB12_Cls04_OGGETTI
oOgg.TabellaElenco = "MIO_INVENTARIO"
oOgg.CampoProgetto = "PROGETTO": oOgg.CampoTipo = "TIPO": oOgg.CampoNome = "NOME": oOgg.CampoData = "DATA"
Debug.Print oOgg.AccodaElencoInTabella("TB99", CurrentProject.FullName) & " oggetti aggiunti"
```
