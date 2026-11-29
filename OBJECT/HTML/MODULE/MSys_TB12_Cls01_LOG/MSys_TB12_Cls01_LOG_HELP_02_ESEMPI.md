---
titolo: Classe LOG - come usarla
menu: Esempi
descrizione: esempi pronti da copiare in una form o in un modulo
---
## In una procedura con gestione degli errori

```
Private Sub Cmd_ESEGUI_Click()
    Dim oLog As MSys_TB12_Cls01_LOG, sPos As String
    Set oLog = New MSys_TB12_Cls01_LOG
    oLog.NomeBase = "IMPORTAZIONE"          ' file: Logs\IMPORTAZIONE_INFO_AAAA_MM_GG.txt
    oLog.Origine = Me.Name
    On Error GoTo ERRORE

    sPos = "01.01": oLog.Separatore "IMPORTAZIONE"
    sPos = "01.02": oLog.Scrivi "Cmd_ESEGUI_Click", sPos, "INIZIO", "lettura del file"
    ' ... lavoro ...
    sPos = "01.03": oLog.Scrivi "Cmd_ESEGUI_Click", sPos, "OK", "120 righe importate"
    Exit Sub
ERRORE:
    oLog.ScriviErrore "Cmd_ESEGUI_Click", sPos, Err.Number, Err.Description
    MsgBox "Errore: " & oLog.UltimoErrore, vbCritical
End Sub
```

## Una sola istanza per tutta la form

```
Private m_Log As MSys_TB12_Cls01_LOG

Private Property Get oLog() As MSys_TB12_Cls01_LOG
    If m_Log Is Nothing Then Set m_Log = New MSys_TB12_Cls01_LOG   ' sempre disponibile
    Set oLog = m_Log
End Property
```

## Manutenzione

```
Dim oLog As New MSys_TB12_Cls01_LOG
Debug.Print oLog.PulisciLog(60, "TUTTI") & " file di log eliminati"
Debug.Print oLog.DimensioneLog("ERRORI") & " byte di log degli errori"
oLog.VisualizzaLog "INFO"                    ' apre il log INFO di oggi
```
