# MSys_TB99_LINK_BASE
   progetto base per i mini progetti
   codice ----> $Msys$TB99.01_(la base  di tutti i progetti per i salvataggi ed il Progetto)



## ATTIVITA
con il progetto Tb99 link concentro in esso tutte le tabelle collegate con gli altri
progetti in un unico posto e vengono salvate nella tabella 
    Msys_TB99_LINK
Questa tabella contiene il nome delle tabelle link il tipo e dove sono salvate.
Dalla tabella link si deve risalire al database e recuperare tutti gli oggetti da
utilizzare per la tabella che possono essere esportati in altri micro progetti.




## CHATGPT

   SEGNALIBRI
      TI POSSO DARE LA CLASSE della form gestione oggetti per un 
      controllo generale di implementazione tra le funzione ed 
      un AGGIORNAMENTO DEI SEGNALIBRI in TESTATA 
      e sulle singole funzioni LASCIANDO I COMMENTI ORIGINALI?

## MSYS_TB99_LINK.MDB TAB CONTROLL SULLA FORM Msys_TB99_LINK_FrmM02_GE_LINK
    Nella form linnk m02 devi impostare un TAB CONTROL con 12 pagine e con il
    codice di aggiornamento ad ogni selezione di pagina, es. pag_01 aggiorna
    l'oggetto sottoform 01 ecc..
    12 pagine ma visibili sono le prime 2. Togli il bottone importa oggetti perche
    non funziona, costruisci il tab control bene proporzionato sfruttando al massimo 
    le pagine senza creare barre verticali o orizzontali. Puoi farlo

## CLASSI LOG DA UNIRE - Msys_TB12_FILES_CLASSE_clsLogger ---> MSys_TB12_Cls01_LOG
Nello stesso progetto ho la classe logger che deve essere unita MSys_TB12_Cls01_LOG aggiungendo
i miglioramenti se necessario semplifica, ma mantieni la libreria di ricerca efficientata
ed allineata a nuovi codici se devono essere aggiunti come questa struttura:
'  #01#  IMPOSTAZIONI = costanti e variabili
'        #01.01# = costanti          #01.02# = variabili della classe
'  #02#  CICLO_DI_VITA_E_PROPRIETA = inizializzazione e impostazioni
'        #02.01# = Class_Initialize  #02.02# = Class_Terminate
'        #02.03# = proprieta: CartellaLog, NomeBase, Origine, Attivo, ScriviAVideo, UltimoErrore
'  #03#  SCRITTURA = metodi pubblici di scrittura
'        #03.01# = Scrivi                (generico con posizione ed esito)
'        #03.02# = ScriviErrore          #03.02.01# riga ERRORI  #03.02.02# copia nel file INFO
'        #03.03# = ScriviLogErrore       (compatibile: funzione, numero, descrizione, riga)
'        #03.04# = ScriviInfo / ScriviLogEvento (compatibili)
'        #03.05# = ScriviLogPersonalizzato (file scelto dal chiamante)
'        #03.06# = Separatore            (riga di separazione con titolo)

se necessario elimina i duplicati di codice ma tutto deve essere implementato in MSys_TB12_Cls01_LOG
mentre elimina l'altra classe perche da confusione.

## RIALLINEA L'HELP DELLA FORM Msys_TB99_LINK_FrmM02_GE_LINK
HELP per ogni form viene gestita in object e html e deve essere divisa per form e capi di essa
in modo da non generare confuzione. Ora la form Msys_TB99_LINK_FrmM02_GE_LINK deve avere i suoi
help in .html nella cartella che porta il suo nome e che ho creato qui:
c:\CASA\LINGUAGGI\ACCESS\PROGETTI_MDB\MSYS\MSys_TB99_LINK\OBJECT\HTML\FORM\Msys_TB99_LINK_FrmM02_GE_LINK\
cancella quindi la cartella madre help ma nella form t99 link ricostruisci i collegamenti help.
Voglio raggruppare tutti gli help nella cartella object help divise per oggetto, form ,query 
ecc e nome di oggetto in modo da avere una ogni oggetto un help consultabile in html e modifcabile in 
formato .md. puoi farlo?

## FORM UTILITA_Msys_Frm21_IMPORTA_OGGETTI = TAB 3 FUNZIONE UTILITA OGGETTI
la form 21 riporta alla pagina 3 il titolo DELLA PAGINA = GESTIONE UTILITA ci sono diversi
button da integrare come help, inoltre controlla il Cmd_IMPORTA_OGGETTI_UTILITA dovrebbe servire
a importare le classe i moduli le query e le form compreso il collegamento della tabella
necessario al funzionamento di questa form UTILITA_Msys_Frm21_IMPORTA_OGGETTI, quindi integra
help dei due button con pagine html in HELP\
