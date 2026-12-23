# GeneratoreDistinta — copia ottimizzata

Questa cartella è una copia modificata del progetto originale. Il file Excel di ingresso è incluso; l'originale e lo ZIP non sono stati modificati.

L'avvio apre un'interfaccia grafica con la cartella di lavoro, sei fasi, avanzamento, messaggi dettagliati e gli eventuali errori.

## Requisiti aziendali

- Windows con Microsoft Excel installato: `main.py` usa Excel via COM per aggiornare i valori calcolati nel workbook.
- Unità `Y:` collegata, con accesso al modello `Y:\Progettazione Meccanica\EPLAN P8\Progetti\CCS\Modello_Distinta_Posizioni_UTM.xlsx` per la generazione delle distinte.
- Accesso al modello `Y:\Progettazione Meccanica\EPLAN P8\Progetti\CCS\Commessa_Distinta_Articoli_Posizioni_Template_UTM.xlsx` per i controlli dello storico.

## Avvio

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python main.py
```

Avviare il programma e usare **Sfoglia…** per selezionare `Distinta articoli <macchina>.xlsx`. Il nome della macchina deve corrispondere al nome della cartella che contiene il file. Per esempio, selezionare `PU100/Distinta articoli PU100.xlsx`. Il file di esempio incluso nel progetto può essere usato come `A21/Distinta articoli A21.xlsx`.

Una cartella con una sola distinta compatibile può essere indicata anche direttamente nel campo del percorso. `COMPOSIZIONE_DISTINTE`, `NAVISION`, `STORICO_DISTINTE_MACCHINA`, `STORICO` e le eventuali cartelle dei kit vengono create accanto al file Excel selezionato. Da console si può passare il percorso del file o della cartella a `python main.py --console`.

Il file `LogElaborazione.log`, accanto alla distinta selezionata, registra l'orario di avvio, le fasi, i messaggi, l'esito, gli eventuali errori e la durata. Ogni elaborazione aggiunge una sezione in coda allo stesso file. Al primo avvio, se presente, il vecchio `Elaborazione_distinta.log` viene rinominato.

`LogModifiche.log` viene creato alla prima archiviazione con la scritta `Prima esecuzione: creazione cartelle` sotto la data e l'ora. Ogni blocco riporta data e ora. Quando ci sono modifiche, riporta anche i numeri delle due versioni dello storico completo. I campi modificati sulla stessa riga compaiono uno di seguito all'altro, con macchina o kit, riferimento dell'articolo, numero di riga Excel, colonna e valori prima e dopo. Quando cambia la pagina nel SEF, la parte finale (per esempio `RN7`) distingue le righe con lo stesso articolo, funzione e luogo e permette di riconoscere anche un passaggio tra macchina e kit se l'abbinamento è univoco. Le aggiunte e le rimozioni sono indicate con `RIGA AGGIUNTA` e `RIGA RIMOSSA`, seguite dai riferimenti della riga. Ogni elaborazione conclusa senza modifiche ai dati aggiunge un blocco con data e ora tra `---` e la scritta `Nessuna modifica rilevata` sulla riga successiva.

In **Cartella modelli Excel**, usare **Cambia cartella…** per scegliere una cartella con i due modelli. Il programma ripropone all'avvio l'ultima distinta valida e l'ultima cartella dei modelli selezionate. Al primo avvio viene proposto il percorso aziendale dei modelli. Le preferenze di Windows sono salvate in `%LOCALAPPDATA%\GeneratoreDistinta_UTM\percorsi.json`.

Per generare `GeneratoreDistinta_UTM.exe`, installare `requirements-build.txt` e lanciare `pyinstaller --noconfirm main.spec`. I modelli Excel restano sulla condivisione aziendale.

Per la versione ad avvio rapido, eseguire `pyinstaller --noconfirm main.spec -- --onedir`. Conservare la cartella `_internal` accanto a `GeneratoreDistinta_UTM.exe` e avviare il programma dopo aver estratto l'intero pacchetto.

## Modifiche applicate

- lettura Excel in streaming e chiusura esplicita del workbook;
- ricerca dello storico limitata a file `.xlsx` versionati e selezione della versione numerica maggiore;
- validazione sicura di codici e quantità non numerici;
- salvataggio XLSX tramite file temporaneo e sostituzione a completamento;
- CSV scritto prima in un file temporaneo e rimosso quando non contiene righe dati;
- avvio sotto `main()` e chiusura garantita dell'istanza Excel;
- automazione Excel tramite COM diretto, limitata all'apertura/salvataggio necessario e senza caricare l'intero livello XLWings;
- cache della distinta sorgente, invalidata automaticamente quando il workbook cambia;
- indici per i confronti con lo storico, mantenendo ordine e gestione delle righe duplicate;
- riuso del workbook generato in memoria per il controllo di righe vuote;
- utility duplicate raccolte in `utility.py`; `utility2.py` resta come shim per compatibilità.

## Suddivisione per luogo

Le distinte standard e kit ricavano il luogo dalla colonna D del workbook.
Il codice prima del primo punto identifica il gruppo. Per esempio, `M03`,
`M03.E` e `M03.E.1` producono una sola distinta `M03`. La colonna D esportata
conserva il codice completo. La suddivisione include le righe con un luogo
che inizia per `M` e usa solo la colonna D per assegnarle al gruppo.
La colonna Kit è identificata dall'intestazione sulla riga 3, sia nel formato
storico (P) sia in quello aggiornato (R). Una colonna Kit mancante o duplicata
interrompe l’elaborazione prima della generazione delle distinte. La cella F1 deve
contenere la commessa. Se la riga della data è vuota, i dati iniziano comunque
alla riga 4.

Per ogni gruppo si generano XLSX, PDF e un CSV NAVISION denominato
`<commessa-o-kit>_<luogo>.csv`. Per evitare di mescolare output precedenti
con la nuova suddivisione, partire da una cartella di lavoro pulita.
In `COMPOSIZIONE_DISTINTE`, un file per luogo ha un nome come
`A21_Distinta articoli_M16.xlsx` o `A21_Distinta articoli_M16.pdf`.
Gli XLSX e i PDF per luogo e delle tubazioni riportano tutte le colonne
della distinta di ingresso, comprese Designazione 2 e Designazione 3.

Le righe dalla 4 in poi con `RN` o `XM` in colonna B confluiscono nei file
`tubazioni e raccorderia` al posto degli export per luogo. Con la colonna Kit
vuota, confluiscono nei file della macchina. Con la colonna Kit compilata,
confluiscono nei file del kit corrispondente. Ogni gruppo genera XLSX e PDF
in `COMPOSIZIONE_DISTINTE` e CSV in `NAVISION` quando contiene tubazioni.
`COMPOSIZIONE_DISTINTE/<commessa>_Distinta articoli_errori.xlsx`
raccoglie le righe con E o F vuota e quelle in cui A o B è vuota oppure
B non inizia con il valore di A.
Segnala anche le righe con una quantità diversa da 1, vuota o non numerica
in colonna J (Qtà), e quelle contrassegnate con `X` in colonna O (Obsoleto).
Il controllo quantità accetta anche `1,00` e `1.0` e segnala testi come `1_`.
Ogni riga sorgente viene riportata una sola volta, anche con più anomalie.
Raccoglie le ripetizioni dell'intestazione della riga 3, che vengono
escluse dalle distinte e dal controllo della colonna Q.
Se un valore compare in oltre la metà delle celle Q (Designazione 3)
compilate, il controllo segnala tutte le righe con valori Q compilati discordanti.
Il conteggio comprende macchina e kit insieme. Senza maggioranza assoluta, Q non genera segnalazioni.
Il file errori comprende sia le righe macchina sia quelle dei kit.

## Storico

La cartella `STORICO_DISTINTE_MACCHINA` contiene le copie senza le righe kit.
Ogni kit ha una cartella `STORICO_DISTINTE_KIT` per le proprie righe.
`STORICO` contiene le copie complete del file d'ingresso, con le righe
macchina e kit, e registra una nuova versione quando cambiano le intestazioni o i dati.
Le copie usano il nome del file d'ingresso seguito dal numero di versione.
Per `Distinta articoli A21.xlsx`,
la prima copia è `Distinta articoli A21_0.xlsx`, poi `Distinta articoli A21_1.xlsx`.
La numerazione prosegue dall'ultima versione presente anche se usa il vecchio nome.
Al primo utilizzo, una cartella `STORICO_DISTINTE` esistente viene rinominata
se la nuova cartella non esiste ancora.

Nei report delle modifiche, il foglio `0` conserva i contenuti e l'impaginazione del modello. Il programma compila il foglio `1` predisposto nel modello con le differenze tra gli storici `_0` e `_1`. Per ogni versione successiva aggiunge un foglio con il numero dello storico, per esempio `2` per le differenze tra `_1` e `_2`.

### Recupero del report macchina e dei report kit

Il programma archivia la versione della distinta prima di pubblicare il report.
Se il salvataggio si interrompe, chiudere il file eventualmente aperto e rilanciare
l’elaborazione. Il programma ricostruisce i confronti mancanti dalle versioni
consecutive dello storico macchina o kit, anche se la distinta non è cambiata.
Se manca tutto il report, usa il modello selezionato. Eventuali annotazioni
manuali del file cancellato non sono presenti negli storici.

Se una vecchia elaborazione ha già scritto un foglio senza archiviare la relativa
versione, il programma verifica i valori del confronto prima di completare lo
storico. Se i dati divergono, conserva il foglio e segnala il conflitto.
Per ricostruire un confronto servono entrambe le versioni originali. Se manca
una versione necessaria o la numerazione è ambigua, verificare gli archivi.

Il confronto dei report copre le colonne da A a R. Le righe con la stessa posizione (colonne A–E) mostrano i campi cambiati e il valore precedente tra parentesi. Nei report macchina e kit le aggiunte sono verdi e le rimozioni rosse da A a R, comprese le celle vuote. Il codice articolo abbinato resta giallo sia sulla riga aggiunta sia su quella rimossa. Se scompare l'ultima riga di un luogo, vengono eliminati gli export di quel luogo. Lo storico del kit registra anche la rimozione dell'ultimo articolo.

La matrice di regressione si esegue con `python -m unittest discover -s tests -v`.
