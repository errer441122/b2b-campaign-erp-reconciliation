# B2B Campaign-to-Order Reconciliation (Marketing, CRM & ERP)

> **English summary** · [Live page in English](https://errer441122.github.io/b2b-campaign-erp-reconciliation/?lang=en) · full guide in Italian below
>
> An Excel workbook, no macros and no AI, for the quarter-end question no single system answers: **which orders really came from the campaigns, and what did each new customer cost?** Paste three exports (campaign leads, CRM contacts, ERP orders) and the cost of each campaign. Eight fixed rules sort every lead; what a rule cannot settle goes to a named person, whose answer closes the case. Invented data, 60 dirty cases on purpose, 527 checks in Excel.

A fine trimestre il marketing conta i lead, il commerciale le trattative, l'amministrazione gli ordini. **Questo foglio dice quali ordini vengono davvero dalle campagne e quanto è costato ogni cliente nuovo.** Tre export e il costo di ogni campagna, nessuna macro, nessuna AI.

[![Costo per cliente nuovo: LinkedIn sembra rendere 7,11 euro per ogni euro speso, ma contando solo le aziende nuove ne rende 0,65](assets/costo-per-cliente.png)](campagna-ordini.xlsx?raw=true)

Nell'esempio LinkedIn sembra rendere 7,11 euro per ogni euro speso. Contando solo le aziende nuove ne rende **0,65**: il resto sono ordini di chi comprava già.

| Chi | Che cosa mette | Che cosa riceve |
| --- | --- | --- |
| **Marketing** | I lead e il costo di ogni campagna | Quanto costa un cliente nuovo, campagna per campagna |
| **Commerciali** | L'export del CRM | Chi chiamare, chi lo segue già, chi non va contattato |
| **Amministrazione** | L'export degli ordini | Gli ordini che non si leggono e i casi che solo lei può chiudere |

**[Scarica il foglio](campagna-ordini.xlsx?raw=true)** · [Provalo in 90 secondi](#provalo-in-90-secondi) · [Con i tuoi file](#con-i-tuoi-file) · [Le regole](#le-otto-regole) · [Pagina](https://errer441122.github.io/b2b-campaign-erp-reconciliation/)

> **Dati inventati**, con 60 casi sporchi messi apposta. Nessuna azienda lo ha ancora usato: qui si misura se i casi vengono gestiti come previsto, non un risultato economico.

**Quando serve.** L'azienda fa fiere, inserzioni e newsletter, ha un CRM e un gestionale, e i due non si parlano. Se il CRM riceve già gli ordini dal gestionale, il report si fa lì e questo foglio non serve.

## Cosa esce

| Foglio | A chi va | Nell'esempio |
| --- | --- | ---: |
| *Riepilogo* | A tutti e tre, la stessa tabella: ogni lead ha un solo esito, ogni ordine si conta una volta | 53.768 € di ordini dopo un lead, 22.768 € di aziende nuove |
| *Costo per cliente* | Al marketing e a chi decide il budget | 1.550 € per cliente nuovo |
| *Da decidere* | Domanda precisa, chi decide, che cosa scrivere per chiudere | 13 casi |
| *Per i commerciali* | Solo chi ha detto sì e mai no | 39 righe |
| *Ordini*, colonna V | All'amministrazione: che cosa non torna nell'export | 4 ordini |

[![Il riepilogo: ogni lead ha un esito e gli euro quadrano](assets/riepilogo.png)](campagna-ordini.xlsx?raw=true)

Se un'azienda arriva da due campagne, il suo ordine compare in tutte e due le righe: per questo la somma delle righe supera il totale, che lo conta una volta.

## Provalo in 90 secondi

Ogni prova parte dal file appena scaricato.

1. **Decidi un caso.** Foglio *Decisioni*, prima riga libera: `L29` nella prima colonna, `Nuovo` nella seconda. I 6.000 euro fermi vanno alla Fiera Bologna, gli attribuibili salgono da 22.768 a 28.768 e un cliente nuovo della fiera scende da 2.375 a 1.900 euro. L'altra campagna si chiude da sola.
2. **Revoca un consenso.** Foglio *Lead*, cella **I7**: scrivi `revocato`. La lista *Per i commerciali* scende da 39 a 38; nel *Riepilogo* il lead resta.
3. **Annulla un ordine.** Foglio *Ordini*, cella **F6**: scrivi `Annullato`. Gli attribuibili scendono da 22.768 a 14.768 euro.
4. **Cambia una regola.** Foglio *Regole*, cella **B4**: 210 al posto di 180. Entrano due ordini arrivati tardi e gli attribuibili salgono a 28.745 euro.

## Con i tuoi file

1. Foglio *Regole*: le campagne con il loro costo, i nomi che il tuo CRM dà alle fasi, i tipi di documento del tuo gestionale, i domini della tua azienda.
2. Incolla i tre export, solo valori, sotto le intestazioni.

| Foglio | Colonne, in quest'ordine | Attenzione a |
| --- | --- | --- |
| *Lead* | ID, data, campagna, canale, nome, email, azienda, partita IVA, consenso | Un ID diverso per riga: serve a ritrovare il caso |
| *CRM* | ID, azienda, partita IVA, email, fonte originale, proprietario, fase, creato il, permesso | «Creato il» è la data in cui si è aperta la trattativa |
| *Ordini* | Numero, data, cliente, partita IVA, email, tipo, importo, rif. ordine | Almeno due anni di ordini: servono a sapere chi comprava già |

3. Guarda il *Riepilogo*: le due colonne «Quadra» devono dire sì.
4. Passa *Da decidere* a chi può rispondere e scrivi le risposte in *Decisioni*. Sono legate all'ID del lead: restano al loro posto anche se il mese dopo incolli un export nuovo.

## Le otto regole

| Regola | Cosa succede | Perché |
| --- | --- | --- |
| **R1 Riga leggibile** | Servono ID, data, campagna e almeno un'email o una partita IVA valida. Altrimenti *Da correggere* | Una data impossibile non si indovina |
| **R2 Interni e prove** | Fuori dal conto | Gonfiano i lead |
| **R3 Stessa persona** | Nella stessa campagna conta la prima riga | Un modulo compilato due volte non sono due lead |
| **R4 Stessa azienda** | Partita IVA valida (estera con la sigla del paese davanti), o dominio collegato a una partita IVA. Nome uguale, gmail, o dominio con più partite IVA: *Da decidere* | Un omonimo non è un cliente |
| **R5 Ordine valido** | Conta una volta: stesso numero, stessa azienda, stessa data. Annullato vale zero. La nota di credito si toglie dal suo ordine; se l'ordine non c'è, si segnala | La numerazione riparte ogni anno. [Nei dati veri](prove/README.md) 275 ordini per £472.927 erano annullati lo stesso giorno |
| **R6 Cosa c'era prima** | Ordini prima del lead: *Già cliente*. Fermo da più di 180 giorni: *Tornato*. Trattativa aperta prima: *Già in trattativa*. Niente: *Nuovo* | [Nei dati veri](prove/README.md) tra il 22 e il 30% dei clienti fermi torna senza nessuna campagna |
| **R7 Attribuzione** | Solo ordini di aziende nuove, nei 180 giorni dopo il lead. Stesso giorno, due campagne, CRM e gestionale in conflitto, due proprietari: *Da decidere* | Due campagne non possono prendersi lo stesso ordine |
| **R8 Contatto** | Va ai commerciali solo chi ha detto sì e non ha detto no in nessun file. Chi ha un proprietario resta a lui | Un sì nel modulo non cancella un no nel CRM |

Una risposta scritta in *Decisioni* vale più delle regole, e resta scritto chi l'ha data.

## Come è stato provato

[`verifica-excel.ps1`](verifica-excel.ps1) apre il foglio in Excel, confronta i [60 casi sporchi](casi-attesi.csv) con l'esito previsto, cambia dati, regole e decisioni, inverte le righe, svuota interi export: **527 controlli superati, 0 falliti**. In LibreOffice i risultati sono gli stessi. A ogni modifica [`tests/test_foglio.py`](tests/test_foglio.py) ricontrolla i 60 esiti, la quadratura e i costi, e che ogni formula funzioni anche in Excel 2013.

L'ultima parte riempie il foglio di dati a caso, con omonimi, annulli e numeri ripetuti. È quella che ha trovato l'errore più serio: nella versione precedente gli euro non quadravano in 12 prove su 16, perché una nota di credito senza il suo ordine si contava una volta per campagna.

## Dove si ferma

- 1.000 lead, 3.000 contatti, 5.000 ordini, 20 campagne. Se incolli di più, il *Riepilogo* lo scrive in rosso. Se i file cambiano ogni giorno serve un'integrazione tra CRM e gestionale.
- Una persona alla volta: due copie del foglio sono due verità.
- Dice che un'azienda era nuova e ha ordinato dopo. Non dimostra che l'abbia fatto grazie alla campagna: per quello serve un gruppo che non la riceve.
- Conta ordini, non margine. Una sola valuta, importi senza IVA.

## Licenza

MIT per il codice e il foglio. I dati di [`prove/`](prove/README.md) vengono da UCI *Online Retail II*, CC BY 4.0; l'analisi completa di quegli ordini è in [`digital-campaign-performance-dashboard`](https://github.com/errer441122/digital-campaign-performance-dashboard).
