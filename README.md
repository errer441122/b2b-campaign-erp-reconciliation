# B2B Campaign-to-Order Reconciliation (Marketing, CRM & ERP)

> **English summary (full README in Italian below)** · [Open the live page in English](https://errer441122.github.io/b2b-campaign-erp-reconciliation/?lang=en) · *Split out from [`digital-campaign-performance-dashboard`](https://github.com/errer441122/digital-campaign-performance-dashboard) so the B2B Excel reconciliation workbook and the UCI CRM retention/RFM analysis each live in their own focused repository.*
> - **Problem:** At quarter end, marketing counts campaign leads, sales tracks deals and finance counts ERP orders — none of the three systems agree on which orders came from campaigns.
> - **How it works:** A macro-free, AI-free Excel workbook reconciles three exports (campaign leads, CRM contacts, ERP orders) with 8 fixed rules (VAT/domain matching, cancelled orders, credit notes, existing vs. new accounts, 180-day window) and sends ambiguous cases to a named owner.
> - **Verification & limits:** Simulated dataset of 60 dirty edge cases verified across 368 automated Windows Excel COM checks (`verifica-excel.ps1`) and CI formula checks across every sheet (`tests/test_foglio.py`).

**Problema.** Riunione di fine trimestre: il marketing conta 60 lead, il commerciale le trattative, l'amministrazione gli ordini. Nessuno dei tre programmi sa quali ordini vengono dalle campagne.

**Entra.** Tre export: lead delle campagne, contatti del CRM, ordini del gestionale.

**Succede.** Otto regole fisse in un foglio Excel, una colonna per regola. Nessuna macro, nessuna AI: ogni domanda ha una sola risposta giusta, oppure la decide una persona.

**Esce.** Una tabella che quadra, la lista per i commerciali e i casi da decidere con il nome di chi decide.

[![Il riepilogo: 53.768 euro di ordini dopo un lead, di cui 22.768 di aziende nuove, 25.000 di chi era già cliente o in trattativa, 6.000 da decidere](assets/riepilogo.png)](campagna-ordini.xlsx?raw=true)

**[Scarica il foglio](campagna-ordini.xlsx?raw=true)** · [Provalo in 90 secondi](#provalo-in-90-secondi) · [Le regole](#le-otto-regole) · [Pagina](https://errer441122.github.io/b2b-campaign-erp-reconciliation/) · [Analisi UCI RFM/CLV (repo separato)](https://github.com/errer441122/digital-campaign-performance-dashboard)

> **Dati inventati**, con 60 casi sporchi messi apposta. Nessuna azienda lo ha ancora usato. Qui si misura se i casi vengono gestiti come previsto, non un risultato economico.
>
> **Nota contabile sulla tabella `Riepilogo`:** le righe per singola campagna mostrano tutti gli ordini collegati a ciascuna campagna (`19.150 + 34.140 + 18.478 = 71.768 €`), mentre la riga `Totale` deduplica gli ordini toccati da più campagne (`-18.000 €` di sovrapposizione multi-campagna: Doni Srl `12.000 €` e Dalla Srl `6.000 €`, che finiscono in `Da decidere`) portando il totale univoco a **`53.768 €`**.

## Cosa esce

| Foglio | A chi va | Righe |
| --- | --- | ---: |
| *Riepilogo* | Marketing, commerciale e amministrazione, la stessa tabella | 3 campagne |
| *Per i commerciali* | Chi contattare, chi lo segue già, perché. Solo chi ha detto sì e mai no | 39 |
| *Da decidere* | Domanda precisa, ordini in gioco, chi decide | 13 |
| *Ordini*, colonna V | All'amministrazione: gli ordini che non si leggono | 3 |

## Provalo in 90 secondi

Apri una copia in Excel.

1. Foglio *Lead*, cella **I7**, consenso di Aldo Corsi: scrivi `revocato`. La lista *Per i commerciali* scende da 39 a 38; nel *Riepilogo* Aldo resta tra i nuovi.
2. Foglio *Ordini*, cella **F6**, ordine 7001: scrivi `Annullato`. Gli attribuibili scendono da 22.768 a 14.768 euro.
3. Foglio *Regole*, cella **B4**: 210 al posto di 180. Entrano due ordini arrivati tardi e gli attribuibili salgono a 28.745 euro (con l'ordine 7001 rimesso a `Ordine`).

## Le otto regole

| Regola | Cosa succede | Perché |
| --- | --- | --- |
| **R1 Riga leggibile** | Servono data, campagna e almeno un'email o una partita IVA valida. Altrimenti *Da correggere* | Una data impossibile non si indovina |
| **R2 Interni e prove** | Fuori dal conto | Gonfiano i lead |
| **R3 Stessa persona** | Nella stessa campagna conta la prima riga | Un modulo compilato due volte non sono due lead |
| **R4 Stessa azienda** | Partita IVA valida, o dominio collegato a una partita IVA nel CRM o negli ordini. Nome uguale, gmail, o dominio con più partite IVA: *Da decidere* | Un omonimo non è un cliente |
| **R5 Ordine valido** | Conta una volta, se data e importo si leggono. Annullato vale zero. La nota di credito si toglie dall'ordine a cui si riferisce, anche se arriva dopo | [Nei dati veri](prove/README.md) 275 ordini per £472.927 (inclusi i due più grandi dell'archivio) erano annullati lo stesso giorno |
| **R6 Cosa c'era prima** | Ordini prima del lead: *Già cliente*. Fermo da più di 180 giorni: *Tornato*. Trattativa aperta prima: *Già in trattativa*. Niente: *Nuovo* | [Nei dati veri](prove/README.md) tra il 22 e il 30% dei clienti fermi torna senza nessuna campagna |
| **R7 Attribuzione** | Solo ordini di aziende nuove, nei 180 giorni dopo il lead. Stesso giorno, due campagne, CRM e gestionale in conflitto, due proprietari: *Da decidere* | Due campagne non possono prendersi lo stesso ordine |
| **R8 Contatto** | Va ai commerciali solo chi ha detto sì e non ha detto no in nessun file. Chi ha un proprietario resta a lui | Un sì nel modulo non cancella un no nel CRM |

## Casi sporchi: 60 su 60

[`casi-attesi.csv`](casi-attesi.csv) elenca ogni caso con l'esito previsto. [`verifica-excel.ps1`](verifica-excel.ps1) apre il foglio in Excel, ricalcola, muta dati e regole in memoria, inverte l'ordine delle righe e svuota interi export: **368 controlli superati, 0 falliti** (Windows Excel COM). In CI, [`tests/test_foglio.py`](tests/test_foglio.py) verifica tutti i 60 esiti salvati, la quadratura euro e la compatibilità Excel 2013 su **tutte** le celle con formule.

## Dove si ferma

- 300 lead, 500 contatti CRM, 1.000 ordini. Oltre, o se i file cambiano ogni giorno, serve un'integrazione CRM-ERP / warehouse SQL.
- Una persona alla volta: due copie del foglio sono due verità.
- Dice che un'azienda era nuova e ha ordinato dopo. Non dimostra causalità / incrementalità: per quello servirebbe un gruppo di controllo non contattato.
- Una sola valuta, importi senza IVA.

## Licenza

MIT per il codice e il workbook; dati di riferimento UCI *Online Retail II* CC BY 4.0.
