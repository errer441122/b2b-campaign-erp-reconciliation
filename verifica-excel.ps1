# Collaudo di campagna-ordini.xlsx con Excel per Windows.
#   .\verifica-excel.ps1              tutto
#   .\verifica-excel.ps1 -Parte 2     una parte sola: 1 casi e costi, 2 decisioni, 3 dati e regole, 4 dati a caso
# Apre il foglio in sola lettura, confronta ogni lead con casi-attesi.csv, cambia dati, regole e decisioni in memoria
# e controlla che cosa si sposta. In fondo lo riempie di dati a caso: lead ed euro devono quadrare sempre. Chiude senza salvare.
param([int[]]$Parte = 1..4, [int]$Giri = 6)
$ErrorActionPreference = 'Stop'
$qui = Split-Path -Parent $MyInvocation.MyCommand.Path
$attesi = Import-Csv (Join-Path $qui 'casi-attesi.csv') -Delimiter ';' -Encoding UTF8
$script:ok = 0; $script:errori = @()
function Controlla($nome, $ottenuto, $atteso) {
  if ("$ottenuto" -eq "$atteso") { $script:ok++ } else { $script:errori += "$nome : atteso '$atteso', ottenuto '$ottenuto'" }
}
function Giorno([string]$g) { [double]([datetime]$g).ToOADate() }
function Euro([string]$t) { [double]::Parse($t, [Globalization.CultureInfo]::InvariantCulture) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open((Join-Path $qui 'campagna-ordini.xlsx'), 0, $true); $xl.Calculation = -4135
  $fRie, $fCos, $fDec, $fScr, $fCom, $fLead, $fCrm, $fOrd, $fReg = 'Riepilogo', 'Costo per cliente', 'Da decidere', 'Decisioni', 'Per i commerciali', 'Lead', 'CRM', 'Ordini', 'Regole' | ForEach-Object { $wb.Worksheets.Item($_) }
  $n = $attesi.Count; $fine = 5 + $n
  function Ricalcola {
    $xl.CalculateFull(); $script:vLead = $fLead.Range('A6:BC1005').Value2; $script:vRie = $fRie.Range('A12:R33').Value2; $script:vCos = $fCos.Range('A11:K31').Value2
    $script:riga = @{}; for ($r = 1; $r -le 1000; $r++) { $k = "$($script:vLead[$r, 1])"; if ($k -ne '' -and -not $script:riga.ContainsKey($k)) { $script:riga[$k] = $r } }
  }
  function Lead($id) { 5 + $script:riga[$id] }
  function Esito($id) { $script:vLead[$script:riga[$id], 10] }
  function Attr($id) { $v = [double]$script:vLead[$script:riga[$id], 13]; [math]::Round($v, 2) }
  function Perche($id) { "$($script:vLead[$script:riga[$id], 11])" }
  function Tot($col) { $v = $script:vRie[1, $col]; if ($v -is [double]) { [math]::Round($v, 2) } else { $v } }
  function Camp($nome, $col) { for ($r = 3; $r -le 22; $r++) { if ("$($script:vRie[$r, 1])" -eq $nome) { $v = $script:vRie[$r, $col]; return $(if ($v -is [double]) { [math]::Round($v, 2) } else { $v }) } } }
  function Costo($nome, $col) { for ($r = 1; $r -le 21; $r++) { if ("$($script:vCos[$r, 1])" -eq $nome) { $v = $script:vCos[$r, $col]; return $(if ($v -is [double]) { [math]::Round($v, 2) } else { $v }) } } }
  function Righe($foglio) { @($foglio.Range('A6:A1005').Value2 | Where-Object { "$_" -ne '' }).Count }
  function InLista($foglio, $id) { @($foglio.Range('A6:A1005').Value2) -contains $id }
  function Errori { $k = 0; foreach ($f in $fLead, $fCrm, $fOrd, $fRie, $fCos, $fDec, $fScr, $fCom) { foreach ($v in $f.UsedRange.Value2) { if ($v -is [int] -and $v -lt -2146826000) { $k++ } } }; $k }
  function Scrivi($foglio, $r, $valori) { $c = 1; foreach ($v in $valori) { if ($v -is [string]) { $foglio.Cells.Item($r, $c).Value2 = [string]$v } elseif ($null -ne $v) { $foglio.Cells.Item($r, $c).Value2 = [double]$v }; $c++ } }
  function Zona($foglio, $righe, $da = 6) { $a = [object[,]]::new($righe.Count, $righe[0].Count); for ($i = 0; $i -lt $righe.Count; $i++) { for ($j = 0; $j -lt $righe[0].Count; $j++) { $v = $righe[$i][$j]; if ($v -is [string]) { $a[$i, $j] = [string]$v } elseif ($null -ne $v) { $a[$i, $j] = [double]$v } } }; $z = $foglio.Range("A${da}:$([char](64 + $righe[0].Count))$($da - 1 + $righe.Count)"); $z.Value2 = [object[,]]$a }
  function Libera($foglio) { $r = 6; while ("$($foglio.Cells.Item($r, 1).Value2)" -ne '') { $r++ }; $r }
  function Decidi($r, $id, $esito, $piva, $segue) { Scrivi $fScr $r @([string]$id, $esito, $piva, $segue, 'prova') }
  function Quadra($nome) { Controlla "$nome : i lead quadrano" (Tot 11) 'sì'; Controlla "$nome : gli euro quadrano" (Tot 18) 'sì' }
  $somma = 0; foreach ($a in $attesi) { $somma += Euro $a.Attribuibili }
  Ricalcola

  if ($Parte -contains 1) {
  # 1. ogni caso: esito, importo attribuibile, permesso, e un perche' scritto
  foreach ($a in $attesi) {
    Controlla "$($a.ID) esito ($($a.Caso))" (Esito $a.ID) $a.Esito
    Controlla "$($a.ID) attribuibili ($($a.Caso))" (Attr $a.ID) ([math]::Round((Euro $a.Attribuibili), 2))
    Controlla "$($a.ID) permesso ($($a.Caso))" $vLead[$riga[$a.ID], 15] $a.'Si può contattare'
    Controlla "$($a.ID) ha un perche'" ((Perche $a.ID).Length -gt 5) $true
  }
  # 2. il riepilogo quadra, nessun lead si perde, nessuna formula in errore
  for ($r = 1; $r -le 22; $r++) { if ("$($vRie[$r, 1])" -ne '') { Controlla "Riepilogo, $($vRie[$r, 1]): quadra" $vRie[$r, 11] 'sì' } }
  Controlla 'totale lead' (Tot 2) $n
  foreach ($k in @(@(3, 'Da correggere'), @(4, 'Escluso'), @(5, 'Doppione'), @(6, 'Da decidere'), @(7, 'Già cliente'), @(8, 'Già in trattativa'), @(9, 'Tornato'), @(10, 'Nuovo'))) {
    Controlla "totale $($k[1])" (Tot $k[0]) (@($attesi | Where-Object { $_.Esito -eq $k[1] }).Count)
  }
  Controlla 'totale attribuibili' (Tot 13) ([math]::Round($somma, 2))
  foreach ($k in @(@(17, 53767.5, 'tutti gli ordini dopo, una volta sola'), @(14, 4000, 'di chi e'' tornato'), @(15, 21000, 'di clienti e trattative'), @(16, 6000, 'da decidere'))) { Controlla "totale $($k[2])" (Tot $k[0]) $k[1] }
  Controlla 'gli euro quadrano' (Tot 18) 'sì'
  Controlla 'ordini da correggere' $fRie.Range('E8').Value2 4
  Controlla 'nessun avviso di righe oltre il limite' $fRie.Range('A3').Value2 ''
  Controlla 'formule in errore' (Errori) 0
  # 3. le due liste
  Controlla 'righe Da decidere' (Righe $fDec) (@($attesi | Where-Object { $_.Esito -in 'Da decidere', 'Da correggere' }).Count)
  Controlla 'righe Per i commerciali' (Righe $fCom) (@($attesi | Where-Object { $_.'Si può contattare' -eq 'sì' -and $_.Esito -in 'Nuovo', 'Tornato', 'Già cliente', 'Già in trattativa' }).Count)
  foreach ($a in $attesi) { if ($a.'Si può contattare' -ne 'sì') { Controlla "$($a.ID) senza permesso non va ai commerciali" (InLista $fCom $a.ID) $false } }
  foreach ($a in $attesi) { if ($a.Esito -in 'Da decidere', 'Da correggere', 'Doppione', 'Escluso') { Controlla "$($a.ID) $($a.Esito) non va ai commerciali" (InLista $fCom $a.ID) $false } }
  $v = $fCom.Range('A6:H200').Value2; for ($r = 1; $r -le 195; $r++) { if ($v[$r, 1] -eq 'L14') { Controlla 'L14 email tronca: segnalata' $v[$r, 5] 'email da correggere' } }
  $v = $fDec.Range('A6:J18').Value2; for ($r = 1; $r -le 13; $r++) { Controlla "$($v[$r, 1]) dice chi decide" ("$($v[$r, 8])" -ne '') $true; Controlla "$($v[$r, 1]) dice come si chiude" ("$($v[$r, 9])".Length -gt 10) $true }

  # 4. quanto e' costato un cliente nuovo
  foreach ($k in @(@('Totale', 15500, 31, 1, 10, 1550, 1.47, 3.47), @('Fiera Bologna', 9500, 11, 0, 4, 2375, 1.38, 2.02), @('LinkedIn Q2', 4800, 10, 1, 2, 2400, 0.65, 7.11), @('Newsletter listino', 1200, 11, 0, 4, 300, 5.4, 15.4))) {
    $j = 1; foreach ($c in 2, 3, 5, 6, 7, 9, 10) { Controlla "$($k[0]), costi colonna $c" (Costo $k[0] $c) $k[$j]; $j++ }
  }
  Controlla 'Fiera Bologna: numeri definitivi 180 giorni dopo l''ultimo lead' (Costo 'Fiera Bologna' 11) (Giorno '2026-12-09')
  $fReg.Range('B10').ClearContents() | Out-Null; Ricalcola
  Controlla 'costo mancante: lo dice' (Costo 'LinkedIn Q2' 2) 'manca'; Controlla 'costo mancante: niente totale a meta''' (Costo 'Totale' 2) 'manca un costo'; Controlla 'costo mancante: niente resa' (Costo 'Totale' 9) '—'; Controlla 'costo mancante: gli ordini restano' (Costo 'Totale' 8) 22767.5
  $fReg.Range('B10').Value2 = [double]0; Ricalcola; Controlla 'costo zero: nessuna divisione' (Costo 'LinkedIn Q2' 9) '—'; Controlla 'costo zero: formule in errore' (Errori) 0; $fReg.Range('B10').Value2 = [double]4800
  $i = 12; foreach ($c in 'Webinar', 'Catalogo', 'Partner') { $fReg.Range("A$i").Value2 = [string]$c; $i++ }; $fLead.Range("C$(Lead 'L02')").Value2 = 'Partner'; Ricalcola
  Controlla 'sesta campagna: ha la sua riga' (Camp 'Partner' 2) 1; Controlla 'sesta campagna: non finisce tra quelle mancanti' $vRie[2, 2] 1; Controlla 'sesta campagna: anche nei costi' (Costo 'Partner' 3) 1; Quadra 'sesta campagna'
  $fLead.Range("C$(Lead 'L02')").Value2 = 'Fiera Bologna'; $fReg.Range('A12:A14').ClearContents() | Out-Null
  }

  if ($Parte -contains 2) {
  # 5. una persona decide: il caso si chiude e gli euro vanno al loro posto
  Decidi 6 'L29' 'Nuovo'; Ricalcola
  Controlla 'L29 alla fiera: attribuibili' (Tot 13) 28767.5; Controlla 'L29 alla fiera: niente di fermo' (Tot 16) 0; Controlla 'L29 alla fiera: L30 si chiude da solo' (Esito 'L30') 'Nuovo'; Controlla 'e non prende l''ordine' (Attr 'L30') 0
  Controlla 'la lista scende da 13 a 11' (Righe $fDec) 11; Controlla 'la fiera ha un cliente in piu''' (Costo 'Fiera Bologna' 6) 5; Controlla 'resta scritto chi ha deciso' ((Perche 'L29').Contains('deciso da prova')) $true; Controlla 'controllo ok' $fScr.Range('J6').Value2 'ok'; Controlla 'decisi a mano' $fRie.Range('E9').Value2 1; Quadra 'decisione L29'
  Decidi 7 'L30' 'Nuovo'; Ricalcola; Controlla 'stesso ordine a due campagne: avvisa' $fScr.Range('J7').Value2 'stesso ordine dato a due campagne: lasciane una'; Controlla 'e gli euro non quadrano' (Tot 18) 'NO'
  $fScr.Range('A6:F7').ClearContents() | Out-Null
  Decidi 6 'L26' 'Nuovo'; Ricalcola; Controlla 'ordine dello stesso giorno, arrivato dopo: conta' (Attr 'L26') 1800; Controlla 'e sale il totale' (Tot 17) 55567.5; Quadra 'stesso giorno, dopo'
  $fScr.Range('B6').Value2 = 'Già cliente'; Ricalcola; Controlla 'arrivato prima: gia'' cliente' (Esito 'L26') 'Già cliente'; Controlla 'e non conta' (Attr 'L26') 0; Quadra 'stesso giorno, prima'
  $fScr.Range('A6:F6').ClearContents() | Out-Null; Decidi 6 'L17' $null '01234030003'; Ricalcola; Controlla 'gmail con la partita IVA giusta: decidono le regole' (Esito 'L17') 'Tornato'; Quadra 'partita IVA decisa'
  $fScr.Range('A6:F6').ClearContents() | Out-Null; Decidi 6 'L25' $null 'IT 01234140000'; Decidi 7 'L28' $null $null 'Bianchi'; Decidi 8 'L02' 'Escluso'; Ricalcola
  Controlla 'stesso nome, e'' la stessa azienda' (Esito 'L25') 'Già cliente'; Controlla 'due proprietari: scelto uno, si chiude' (Esito 'L28') 'Nuovo'; Controlla 'e lo segue lui' $vLead[$riga['L28'], 14] 'Bianchi'; Controlla 'escluso a mano' (Esito 'L02') 'Escluso'; Quadra 'tre decisioni'
  $fScr.Range('B6').Value2 = 'Nuovo'; $fScr.Range('C6').ClearContents() | Out-Null; Ricalcola; Controlla 'stesso nome, e'' un''altra' (Esito 'L25') 'Nuovo'
  $fScr.Range('A6:F8').ClearContents() | Out-Null
  Decidi 6 'L99' 'Nuovo'; Decidi 7 'L29' $null '123'; Decidi 8 'L29' 'Nuovo'; Decidi 9 'L10' 'Nuovo'; Decidi 10 'L04' 'Nuovo'; Scrivi $fScr 11 @($null, 'Nuovo'); Decidi 12 'L22'; Ricalcola
  $j = 6; foreach ($k in 'ID non trovato nel foglio Lead', 'partita IVA non valida', 'ID ripetuto: vale la prima riga', 'non si applica: il lead resta Da correggere', 'non si applica: il lead resta Doppione', 'manca l''ID', 'scrivi l''esito, la partita IVA o chi lo segue') { Controlla "decisione sbagliata, riga $j" $fScr.Range("J$j").Value2 $k; $j++ }
  Controlla 'decisioni sbagliate: i numeri non cambiano' (Tot 13) 22767.5; Controlla 'decisioni sbagliate: la lista non cambia' (Righe $fDec) 13
  $fScr.Range('A6:F12').ClearContents() | Out-Null
  }

  if ($Parte -contains 3) {
  # 6. cambio un dato: si sposta solo quello che deve
  $r = Lead 'L02'; $fLead.Range("I$r").Value2 = 'revocato'; Ricalcola
  Controlla 'revoca: L02 esce dalla lista' (InLista $fCom 'L02') $false; Controlla 'revoca: resta nei numeri' (Esito 'L02') 'Nuovo'; $fLead.Range("I$r").Value2 = 'sì'
  $lib = Libera $fOrd; Scrivi $fOrd $lib @([double]9001, (Giorno '2026-04-01'), 'Corsi Tech', $null, 'aldo@corsitech.example', 'Ordine', [double]100); Ricalcola
  Controlla 'un ordine precedente: L02 diventa gia'' cliente' (Esito 'L02') 'Già cliente'
  $fOrd.Range("B$lib").Value2 = Giorno '2026-06-20'; Ricalcola; Controlla 'lo stesso ordine dopo: L02 nuovo' (Esito 'L02') 'Nuovo'; Controlla 'e attribuibile' (Attr 'L02') 100
  $fOrd.Range("F$lib").Value2 = 'Annullato'; Ricalcola; Controlla 'annullato: attribuibile zero' (Attr 'L02') 0
  $fOrd.Range("F$lib").Value2 = 'OV'; Ricalcola; Controlla 'tipo di documento sconosciuto: segnalato' $fOrd.Range("V$lib").Value2 'tipo non riconosciuto: aggiungilo in Regole'
  $fOrd.Range("F$lib").Value2 = 'Nota di credito'; Ricalcola; Controlla 'nota di credito senza ordine: segnalata' $fOrd.Range("V$lib").Value2 'nota di credito senza il suo ordine: non conta'; Controlla 'e non toglie niente' (Attr 'L02') 0
  $fOrd.Range("A${lib}:H${lib}").ClearContents() | Out-Null
  $lib = Libera $fCrm; Scrivi $fCrm $lib @('C900', 'Bruni Macchine', $null, 'capo@brunimacchine.example', 'Segnalazione', 'Conti', 'Trattativa aperta', (Giorno '2026-02-01')); Ricalcola
  Controlla 'trattativa aperta prima: L01' (Esito 'L01') 'Già in trattativa'; Controlla 'ordine non piu'' attribuibile' (Attr 'L01') 0
  Controlla 'chi lo segue resta' $vLead[$riga['L01'], 14] 'Conti'; Controlla 'la fonte originale resta' ((Perche 'L01').Contains('Segnalazione')) $true
  $fCrm.Range("A${lib}:I${lib}").ClearContents() | Out-Null

  # 7. quello che succede negli export veri
  $lib = Libera $fOrd; Scrivi $fOrd $lib @([double]7001, (Giorno '2026-07-02'), 'Corsi Tech', $null, 'aldo@corsitech.example', 'Ordine', [double]300); Ricalcola
  Controlla 'stesso numero, altra azienda: sono due ordini' (Attr 'L02') 300; Controlla 'e il primo resta' (Attr 'L01') 8000
  $fOrd.Range("F$lib").Value2 = 'Annullato'; Ricalcola; Controlla 'annullato di un''altra azienda con lo stesso numero: non tocca il mio' (Attr 'L01') 8000
  Scrivi $fOrd $lib @([double]7001, (Giorno '2026-08-02'), 'Bruni Macchine Srl', '01234010005', $null, 'Ordine', [double]500); $fOrd.Range("E$lib").ClearContents() | Out-Null; Ricalcola; Controlla 'la numerazione riparte: stessa azienda, altra data, conta' (Attr 'L01') 8500
  $fOrd.Range("A${lib}:H${lib}").ClearContents() | Out-Null
  $r = Lead 'L02'; $fLead.Range("H$r").Value2 = 'DE 123.456.789'; Scrivi $fOrd $lib @([double]9002, (Giorno '2026-07-02'), 'Corsi Tech GmbH', 'DE123456789', $null, 'Ordine', [double]4000); Ricalcola
  Controlla 'cliente estero: lo lega la partita IVA con la sigla' (Attr 'L02') 4000; $fLead.Range("H$r").ClearContents() | Out-Null; $fOrd.Range("A${lib}:H${lib}").ClearContents() | Out-Null
  $r = Libera $fLead; Scrivi $fLead $r @('L61', (Giorno '2026-07-20'), 'Newsletter listino', 'email', 'Bea Bruni', 'bea@brunimacchine.example', 'Bruni Macchine', $null, 'sì'); Ricalcola
  Controlla 'cliente nato alla fiera, poi iscritto alla newsletter: l''ordine resta alla fiera' (Attr 'L01') 8000; Controlla 'e la newsletter lo vede cliente' (Esito 'L61') 'Già cliente'; Quadra 'fiera e poi newsletter'
  $fLead.Range("A$r").Value2 = 'L02'; Ricalcola; Controlla 'ID ripetuto: da correggere' (Esito 'L02') 'Da correggere'; $fLead.Range("A$r").ClearContents() | Out-Null; Ricalcola
  Controlla 'manca l''ID: da correggere' $fLead.Range("J$r").Value2 'Da correggere'; $fLead.Range("A${r}:I${r}").ClearContents() | Out-Null
  $g0 = Giorno '2026-06-01'; Zona $fLead @(0..199 | ForEach-Object { , @("M$_", $g0, 'Fiera Bologna', 'fiera', "Persona $_", "p@ditta$_.example", "Ditta $_", $null, 'sì') }) $r; Ricalcola; Controlla 'oltre 150 contatti: nessuno sparisce dalla lista' (Righe $fCom) 239; $fLead.Range("A${r}:I$($r + 199)").ClearContents() | Out-Null
  $fOrd.Range('A5006').Value2 = [double]1; Ricalcola; Controlla 'righe oltre il limite: avvisa' ("$($fRie.Range('A3').Value2)".StartsWith('ATTENZIONE')) $true; $fOrd.Range('A5006').ClearContents() | Out-Null

  # 8. cambio una regola
  $fReg.Range('B4').Value2 = 210; Ricalcola; Controlla 'finestra 210: ordine a 204 giorni' (Attr (($attesi | Where-Object { $_.Caso -like 'Ordine dopo 204*' }).ID)) 5200
  $fReg.Range('B4').Value2 = 180; $fReg.Range('B5').Value2 = 100; Ricalcola; Controlla 'fermo da 100 giorni: il caso dei 180 giorni diventa Tornato' (Esito (($attesi | Where-Object { $_.Caso -like 'Ultimo ordine esattamente*' }).ID)) 'Tornato'
  $fReg.Range('B5').Value2 = 180; $fReg.Range('D10').Value2 = 'corsitech.example'; Ricalcola; Controlla 'dominio interno aggiunto: L02 escluso' (Esito 'L02') 'Escluso'; $fReg.Range('D10').ClearContents() | Out-Null
  $fReg.Range('A9').Value2 = 'Altro nome'; Ricalcola; Controlla 'campagna tolta dall''elenco: i lead non si perdono' (Tot 2) $n; Quadra 'campagna tolta dall''elenco'; $fReg.Range('A9').Value2 = 'Fiera Bologna'

  # 9. stessi dati in un altro ordine, con una decisione gia' scritta: stessi risultati
  Decidi 6 'L29' 'Nuovo'
  $zona = $fLead.Range("A6:I$fine"); $copia = $zona.Value2
  for ($i = 1; $i -le $n; $i++) { for ($j = 1; $j -le 9; $j++) { $v = $copia[($n + 1 - $i), $j]; $cella = $fLead.Cells.Item(5 + $i, $j); if ($null -eq $v) { $cella.ClearContents() | Out-Null } elseif ($v -is [string]) { $cella.NumberFormat = '@'; $cella.Value2 = [string]$v } else { $cella.Value2 = [double]$v } } }
  Ricalcola; Controlla 'righe al contrario: la decisione segue il suo lead' (Tot 13) 28767.5; $fScr.Range('A6:F6').ClearContents() | Out-Null; Ricalcola
  foreach ($a in $attesi) { Controlla "$($a.ID) righe al contrario" (Esito $a.ID) $a.Esito }
  Quadra 'righe al contrario'; Controlla 'attribuibili con le righe al contrario' (Tot 13) ([math]::Round($somma, 2))
  # 10. manca un export intero
  $fOrd.Range('A6:H5005').ClearContents() | Out-Null; Ricalcola
  Controlla 'senza ordini: nessun importo' (Tot 17) 0; Quadra 'senza ordini'; Controlla 'senza ordini: formule in errore' (Errori) 0
  $fCrm.Range('A6:I3005').ClearContents() | Out-Null; $fLead.Range('A6:I1005').ClearContents() | Out-Null; Ricalcola
  Controlla 'tutto vuoto: zero lead' (Tot 2) 0; Controlla 'tutto vuoto: formule in errore' (Errori) 0
  }

  if ($Parte -contains 4) {
  # 11. dati a caso, con omonimi, annulli, note di credito e numeri ripetuti: lead ed euro quadrano sempre
  $caso = New-Object Random 7; $camp = 'Fiera Bologna', 'LinkedIn Q2', 'Newsletter listino', 'Webinar', 'Catalogo', 'Partner', 'Annunci'; $i = 9; foreach ($c in $camp) { $fReg.Range("A$i").Value2 = [string]$c; $fReg.Range("B$i").Value2 = [double](500 * $i); $i++ }
  function Piva([int]$k) { $b = '{0:0000000000}' -f (12340000 + $k * 7); $s = 0; for ($i = 0; $i -lt 10; $i++) { $c = [int]"$($b[$i])"; if ($i % 2) { $c *= 2; if ($c -gt 9) { $c -= 9 } }; $s += $c }; if ($k % 7 -eq 3) { "DE$(100000000 + $k * 137)" } else { "$b$((10 - $s % 10) % 10)" } }
  $fLead.Range('H6:H1005').NumberFormat = '@'; $fCrm.Range('C6:C3005').NumberFormat = '@'; $fOrd.Range('D6:D5005').NumberFormat = '@'; $g0 = Giorno '2026-01-01'; $iva = 0..160 | ForEach-Object { Piva $_ }
  for ($g = 1; $g -le $Giri; $g++) {
    $fScr.Range('A6:F305').ClearContents() | Out-Null
    Zona $fLead @(1..300 | ForEach-Object { $k = $caso.Next(120); $p = $caso.Next(1, 4); , @("L$_", $(if ($caso.Next(40)) { $g0 + $caso.Next(200) } else { 'boh' }), $(if ($caso.Next(50)) { $camp[$caso.Next(7)] } else { '' }), 'x', "Persona $p", "p$p@$(if ($k % 11 -eq 5) { 'gmail.com' } else { "azienda$k.example" })", "Azienda $k", $(if ($caso.Next(3)) { $null } else { $iva[$k] }), 'sì') })
    Zona $fCrm @(1..250 | ForEach-Object { $k = $caso.Next(160); , @("C$_", "Azienda $k", $(if ($caso.Next(3)) { $iva[$k] } else { $null }), "x@azienda$k.example", 'Sito', ('Bianchi', 'Conti')[$caso.Next(2)], ('Contatto', 'Offerta inviata', 'Cliente', 'Persa')[$caso.Next(4)], ($g0 + $caso.Next(-200, 250)), $null) })
    Zona $fOrd @(1..700 | ForEach-Object { $k = $caso.Next(160); $t = ('Ordine', 'Ordine', 'Ordine', 'Ordine', 'Nota di credito', 'Annullato')[$caso.Next(6)]; , @([double]$caso.Next(1, 560), ($g0 + $caso.Next(-300, 420)), "Azienda $k", $(if ($caso.Next(4)) { $iva[$k] } else { $null }), $(if ($caso.Next(3)) { "x@azienda$k.example" } else { $null }), $t, [double]$caso.Next(100, 9000), $(if ($t -eq 'Nota di credito') { [double]$caso.Next(1, 560) } else { $null })) })
    Ricalcola; Quadra "dati a caso, giro $g"
    $fatte = @{}; $r = 6; for ($i = 1; $i -le 300; $i++) { if ($vLead[$i, 10] -eq 'Da decidere' -and $caso.Next(2) -and $r -lt 200) { $e = ('Nuovo', 'Già cliente', 'Tornato', 'Già in trattativa', 'Escluso')[$caso.Next(5)]; $x = "$($vLead[$i, 24])"; if ($e -eq 'Nuovo') { if ($fatte[$x]) { continue }; $fatte[$x] = 1 }; Decidi $r $vLead[$i, 1] $e; $r++ } }
    Ricalcola; Quadra "dati a caso con $($r - 6) decisioni, giro $g"; Controlla "dati a caso, giro $g : costi e riepilogo dicono lo stesso" (Costo 'Totale' 8) (Tot 13); if ($g -eq 1) { Controlla 'dati a caso: formule in errore' (Errori) 0 }
  }
  }
} finally {
  if ($wb) { $wb.Close($false) }
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
$script:errori | ForEach-Object { Write-Output "DIVERSO  $_" }
Write-Output "$($script:ok) controlli superati, $($script:errori.Count) falliti"
