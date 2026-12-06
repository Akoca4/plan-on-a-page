/* =============================================================================
   Plan-on-a-Page (Browser) – Sprachen: Deutsch (Grundtext), English, Türkçe
   POAP.t('deutscher Text {0}', wert) liefert den Text in der gewählten Sprache.
   Feste Texte der Oberfläche werden automatisch übersetzt (auch neu eingefügte).
   ============================================================================= */
'use strict';
(function () {
const POAP = window.POAP = window.POAP || {};
const LS = 'poap_lang';
POAP.LANGS = [['de', 'Deutsch'], ['en', 'English'], ['tr', 'Türkçe']];
let lang = 'de';
try { const v = localStorage.getItem(LS); if (v && /^(de|en|tr)$/.test(v)) lang = v; } catch (e) { /* ohne Speicher */ }
Object.defineProperty(POAP, 'lang', { get: () => lang });

// Wörterbuch: 'Deutsch': ['English', 'Türkçe']
const D = {
  // ---------- Kopfleiste / Start
  'Browser-Version 20': ['Browser version 20', 'Tarayıcı sürümü 20'],
  'Noch keine Daten geladen.': ['No data loaded yet.', 'Henüz veri yüklenmedi.'],
  'Sprache': ['Language', 'Dil'],
  'Quelle': ['Source', 'Kaynak'],
  'Ausgabe': ['Output', 'Çıktı'],
  'Primavera P6 (XER)': ['Primavera P6 (XER)', 'Primavera P6 (XER)'],
  'Microsoft Project (XML)': ['Microsoft Project (XML)', 'Microsoft Project (XML)'],
  'Daten laden…': ['Load data…', 'Veri yükle…'],
  'XER laden…': ['Load XER…', 'XER yükle…'],
  'Projekt laden…': ['Load project…', 'Proje yükle…'],
  'Vorlage laden…': ['Load template…', 'Şablon yükle…'],
  'Vorlage speichern': ['Save template', 'Şablonu kaydet'],
  'PowerPoint erstellen': ['Create PowerPoint', 'PowerPoint oluştur'],
  'Excel erstellen': ['Create Excel', 'Excel oluştur'],
  'Visio erstellen': ['Create Visio', 'Visio oluştur'],
  'Hilfe': ['Help', 'Yardım'],
  'Plan-on-a-Page aus Primavera P6 oder Microsoft Project': ['Plan-on-a-Page from Primavera P6 or Microsoft Project', 'Primavera P6 veya Microsoft Project’ten Plan-on-a-Page'],
  'Alles läuft hier im Browser – die Daten verlassen den Rechner nicht.': ['Everything runs here in the browser – the data never leaves your computer.', 'Her şey burada tarayıcıda çalışır – veriler bilgisayarınızdan çıkmaz.'],
  'Woher kommen die Terminplandaten?': ['Where does the schedule data come from?', 'Termin planı verileri nereden geliyor?'],
  'XER-Datei (Datei > Exportieren > XER)': ['XER file (File > Export > XER)', 'XER dosyası (Dosya > Dışa Aktar > XER)'],
  'XML-Datei (Speichern unter > XML-Format)': ['XML file (Save As > XML format)', 'XML dosyası (Farklı Kaydet > XML biçimi)'],
  'Wo soll der Plan vorbereitet werden?': ['Where should the plan be prepared?', 'Plan nerede hazırlanacak?'],
  'Folien 16:9, alle gleich aufgebaut, je Folie „Zeilen je Seite“ Bänder': ['16:9 slides, all with the same layout, “rows per page” bands per slide', '16:9 slaytlar, hepsi aynı düzende, slayt başına “sayfa başına satır” kadar bant'],
  'Zeilen und Spalten, je „Zeilen je Seite“ Bänder eine A3-Seite mit Titel, + Tabellen': ['Rows and columns, one A3 page with title per “rows per page” bands, + tables', 'Satırlar ve sütunlar, her “sayfa başına satır” bant için başlıklı bir A3 sayfa, + tablolar'],
  'A3-Zeichnungsseiten wie in PowerPoint, normale Visio-Formen': ['A3 drawing pages as in PowerPoint, standard Visio shapes', 'PowerPoint’teki gibi A3 çizim sayfaları, standart Visio şekilleri'],
  'Datei laden': ['Load file', 'Dosya yükle'],
  'Datei hierher ziehen oder': ['Drag the file here or', 'Dosyayı buraya sürükleyin veya'],
  'Datei auswählen…': ['Choose file…', 'Dosya seç…'],
  'XER-Datei aus Primavera P6 (Datei > Exportieren > Primavera PM (XER))': ['XER file from Primavera P6 (File > Export > Primavera PM (XER))', 'Primavera P6’dan XER dosyası (Dosya > Dışa Aktar > Primavera PM (XER))'],
  'Microsoft Project: XML-Datei (in MS Project: Datei > Speichern unter > XML-Format). Eine .mpp kann der Browser nicht lesen.': ['Microsoft Project: XML file (in MS Project: File > Save As > XML format). The browser cannot read an .mpp file.', 'Microsoft Project: XML dosyası (MS Project’te: Dosya > Farklı Kaydet > XML biçimi). Tarayıcı .mpp dosyasını okuyamaz.'],
  'Zuletzt benutzt: {0} → {1} (Einstellungen werden beim Laden übernommen).': ['Last used: {0} → {1} (settings are applied when loading).', 'Son kullanılan: {0} → {1} (ayarlar yüklemede uygulanır).'],
  'Bitte warten …': ['Please wait …', 'Lütfen bekleyin …'],
  // ---------- Registerkarten
  '1. Gruppieren & Sortieren': ['1. Group & Sort', '1. Grupla ve Sırala'],
  '2. Filter': ['2. Filter', '2. Filtre'],
  '3. Meilensteine': ['3. Milestones', '3. Kilometre taşları'],
  '4. Darstellung': ['4. Layout', '4. Görünüm'],
  '5. Vorschau & Ausgabe': ['5. Preview & Output', '5. Önizleme ve Çıktı'],
  // ---------- 1 Gruppieren
  'Gruppieren nach': ['Group by', 'Gruplama ölçütü'],
  '(wie P6 „Group and Sort“: oberste Zeile = oberste Gruppierung)': ['(like P6 “Group and Sort”: top row = top grouping)', '(P6 “Group and Sort” gibi: en üst satır = en üst gruplama)'],
  'Ebene': ['Level', 'Düzey'],
  'Bis Ebene': ['To level', 'Düzeye kadar'],
  'absteigend': ['descending', 'azalan'],
  'Bänder alphabetisch sortieren (aus = Reihenfolge wie in P6)': ['Sort bands alphabetically (off = order as in P6)', 'Bantları alfabetik sırala (kapalı = P6’daki sıra)'],
  'ID / Code anzeigen': ['Show ID / code', 'ID / kodu göster'],
  'Name / Beschreibung anzeigen': ['Show name / description', 'Ad / açıklamayı göster'],
  'Bänder ohne Wert ausblenden': ['Hide bands without a value', 'Değeri olmayan bantları gizle'],
  'Meilensteine ausgeblendeter Bänder im übergeordneten Band zeigen': ['Show milestones of hidden bands in the parent band', 'Gizli bantların kilometre taşlarını üst bantta göster'],
  'Bänder, die nur Meilensteine enthalten, als eigene Zeile zeigen': ['Show bands that contain only milestones as their own row', 'Yalnızca kilometre taşı içeren bantları ayrı satır olarak göster'],
  'Gruppierung anwenden': ['Apply grouping', 'Gruplamayı uygula'],
  'Obergruppe senkrecht links': ['Vertical group on the left', 'Solda dikey üst grup'],
  '(Projektebene)': ['(project level)', '(proje düzeyi)'],
  '(ohne Wert: {0})': ['(no value: {0})', '(değer yok: {0})'],
  '(z. B. Nord / Süd)': ['(e.g. North / South)', '(ör. Kuzey / Güney)'],
  'Name, z. B. Süd': ['Name, e.g. South', 'Ad, ör. Güney'],
  'markierten Bändern zuweisen': ['assign to selected bands', 'seçili bantlara ata'],
  'Zuweisung entfernen': ['remove assignment', 'atamayı kaldır'],
  '[x] = Band wird gezeigt. Klick, Strg+Klick, Umschalt+Klick markiert; Leertaste oder Doppelklick schaltet um.': ['[x] = band is shown. Click, Ctrl+click, Shift+click selects; space bar or double-click toggles.', '[x] = bant gösterilir. Tıklama, Ctrl+tıklama, Shift+tıklama seçer; boşluk tuşu veya çift tıklama değiştirir.'],
  'Bänder': ['Bands', 'Bantlar'],
  'Band': ['Band', 'Bant'],
  'Anfang': ['Start', 'Başlangıç'],
  'Ende': ['Finish', 'Bitiş'],
  'Anz.': ['No.', 'Adet'],
  'Obergruppe': ['Group', 'Üst grup'],
  'alle': ['all', 'tümü'],
  'keine': ['none', 'hiçbiri'],
  'markierte an': ['selected on', 'seçilenler açık'],
  'markierte aus': ['selected off', 'seçilenler kapalı'],
  'gleiche aus': ['same off', 'aynıları kapalı'],
  'gleiche an': ['same on', 'aynıları açık'],
  'hoch': ['up', 'yukarı'],
  'runter': ['down', 'aşağı'],
  'Reihenfolge zurück': ['reset order', 'sırayı sıfırla'],
  '(bitte wählen)': ['(please choose)', '(lütfen seçin)'],
  'Alle': ['All', 'Tümü'],
  'WBS ({0} Ebenen)': ['WBS ({0} levels)', 'WBS ({0} düzey)'],
  '(keine Obergruppe)': ['(no group)', '(üst grup yok)'],
  'nur von Hand zugewiesen': ['assigned manually only', 'yalnızca elle atanan'],
  'aus Code: {0} (+ von Hand)': ['from code: {0} (+ manual)', 'koddan: {0} (+ elle)'],
  '{0} Bänder, {1} sichtbar': ['{0} bands, {1} visible', '{0} bant, {1} görünür'],
  '  ·  Filter aktiv: {0} Aktivitäten': ['  ·  filter active: {0} activities', '  ·  filtre etkin: {0} aktivite'],
  'Bitte genau ein Band markieren.': ['Please select exactly one band.', 'Lütfen tam olarak bir bant seçin.'],
  'Bitte einen Namen eingeben, z. B. Nord.': ['Please enter a name, e.g. North.', 'Lütfen bir ad girin, ör. Kuzey.'],
  'Bitte rechts Bänder markieren.': ['Please select bands on the right.', 'Lütfen sağda bant seçin.'],
  // ---------- 2 Filter
  'Filter aktiv': ['Filter active', 'Filtre etkin'],
  'alle Bedingungen erfüllt (UND)': ['all conditions met (AND)', 'tüm koşullar sağlanır (VE)'],
  'mindestens eine erfüllt (ODER)': ['at least one met (OR)', 'en az biri sağlanır (VEYA)'],
  'auch auf Meilensteine anwenden': ['apply to milestones too', 'kilometre taşlarına da uygula'],
  'Nr': ['No', 'No'],
  'Feld (Parameter)': ['Field (parameter)', 'Alan (parametre)'],
  'Bedingung': ['Condition', 'Koşul'],
  'Wert(e) – mehrere mit ; trennen': ['Value(s) – separate several with ;', 'Değer(ler) – birden fazlasını ; ile ayırın'],
  'Filter prüfen': ['Test filter', 'Filtreyi sına'],
  'Filter leeren': ['Clear filter', 'Filtreyi temizle'],
  'Wie in P6: nur Aktivitäten, die den Filter erfüllen, kommen in den Plan. Feld wählen, ins Wertfeld klicken – rechts erscheinen alle vorhandenen Werte (P6-Reihenfolge, mit Anzahl).': ['As in P6: only activities that meet the filter go into the plan. Choose a field, click into the value box – all existing values appear on the right (P6 order, with count).', 'P6’daki gibi: yalnızca filtreyi sağlayan aktiviteler plana girer. Bir alan seçin, değer kutusuna tıklayın – mevcut tüm değerler sağda görünür (P6 sırası, adetle).'],
  'Werte': ['Values', 'Değerler'],
  'Suche': ['Search', 'Ara'],
  'Wert': ['Value', 'Değer'],
  'Beschreibung': ['Description', 'Açıklama'],
  'Häkchen löschen': ['Clear ticks', 'İşaretleri temizle'],
  'Werte für Zeile {0}: {1}': ['Values for row {0}: {1}', 'Satır {0} için değerler: {1}'],
  'Werte: links in einer Zeile ein Feld wählen': ['Values: choose a field in a row on the left', 'Değerler: soldaki bir satırda alan seçin'],
  '(freie Eingabe – mehrere Werte mit ; trennen)': ['(free input – separate several values with ;)', '(serbest giriş – birden fazla değeri ; ile ayırın)'],
  '{0} von {1} Aktivitäten erfüllen den Filter (davon {2} Meilensteine).': ['{0} of {1} activities meet the filter ({2} of them milestones).', '{1} aktiviteden {0} tanesi filtreyi sağlıyor ({2} tanesi kilometre taşı).'],
  'Filter ist aus – alle Aktivitäten zählen.': ['Filter is off – all activities count.', 'Filtre kapalı – tüm aktiviteler sayılır.'],
  'Aktivitäts-ID': ['Activity ID', 'Aktivite ID'],
  'Aktivitätsname': ['Activity name', 'Aktivite adı'],
  'WBS': ['WBS', 'WBS'],
  'Status': ['Status', 'Durum'],
  'Aktivitätstyp': ['Activity type', 'Aktivite türü'],
  'ist gleich': ['equals', 'eşittir'],
  'ist ungleich': ['not equal', 'eşit değildir'],
  'enthält': ['contains', 'içerir'],
  'enthält nicht': ['does not contain', 'içermez'],
  'beginnt mit': ['starts with', 'ile başlar'],
  'ist leer': ['is empty', 'boştur'],
  'ist nicht leer': ['is not empty', 'boş değildir'],
  'ab / größer gleich': ['from / greater or equal', 'itibaren / büyük eşit'],
  'bis / kleiner gleich': ['until / less or equal', 'kadar / küçük eşit'],
  // ---------- 3 Meilensteine
  'keine Meilensteine': ['no milestones', 'kilometre taşı yok'],
  'alle Meilensteine': ['all milestones', 'tüm kilometre taşları'],
  'unter WBS-Knoten (Name enthält Filter)': ['under WBS node (name contains filter)', 'WBS düğümü altında (ad filtreyi içerir)'],
  'mit Activity Code (Filter = genauer Wert, * = beginnt mit)': ['with activity code (filter = exact value, * = starts with)', 'aktivite koduyla (filtre = tam değer, * = ile başlar)'],
  'Code-Typ': ['Code type', 'Kod türü'],
  'Filter': ['Filter', 'Filtre'],
  'Zuordnung': ['Assignment', 'Atama'],
  'ID beginnt': ['ID starts with', 'ID başlangıcı'],
  'z. B. MS-MS-Bericht; MS-Vorhaben': ['e.g. MS-MS-Bericht; MS-Vorhaben', 'ör. MS-MS-Bericht; MS-Vorhaben'],
  'max./Zeile': ['max./row', 'maks./satır'],
  'Abstand (Tage)': ['Spacing (days)', 'Aralık (gün)'],
  'Monate vor Stichtag': ['Months before data date', 'Veri tarihinden önceki aylar'],
  'Dubletten weglassen': ['Omit duplicates', 'Tekrarları çıkar'],
  'Meilensteine unter dem Balken beschriften': ['Label milestones below the bar', 'Kilometre taşlarını çubuğun altında etiketle'],
  'Beschriftung kürzen (Kennungen entfernen)': ['Shorten labels (remove identifiers)', 'Etiketleri kısalt (tanımlayıcıları kaldır)'],
  'Meilensteine ohne Zuordnung unten in Sammelzeile': ['Unassigned milestones in summary row at the bottom', 'Atanmamış kilometre taşları alttaki toplu satırda'],
  'Symbole': ['Symbols', 'Simgeler'],
  'einheitlich': ['uniform', 'tek tip'],
  'je Wert eines Activity Codes': ['per value of an activity code', 'bir aktivite kodunun her değeri için'],
  'nach Namensmuster': ['by name pattern', 'ad desenine göre'],
  'Sym.-Code': ['Sym. code', 'Simge kodu'],
  'Muster': ['Pattern', 'Desen'],
  'Liste laden / aktualisieren': ['Load / refresh list', 'Listeyi yükle / yenile'],
  'automatisch wählen': ['select automatically', 'otomatik seç'],
  'Suche (Name oder ID)': ['Search (name or ID)', 'Ara (ad veya ID)'],
  'Treffer anhaken': ['tick hits', 'bulunanları işaretle'],
  'Treffer abhaken': ['untick hits', 'bulunanların işaretini kaldır'],
  'Datum': ['Date', 'Tarih'],
  'Name': ['Name', 'Ad'],
  'Zeile im Plan': ['Row in plan', 'Plandaki satır'],
  'Hinweis': ['Note', 'Not'],
  'alle [x]': ['all [x]', 'tümü [x]'],
  'markierte [x]': ['selected [x]', 'seçilenler [x]'],
  'markierte [ ]': ['selected [ ]', 'seçilenler [ ]'],
  'Zeile': ['Row', 'Satır'],
  'markierte hierhin': ['selected to here', 'seçilenleri buraya'],
  'automatisch': ['automatic', 'otomatik'],
  'automatisch (erster Code der Gruppierung)': ['automatic (first code of the grouping)', 'otomatik (gruplamanın ilk kodu)'],
  'nur über die Gruppierung': ['via the grouping only', 'yalnızca gruplama üzerinden'],
  'über Code: {0}': ['via code: {0}', 'kod üzerinden: {0}'],
  '(bitte Zeile wählen)': ['(please choose a row)', '(lütfen satır seçin)'],
  'Übergreifende Meilensteine': ['Cross-project milestones', 'Genel kilometre taşları'],
  'erreicht': ['achieved', 'tamamlandı'],
  'offen': ['open', 'açık'],
  'Dublette': ['duplicate', 'tekrar'],
  'vor Zeitraum': ['before period', 'dönemden önce'],
  'ausgedünnt': ['thinned out', 'seyreltildi'],
  'kein Band': ['no band', 'bant yok'],
  'Sammelzeile': ['summary row', 'toplu satır'],
  'Keine Meilensteine – Quelle wählen und „Liste laden“ klicken.': ['No milestones – choose a source and click “Load list”.', 'Kilometre taşı yok – kaynak seçip “Listeyi yükle”ye tıklayın.'],
  '{0} von {1} Meilensteinen gewählt': ['{0} of {1} milestones selected', '{1} kilometre taşından {0} tanesi seçildi'],
  ' (Einzelauswahl)': [' (individual selection)', ' (tek tek seçim)'],
  ' (automatisch)': [' (automatic)', ' (otomatik)'],
  'Bitte eine Zeile wählen.': ['Please choose a row.', 'Lütfen bir satır seçin.'],
  'Bitte Meilensteine markieren.': ['Please select milestones.', 'Lütfen kilometre taşlarını seçin.'],
  // ---------- 4 Darstellung
  'Titel': ['Title', 'Başlık'],
  'Stempel': ['Stamp', 'Damga'],
  'z. B. INTERN': ['e.g. INTERNAL', 'ör. DAHİLİ'],
  'Zeitraum von': ['Period from', 'Dönem başlangıcı'],
  'bis': ['to', 'bitiş'],
  'Stichtag': ['Data date', 'Veri tarihi'],
  'TT.MM.JJJJ – leer = Data Date / Statusdatum': ['DD.MM.YYYY – empty = data date / status date', 'GG.AA.YYYY – boş = veri tarihi / durum tarihi'],
  'Zeilen je Seite': ['Rows per page', 'Sayfa başına satır'],
  '(Bänder je PowerPoint-Folie, je A3-Seite in Excel und Visio und je Vorschau-Seite)': ['(bands per PowerPoint slide, per A3 page in Excel and Visio and per preview page)', '(PowerPoint slaytı, Excel ve Visio’da A3 sayfa ve önizleme sayfası başına bant)'],
  'Balken dunkel bis Stichtag, hell danach': ['Bars dark up to data date, light afterwards', 'Çubuklar veri tarihine kadar koyu, sonrası açık'],
  'Bänder ohne Aktivität im Zeitraum ausblenden': ['Hide bands without activity in the period', 'Dönemde aktivitesi olmayan bantları gizle'],
  'Zeitachse': ['Time scale', 'Zaman ekseni'],
  'Jahre': ['Years', 'Yıllar'],
  'Jahre + Quartale': ['Years + quarters', 'Yıllar + çeyrekler'],
  'Jahre + Monate': ['Years + months', 'Yıllar + aylar'],
  'Jahre + Monate + Tage': ['Years + months + days', 'Yıllar + aylar + günler'],
  '(Überschrift über den Balken)': ['(heading above the bars)', '(çubukların üstündeki başlık)'],
  'Jan|Feb|Mär|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez': ['Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec', 'Oca|Şub|Mar|Nis|May|Haz|Tem|Ağu|Eyl|Eki|Kas|Ara'],
  'Zeitraster (Excel)': ['Time grid (Excel)', 'Zaman ızgarası (Excel)'],
  'Monat': ['Month', 'Ay'],
  'Quartal': ['Quarter', 'Çeyrek'],
  'automatisch (mehr als 8 Jahre = Quartal)': ['automatic (more than 8 years = quarter)', 'otomatik (8 yıldan fazla = çeyrek)'],
  // ---------- 5 Vorschau
  'Vorschau aktualisieren': ['Refresh preview', 'Önizlemeyi yenile'],
  'Seiten (Zeilen je Seite)': ['Pages (rows per page)', 'Sayfalar (sayfa başına satır)'],
  'alles auf einer Seite': ['everything on one page', 'hepsi tek sayfada'],
  '< vorige': ['< previous', '< önceki'],
  'nächste >': ['next >', 'sonraki >'],
  'Zoom': ['Zoom', 'Yakınlaştır'],
  'Drucken / PDF': ['Print / PDF', 'Yazdır / PDF'],
  'Seite {0} von {1}': ['Page {0} of {1}', 'Sayfa {0} / {1}'],
  '{0} Bänder (Zeilen), {1} Meilensteine, Zeitraum {2} – {3}, Stichtag {4}': ['{0} bands (rows), {1} milestones, period {2} – {3}, data date {4}', '{0} bant (satır), {1} kilometre taşı, dönem {2} – {3}, veri tarihi {4}'],
  '  –  keine Zeilen im Zeitraum.': ['  –  no rows in the period.', '  –  dönemde satır yok.'],
  // ---------- Meldungen
  '{0}  ·  Projekt {1}  ·  {2} {3}  ·  {4} Code-Typen  ·  Data Date {5}': ['{0}  ·  project {1}  ·  {2} {3}  ·  {4} code types  ·  data date {5}', '{0}  ·  proje {1}  ·  {2} {3}  ·  {4} kod türü  ·  veri tarihi {5}'],
  'Vorgänge': ['tasks', 'görev'],
  'Aktivitäten': ['activities', 'aktivite'],
  'Geladen: {0}': ['Loaded: {0}', 'Yüklendi: {0}'],
  ' – letzte Einstellung übernommen.': [' – last settings applied.', ' – son ayarlar uygulandı.'],
  'Fehler beim Laden: {0}': ['Error while loading: {0}', 'Yükleme hatası: {0}'],
  'Fehler in der Vorschau: {0}': ['Error in preview: {0}', 'Önizlemede hata: {0}'],
  'Fehler: {0}': ['Error: {0}', 'Hata: {0}'],
  'Die Datei enthält keine Aktivitäten mit Terminen.': ['The file contains no activities with dates.', 'Dosyada tarihli aktivite yok.'],
  'Keine Zeilen im Darstellungszeitraum.': ['No rows in the display period.', 'Görüntüleme döneminde satır yok.'],
  'Bitte zuerst die Daten laden.': ['Please load the data first.', 'Lütfen önce verileri yükleyin.'],
  'Bitte zuerst die Daten laden, dann die Vorlage.': ['Please load the data first, then the template.', 'Lütfen önce verileri, sonra şablonu yükleyin.'],
  'Quelle gewechselt – bitte neu laden.': ['Source changed – please load again.', 'Kaynak değişti – lütfen yeniden yükleyin.'],
  'Vorlage geladen: {0} – {1} ausgeblendete Bänder.': ['Template loaded: {0} – {1} hidden bands.', 'Şablon yüklendi: {0} – {1} gizli bant.'],
  '{0} erstellt: {1} (im Download-Ordner).': ['{0} created: {1} (in the downloads folder).', '{0} oluşturuldu: {1} (İndirilenler klasöründe).'],
  'PowerPoint-Datei': ['PowerPoint file', 'PowerPoint dosyası'],
  'Visio-Zeichnung': ['Visio drawing', 'Visio çizimi'],
  'Excel-Datei': ['Excel file', 'Excel dosyası'],
  'Eine .mpp-Datei kann der Browser nicht lesen. Bitte in MS Project: Datei > Speichern unter > "XML-Format (*.xml)" und die .xml laden.': ['The browser cannot read an .mpp file. In MS Project please use File > Save As > "XML format (*.xml)" and load the .xml.', 'Tarayıcı .mpp dosyasını okuyamaz. Lütfen MS Project’te Dosya > Farklı Kaydet > "XML biçimi (*.xml)" ile kaydedip .xml dosyasını yükleyin.'],
  'Keine Microsoft-Project-XML-Datei (MSPDI). In MS Project: Datei > Speichern unter > XML-Format. (Eine XML aus Primavera P6 ist keine MS-Project-XML – für P6 bitte die XER nehmen.)': ['Not a Microsoft Project XML file (MSPDI). In MS Project: File > Save As > XML format. (An XML from Primavera P6 is not an MS Project XML – for P6 please use the XER.)', 'Microsoft Project XML dosyası değil (MSPDI). MS Project’te: Dosya > Farklı Kaydet > XML biçimi. (Primavera P6’dan bir XML, MS Project XML’i değildir – P6 için lütfen XER kullanın.)'],
  // ---------- Bericht (PowerPoint / Excel / Visio / Vorschau)
  'Projekt {0}  |  Quelle: {1}  |  Zeilen: {2}{3}': ['Project {0}  |  Source: {1}  |  Rows: {2}{3}', 'Proje {0}  |  Kaynak: {1}  |  Satırlar: {2}{3}'],
  'Stand: {0}': ['As of: {0}', 'Durum: {0}'],
  'Stichtag {0}': ['Data date {0}', 'Veri tarihi {0}'],
  'Q': ['Q', 'Ç'],
  'JFMAMJJASOND': ['JFMAMJJASOND', 'OŞMNMHTAEEKA'],
  'Balken:': ['Bars:', 'Çubuklar:'],
  'bis Stichtag': ['up to data date', 'veri tarihine kadar'],
  'ab Stichtag': ['after data date', 'veri tarihinden sonra'],
  'Balken = frühester Anfang bis spätestes Ende aller Aktivitäten der Zeile': ['Bar = earliest start to latest finish of all activities in the row', 'Çubuk = satırdaki tüm aktivitelerin en erken başlangıcından en geç bitişine'],
  'Balken = frühester Anfang bis spätestes Ende aller Aktivitäten der Zeile (monatsgenau)': ['Bar = earliest start to latest finish of all activities in the row (to the month)', 'Çubuk = satırdaki tüm aktivitelerin en erken başlangıcından en geç bitişine (ay hassasiyetinde)'],
  'Meilensteine:': ['Milestones:', 'Kilometre taşları:'],
  'Meilensteine:  (Notiz an der Symbolzelle = Datum, ID, Name)': ['Milestones:  (note on the symbol cell = date, ID, name)', 'Kilometre taşları:  (simge hücresindeki not = tarih, ID, ad)'],
  'Meilenstein': ['Milestone', 'Kilometre taşı'],
  'Meilensteine': ['Milestones', 'Kilometre taşları'],
  'sonstige': ['other', 'diğer'],
  '  (erreicht)': ['  (achieved)', '  (tamamlandı)'],
  'gruppiert nach {0}': ['grouped by {0}', '{0} ölçütüne göre gruplandı'],
  '  |  Meilensteine: alle': ['  |  milestones: all', '  |  kilometre taşları: tümü'],
  '  |  Meilensteine: WBS "{0}"': ['  |  milestones: WBS "{0}"', '  |  kilometre taşları: WBS "{0}"'],
  '  |  Meilensteine: Code {0} = {1}': ['  |  milestones: code {0} = {1}', '  |  kilometre taşları: kod {0} = {1}'],
  ', ID beginnt mit {0}': [', ID starts with {0}', ', ID başlangıcı {0}'],
  // Excel-Tabellen
  'Band_Nr': ['Band_No', 'Bant_No'], 'Pfad': ['Path', 'Yol'], 'Dauer_Tage': ['Duration_Days', 'Süre_Gün'],
  'Anzahl_Meilensteine': ['Milestone_Count', 'Kilometre_Taşı_Sayısı'], 'Farbe': ['Colour', 'Renk'], 'Seite': ['Page', 'Sayfa'],
  'Aktivitaets_ID': ['Activity_ID', 'Aktivite_ID'], 'Beschriftung': ['Label', 'Etiket'], 'Symbol': ['Symbol', 'Simge'], 'Form': ['Shape', 'Şekil']
};
POAP.I18N = D;

POAP.t = function (s) {
  let r = s;
  if (lang !== 'de' && D[s]) r = D[s][lang === 'en' ? 0 : 1];
  const a = arguments;
  return a.length > 1 ? r.replace(/\{(\d)\}/g, (m, i) => (a[+i + 1] === undefined ? '' : a[+i + 1])) : r;
};

/* ---------- Oberfläche übersetzen: Textknoten und Platzhalter, deren Text ein Schlüssel ist ---------- */
const SKIP = '#preview, script, style, #treeGrid tbody, #msGrid tbody, #fvGrid tbody, #topInfo';
function trNode(n) {
  const key = n.__de !== undefined ? n.__de : n.nodeValue.trim();
  if (!key || !(key in D)) return;
  n.__de = key;
  const cur = n.nodeValue, lead = cur.match(/^\s*/)[0], trail = cur.match(/\s*$/)[0];
  const val = lead + POAP.t(key) + trail;
  if (val !== cur) n.nodeValue = val;
}
function trEl(el) {
  if (el.closest && el.closest(SKIP)) return;
  for (const att of ['placeholder', 'title']) {
    if (!el.hasAttribute || !el.hasAttribute(att)) continue;
    const k = 'de' + att, key = el.dataset[k] !== undefined ? el.dataset[k] : el.getAttribute(att);
    if (!(key in D)) continue;
    el.dataset[k] = key; el.setAttribute(att, POAP.t(key));
  }
}
POAP.translateDOM = function (root) {
  root = root || document.body;
  if (root.nodeType === 3) { if (!(root.parentElement && root.parentElement.closest(SKIP))) trNode(root); return; }
  if (root.nodeType !== 1 || (root.closest && root.closest(SKIP))) return;
  trEl(root);
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => (n.nodeType === 1 && n.matches(SKIP) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
  let n; while ((n = w.nextNode())) { if (n.nodeType === 3) trNode(n); else trEl(n); }
};
const listeners = [];
POAP.onLang = (fn) => listeners.push(fn);
POAP.setLang = function (l) {
  if (!/^(de|en|tr)$/.test(l)) return;
  lang = l;
  try { localStorage.setItem(LS, l); } catch (e) { /* ohne Speicher */ }
  document.documentElement.lang = l;
  POAP.translateDOM(document.body);
  listeners.forEach(fn => { try { fn(l); } catch (e) { console.error(e); } });
};
document.addEventListener('DOMContentLoaded', () => {
  document.documentElement.lang = lang;
  const sel = document.getElementById('selLang');
  if (sel) {
    sel.innerHTML = POAP.LANGS.map(([k, n]) => '<option value="' + k + '">' + k.toUpperCase() + ' – ' + n + '</option>').join('');
    sel.value = lang;
    sel.addEventListener('change', () => POAP.setLang(sel.value));
  }
  POAP.translateDOM(document.body);
  new MutationObserver((muts) => { for (const m of muts) m.addedNodes.forEach(n => POAP.translateDOM(n)); })
    .observe(document.body, { childList: true, subtree: true });
});
})();
