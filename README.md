# Plan-on-a-Page (POAP) – Browser-Werkzeug

**Deutsch** · [English](#english) · [Türkçe](#türkçe)

Plan-on-a-Page macht aus einem detaillierten Terminplan eine übersichtliche Management-Zusammenfassung auf einer Seite und gibt sie als **PowerPoint**, **Excel** oder **Visio** aus. Eingelesen werden **Primavera P6 (XER)** und **Microsoft Project (XML)**.

> ### 📤 Export nach PowerPoint, Excel und Visio
> Die fertige Plan-on-a-Page-Übersicht wird mit einem Klick als echte Office-Datei erstellt und landet im Download-Ordner:
>
> | Ausgabe | Datei | Ergebnis |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Folie mit Balken, Meilensteinen und Legende als bearbeitbare Formen – direkt für Präsentationen |
> | **Excel** | `.xlsx` | Balkenplan in Zellen mit Zeitachse, dazu die Blätter „Bänder“ und „Meilensteine“ als Tabellen – zum Weiterbearbeiten, Filtern und Ausdrucken |
> | **Visio** | `.vsdx` | Diagramm mit bearbeitbaren Formen – für Pläne und Aushänge |
>
> Zusätzlich: **PNG**, **SVG** und **PDF** (über „Drucken“). Office oder Visio muss zum Erstellen nicht installiert sein.

![Vorschau mit dem Beispielprojekt](docs/vorschau.png)

## Merkmale
- Läuft komplett lokal im Browser (Edge, Chrome, Firefox): keine Installation, kein Server, es werden keine Daten ins Internet gesendet
- Gruppieren und Sortieren wie in P6 („Group and Sort“) bis 5 Ebenen, nach WBS oder Aktivitäts-Codes
- Obergruppen senkrecht links (z. B. Nord / Süd)
- Meilensteine automatisch auswählen (nach Code, WBS oder allen), mit Symbolen und Farben je Meilensteinart
- Stichtag-Linie, Ist- und Rest-Balken, Seitenumbruch, Zoom
- Ausgabe nach PowerPoint, Excel und Visio sowie PNG, SVG und PDF
- Einstellungen als Vorlage (`.poap`) speichern und wieder laden
- Bedienung und Hilfe in **Deutsch, Englisch und Türkisch**

## Schnellstart mit dem Beispielprojekt
1. Repository herunterladen (**Code → Download ZIP**) und entpacken
2. `PlanOnAPage.html` doppelklicken
3. Quelle **Primavera P6 (XER)** wählen → **XER laden…** → `Beispiel/Beispielprojekt_Logistikzentrum.xer`
4. **Vorlage laden…** → `Beispiel/Beispiel_Uebersicht.poap` (oder `Beispiel_Abschnitte_Phasen.poap`)
5. Registerkarte **5. Vorschau & Ausgabe** → **PowerPoint / Excel / Visio erstellen**

Das Beispielprojekt („Neubau Logistikzentrum Musterstadt“) ist frei erfunden: 8 Bauabschnitte, 7 Phasen, 174 Aktivitäten.

## Ordner
| Pfad | Inhalt |
|---|---|
| `PlanOnAPage.html` | das Programm |
| `css/`, `js/`, `lib/` | gehören zum Programm – nicht trennen |
| `Anleitung*.html` | Gebrauchsanweisung DE / EN / TR (Knopf „Hilfe“) |
| `Beispiel/` | erfundenes Beispielprojekt (XER) und zwei Vorlagen |

---

## English
Plan-on-a-Page turns a detailed schedule into a one-page management summary and exports it with one click as a real Office file: **PowerPoint (.pptx)** with editable shapes, **Excel (.xlsx)** with a bar chart in cells plus data tables, or **Visio (.vsdx)** with editable shapes – no Office installation needed. PNG, SVG and PDF are also available.

> ### 📤 Export to PowerPoint, Excel and Visio
> The finished Plan-on-a-Page summary is created as a real Office file with one click and saved to your Downloads folder:
>
> | Output | File | Result |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Slide with bars, milestones and legend as editable shapes – ready for presentations |
> | **Excel** | `.xlsx` | Bar chart in cells with a timeline, plus the sheets "Bänder" (bands) and "Meilensteine" (milestones) as tables – for editing, filtering and printing |
> | **Visio** | `.vsdx` | Diagram with editable shapes – for plans and posters |
>
> Also available: **PNG**, **SVG** and **PDF** (via "Print"). Office or Visio does not need to be installed to create the files.
 Input: **Primavera P6 (XER)** and **Microsoft Project (XML)**. Everything runs locally in the browser, so no data leaves your computer. The interface and help are available in German, English and Turkish.

**Quick start:** download the ZIP, open `PlanOnAPage.html`, load `Beispiel/Beispielprojekt_Logistikzentrum.xer`, then load the template `Beispiel/Beispiel_Uebersicht.poap` and open tab 5 to export. The sample project is fictitious.

## Türkçe
Plan-on-a-Page, ayrıntılı bir iş programından tek sayfalık bir yönetim özeti oluşturur ve bunu tek tıkla gerçek bir Office dosyası olarak dışa aktarır: düzenlenebilir şekillerle **PowerPoint (.pptx)**, hücrelerde çubuk planı ve veri tablolarıyla **Excel (.xlsx)** veya düzenlenebilir şekillerle **Visio (.vsdx)**. Bunun için Office kurulu olması gerekmez. PNG, SVG ve PDF de mümkündür.

> ### 📤 PowerPoint, Excel ve Visio'ya aktarım
> Hazır Plan-on-a-Page özeti tek tıkla gerçek bir Office dosyası olarak oluşturulur ve İndirilenler klasörüne kaydedilir:
>
> | Çıktı | Dosya | Sonuç |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Çubuklar, kilometre taşları ve açıklama düzenlenebilir şekiller olarak – sunumlar için hazır |
> | **Excel** | `.xlsx` | Hücrelerde zaman eksenli çubuk planı, ayrıca „Bänder“ (bantlar) ve „Meilensteine“ (kilometre taşları) sayfaları tablo olarak – düzenleme, filtreleme ve yazdırma için |
> | **Visio** | `.vsdx` | Düzenlenebilir şekillerle diyagram – planlar ve panolar için |
>
> Ayrıca: **PNG**, **SVG** ve **PDF** („Yazdır“ ile). Dosyaları oluşturmak için Office veya Visio kurulu olması gerekmez.
 Girdi: **Primavera P6 (XER)** ve **Microsoft Project (XML)**. Her şey tarayıcıda yerel olarak çalışır, hiçbir veri internete gönderilmez. Arayüz ve yardım Almanca, İngilizce ve Türkçe olarak sunulur.

**Hızlı başlangıç:** ZIP dosyasını indirin, `PlanOnAPage.html` dosyasını açın, `Beispiel/Beispielprojekt_Logistikzentrum.xer` dosyasını ve ardından `Beispiel/Beispiel_Uebersicht.poap` şablonunu yükleyin, 5. sekmeden dışa aktarın. Örnek proje tamamen hayalidir.

---

## Lizenz / License
MIT – siehe [LICENSE](LICENSE). Enthält [PptxGenJS](https://github.com/gitbrent/PptxGenJS) (MIT, siehe `lib/LICENSE_pptxgenjs.txt`).

**Autor:** Adnan Kocak – Project Controls, Cost Management & Terminplanung · [LinkedIn](https://www.linkedin.com/in/adnan-kocak/)
