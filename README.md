# Plan-on-a-Page (POAP) – one-page schedule summaries in your browser

**English** · [Deutsch](#deutsch) · [Türkçe](#türkçe)

Plan-on-a-Page turns a detailed project schedule into a clear **one-page management summary** and exports it to **PowerPoint**, **Excel** or **Visio**. It reads **Primavera P6 (XER)** and **Microsoft Project (XML)** files.

> ### 📤 One-click export to PowerPoint, Excel and Visio
> The finished summary is created as a real Office file and saved to your Downloads folder:
>
> | Output | File | Result |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Slide with bars, milestones and legend as editable shapes, ready for presentations |
> | **Excel** | `.xlsx` | Bar chart in cells with a timeline, plus the sheets "Bands" and "Milestones" as tables, for editing, filtering and printing |
> | **Visio** | `.vsdx` | Diagram with editable shapes, for plans and posters |
>
> **PNG**, **SVG** and **PDF** (via "Print") are also available. Office or Visio does not need to be installed to create the files.

![Preview with the sample project](docs/preview.png)

🎬 **Demo video (51 s):** [docs/PlanOnAPage_Demo.mp4](docs/PlanOnAPage_Demo.mp4) – from the P6 schedule to PowerPoint, Excel and Visio

## Features
- Runs entirely in the browser (Edge, Chrome, Firefox): no installation, no server, and no data leaves your computer
- Group & sort like P6 "Group and Sort", up to 5 levels, by WBS or activity codes
- Vertical groups on the left (e.g. North / South)
- Milestones selected automatically (by code, WBS or all), with symbols and colours per milestone type
- Data date line, actual and remaining bars, page breaks, zoom
- Save all settings as a template (`.poap`) and load them again
- User interface and help in **English, German and Turkish** (language selector at the top left)

## Quick start with the sample project
1. Download the repository (**Code → Download ZIP**) and unzip it
2. Double-click `PlanOnAPage.html` and choose **EN – English** at the top left
3. Source **Primavera P6 (XER)** → **Load XER…** → `Sample/Sample_Project_Logistics_Center.xer`
4. **Load template…** → `Sample/Sample_Overview.poap` (or `Sample_Sections_Phases.poap`)
5. Tab **5. Preview & Output** → **Create PowerPoint / Excel / Visio**

The sample project ("New Logistics Center") is fictitious: 8 sections, 7 phases, 174 activities.

## Export results from the sample project
| PowerPoint | Excel | Visio |
|---|---|---|
| ![PowerPoint](docs/export_powerpoint.png) | ![Excel](docs/export_excel.png) | ![Visio](docs/export_visio.png) |

## Folders
| Path | Contents |
|---|---|
| `PlanOnAPage.html` | the program |
| `css/`, `js/`, `lib/` | part of the program, keep them together |
| `Anleitung_en.html`, `Anleitung.html`, `Anleitung_tr.html` | user guide in English, German and Turkish ("Help" button) |
| `Sample/` | fictitious sample project (XER) and two templates |

---

## Deutsch
Plan-on-a-Page macht aus einem detaillierten Terminplan eine übersichtliche **Management-Zusammenfassung auf einer Seite**. Eingelesen werden **Primavera P6 (XER)** und **Microsoft Project (XML)**. Alles läuft lokal im Browser, es werden keine Daten ins Internet gesendet. Oberfläche und Hilfe gibt es auf Deutsch, Englisch und Türkisch.

> ### 📤 Export nach PowerPoint, Excel und Visio
> | Ausgabe | Datei | Ergebnis |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Folie mit Balken, Meilensteinen und Legende als bearbeitbare Formen, direkt für Präsentationen |
> | **Excel** | `.xlsx` | Balkenplan in Zellen mit Zeitachse, dazu Blätter mit allen Bändern und Meilensteinen als Tabellen, zum Weiterbearbeiten, Filtern und Ausdrucken |
> | **Visio** | `.vsdx` | Diagramm mit bearbeitbaren Formen, für Pläne und Aushänge |
>
> Zusätzlich **PNG**, **SVG** und **PDF** (über „Drucken“). Office oder Visio muss zum Erstellen nicht installiert sein.

**Schnellstart:** ZIP herunterladen, `PlanOnAPage.html` öffnen, `Sample/Sample_Project_Logistics_Center.xer` laden, dann die Vorlage `Sample/Sample_Overview.poap` laden und in Registerkarte 5 exportieren. Das Beispielprojekt ist frei erfunden.

## Türkçe
Plan-on-a-Page, ayrıntılı bir iş programından anlaşılır, **tek sayfalık bir yönetim özeti** oluşturur. Girdi olarak **Primavera P6 (XER)** ve **Microsoft Project (XML)** dosyalarını okur. Her şey tarayıcıda yerel olarak çalışır, hiçbir veri internete gönderilmez. Arayüz ve yardım Türkçe, İngilizce ve Almanca olarak sunulur.

> ### 📤 PowerPoint, Excel ve Visio'ya aktarım
> | Çıktı | Dosya | Sonuç |
> |---|---|---|
> | **PowerPoint** | `.pptx` | Çubuklar, kilometre taşları ve açıklama düzenlenebilir şekiller olarak, sunumlar için hazır |
> | **Excel** | `.xlsx` | Hücrelerde zaman eksenli çubuk planı, ayrıca tüm bantlar ve kilometre taşları tablo olarak, düzenleme, filtreleme ve yazdırma için |
> | **Visio** | `.vsdx` | Düzenlenebilir şekillerle diyagram, planlar ve panolar için |
>
> Ayrıca **PNG**, **SVG** ve **PDF** („Yazdır“ ile). Dosyaları oluşturmak için Office veya Visio kurulu olması gerekmez.

**Hızlı başlangıç:** ZIP dosyasını indirin, `PlanOnAPage.html` dosyasını açın, `Sample/Sample_Project_Logistics_Center.xer` dosyasını ve ardından `Sample/Sample_Overview.poap` şablonunu yükleyin, 5. sekmeden dışa aktarın. Örnek proje tamamen hayalidir.

---

## License
MIT, see [LICENSE](LICENSE). Includes [PptxGenJS](https://github.com/gitbrent/PptxGenJS) (MIT, see `lib/LICENSE_pptxgenjs.txt`).

**Author:** Adnan Kocak, Project Controls, Cost Management & Planning · [LinkedIn](https://www.linkedin.com/in/adnan-kocak/)
