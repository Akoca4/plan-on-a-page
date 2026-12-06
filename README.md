# Plan-on-a-Page (POAP) – Browser-Werkzeug

**Deutsch** · [English](#english) · [Türkçe](#türkçe)

Plan-on-a-Page macht aus einem detaillierten Terminplan eine übersichtliche Management-Zusammenfassung auf einer Seite und gibt sie als **PowerPoint**, **Excel** oder **Visio** aus. Eingelesen werden **Primavera P6 (XER)** und **Microsoft Project (XML)**.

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
Plan-on-a-Page turns a detailed schedule into a one-page management summary and exports it to **PowerPoint**, **Excel** or **Visio**. Input: **Primavera P6 (XER)** and **Microsoft Project (XML)**. Everything runs locally in the browser, so no data leaves your computer. The interface and help are available in German, English and Turkish.

**Quick start:** download the ZIP, open `PlanOnAPage.html`, load `Beispiel/Beispielprojekt_Logistikzentrum.xer`, then load the template `Beispiel/Beispiel_Uebersicht.poap` and open tab 5 to export. The sample project is fictitious.

## Türkçe
Plan-on-a-Page, ayrıntılı bir iş programından tek sayfalık bir yönetim özeti oluşturur ve bunu **PowerPoint**, **Excel** veya **Visio** olarak dışa aktarır. Girdi: **Primavera P6 (XER)** ve **Microsoft Project (XML)**. Her şey tarayıcıda yerel olarak çalışır, hiçbir veri internete gönderilmez. Arayüz ve yardım Almanca, İngilizce ve Türkçe olarak sunulur.

**Hızlı başlangıç:** ZIP dosyasını indirin, `PlanOnAPage.html` dosyasını açın, `Beispiel/Beispielprojekt_Logistikzentrum.xer` dosyasını ve ardından `Beispiel/Beispiel_Uebersicht.poap` şablonunu yükleyin, 5. sekmeden dışa aktarın. Örnek proje tamamen hayalidir.

---

## Lizenz / License
MIT – siehe [LICENSE](LICENSE). Enthält [PptxGenJS](https://github.com/gitbrent/PptxGenJS) (MIT, siehe `lib/LICENSE_pptxgenjs.txt`).

**Autor:** Adnan Kocak – Project Controls, Cost Management & Terminplanung · [LinkedIn](https://www.linkedin.com/in/adnan-kocak/)
