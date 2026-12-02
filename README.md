# Native-Excel-Geodetic-Analytics
Free, advanced native MS Excel computational &amp; reporting tools (0% VBA) for surveyors, geodetic & civil engineers, architects.

<img width="1493" height="900" alt="obraz" src="https://github.com/user-attachments/assets/bd11c69e-6c6f-4fc4-a587-f6dfc47bf047" />

<p align="right">
  <sub>🇵🇱 <a href="#analityka-geodezyjna-w-natywnym-ms-excel">Polski opis patrz niżej ↓</a></sub></p>

* **Elevator shaft as-built survey - Processing Tool.xlsx** *(Auto-sorting, Helmert transformation & Instant report)*  

* **Floor area as-built survey - Network Adjustment Tool.xlsx** *(Least squares adjustment for Disto / laser distance meter measurements)*

Leaving behind a career chapter called *"geodesy"* in favor of new challenges, I would like to put into the hands of a wider community the two most advanced computational tools I built in MS Excel within this engineering discipline. I will no longer be using them myself, and it would be a shame to let them gather dust on a hard drive unused if they can still make someone else's work easier. 

I am the sole author and copyright holder of these tools, having developed them entirely on my own many years ago, strictly in my personal time. I am releasing them free of charge under the **MIT License**. Depending on the project, both tools have completely or largely replaced traditional production methods wherever they were deployed—proven across hundreds of successful elevator shaft inspections and literally tens of thousands of adjusted floor plans over the past decade.

*100% native MS Excel formulas, **0% VBA macros** — full compatibility from Excel 2007 to Microsoft 365, zero IT security blocks.*

---

### 1. Elevator Shaft As-Built Survey — Processing Tool
**Who is this tool for?**
* **For engineers** who want to process either one, or **two classic surveying philosophies simultaneously**: 4 or 8 survey points per floor (measuring shaft corners or walls—using a total station or optical/laser plummet).
* **For engineers** who want a tool that **automatically sorts raw survey points by floor and corner in half a second**.
* **For engineers** who want to turn a raw `.txt` coordinate file from a standard shaft survey into a **ready-to-submit technical report in 0.5 seconds**—complete with deviation tables, visual charts, and a full, professional technical description.
* **For engineers** who want to instantly customize floor labels and switch between fitting methods on the fly: **isometric Helmert transformation**, **minimum deviation condition**, or **alignment to a selected reference floor**.

*The output report worksheets are unlocked so that users can freely translate them into any language (and convert the metric results into feet and inches) on their own, according to their specific regional needs.*

### 2. Floor Area As-Built Survey — Network Adjustment Tool
**Who is this tool for?**
* **For engineers** who want to eliminate manual, arbitrary (*"tarot-card guesswork"*) polyline closing in CAD from laser distance meter (distomat) measurements, gaining all the benefits of **rigorous least squares (WLS) network adjustment**.
* **For engineers** who want to finish a full day of processing floor plans **significantly less exhausted**, by eliminating dozens of geometric micro-decisions along the way: *"how should I close this..."*, *"did I close it accurately enough..."*, *"would the area match better if I nudged that corner..."*
* **For engineers** who want to drastically improve the final accuracy of every unit by effortlessly incorporating every extra check measurement taken on-site (diagonals, orthogonal projections). Forget time-consuming CAD gymnastics trying to draw and reconcile conflicting diagonals by hand.
* **For engineers** who—when dealing with repetitive floor layouts across multiple stories—want to run an **ultra-fast assembly line**: *"copy the Excel file of a solved unit → clear old distomat distances from the floor below → type in new ones → paste ready `XY` coordinates into CAD... copy–clear–type–paste, copy–clear–type–paste..."*

<br>

> **NOTE!** Under the hood, these are not ordinary spreadsheets, but complete computational systems combining modules built from complex, multi-layered logical architectures that execute fully automated workflows, including:
> - **Full WLS estimation via matrix algebra** — from preliminary data analysis and approximate coordinate determination to comprehensive final statistical assessment.
> - **Multi-domain estimations** — covering combined angular-linear networks, coordinate transformations, and observation equations determining instrumental errors (on-the-fly WLS calibration module).
> - **Multi-threaded topological sorting** and aggregation of unorganized spatial point data.
> - **Validation modules** — automated detection of gross errors (blunders) and structural data anomalies.
> - **Report-first engineering** — the entire architecture is designed for maximum clarity, usability, and aesthetics of automated outputs, maintaining the highest standard of Excel Business Intelligence.

---

### ⬇️ Downloads & User Manuals
More detailed descriptions of the tools along with step-by-step user guides are available in the attached PDF manuals:

* 🇬🇧 **[Download-Excels-ENGLISH.zip](../../releases/download/v1.0/Download-Excels-ENGLISH.zip)** *(Complete English package: 3`.xlsx` tools, 2`.pdf` manuals)*
* 📖 **[Elevator Shaft As-Built Survey — Manual (PDF)](../../releases/download/v1.0/ENGLISH--Elevator-shaft-as-built-survey--Processing-Tool.pdf?raw=true)**
* 📖 **[Floor Area As-Built Survey — Manual (PDF)](../../releases/download/v1.0/ENGLISH--Floor-area-as-built-survey--Network-Adjustment-Tool.pdf?raw=true)**

`#elevator-shaft-survey` `#lift-shaft-inspection` `#floor-area-survey` `#as-built-survey` `#geodesy` `#land-surveying` `#engineering-surveying` `#civil-engineering` `#architecture` `#construction` `#total-station` `#optical-plummet` `#laser-plummet` `#distomat` `#laser-distance-meter` `#automation` `#MS-Excel` `#zero-VBA` `#least-squares-adjustment` `#Helmert-transformation` `#CAD` `#instant-reporting` `#smart-reporting`

---
---

# Analityka Geodezyjna w Natywnym MS Excel

🇵🇱 Darmowe, zaawansowane narzędzia obliczeniowe i raportujące w natywnym MS Excel dla geodetów, inżynierów budownictwa i architektów:  
* **Opracowanie inwentaryzacji szybu windowego.xlsx** *(Automatyczne sortowanie, transformacja Helmerta i natychmiastowy raport)*  
* **Wyrównanie pomiaru powierzchni użytkowej lokalu.xlsx** *(Ścisłe wyrównanie metodą najmniejszych kwadratów pomiarów z ręcznego dalmierza)*

Zostawiając za sobą etap kariery zawodowej o nazwie *"geodezja"* na rzecz nowych wyzwań, chciałbym oddać w ręce szerokiego grona dwa najbardziej zaawansowane narzędzia obliczeniowe, jakie stworzyłem w MS Excel w ramach tej dyscypliny inżynieryjnej. Ja już z nich więcej nie skorzystam, a szkoda by było, żeby kurzyły się na dysku nieużywane, jeżeli komuś mogą się jeszcze przydać.

Jestem jedynym autorem oraz właścicielem praw majątkowych tych narzędzi, jako że stworzyłem je w pełni samodzielnie wiele lat temu, wyłącznie w swoim czasie prywatnym. Udostępniam je bezpłatnie w ramach warunków **licencji MIT**. Oba narzędzia w zależności od przypadku całkowicie lub w większości wyparły inne metody produkcji w miejscach, gdzie zostały wdrożone. W przebiegu ostatniej dekady doczekały się one grubych setek owocnych użyć w przypadku Excela do szybów windowych oraz ciężkich do oszacowania, już w zasadzie dziesiątek tysięcy, owocnie opracowanych lokali w przypadku drugiego Excela.

*100% natywnych formuł MS Excel, **0% makr VBA** — pełna zgodność od Excela 2007 po Microsoft 365, zero blokad ze strony działów IT.*

---

### 1. Excel do opracowywania inwentaryzacji szybu windowego
**Dla kogo jest to narzędzie?**
* **Dla inżynierów** chcących uwzględniać w obliczeniach jedną lub **jednocześnie dwie różne, klasyczne filozofie pomiarowe**: po 4 lub po 8 pikiet na kondygnację (czyli pomiar narożników lub ścian — tachimetrem lub pionownikiem).
* **Dla inżynierów** chcących narzędzia, które **automatycznie, w pół sekundy samodzielnie rozdzieli pikiety pomiarowe po piętrach i narożnikach**.
* **Dla inżynierów** chcących plik tekstowy (`.txt`) zawierający surowe dane z klasycznego pomiaru szybu windowego zamieniać **w pół sekundy w gotowy raport**, zawierający tabelę i wykresy odchyłek oraz pełen, profesjonalny opis techniczny.
* **Dla inżynierów** chcących w tak przygotowanym raporcie uwzględniać od ręki specyficzne oznaczenia pomierzonych poziomów oraz wybraną metodę wpasowania: **izometryczną Helmerta**, **z warunkiem najmniejszej odchyłki** lub **dopasowując do wybranego poziomu**.

### 2. Excel do ścisłego wyrównywania pomiaru powierzchni użytkowej
**Dla kogo jest to narzędzie?**
* **Dla inżynierów** chcących wyeliminować ręczne, uznaniowe (*„tarociarskie”*) domykanie polilinii w CAD z klasycznego pomiaru powierzchni użytkowej distomatem, na rzecz wszystkich korzyści wynikających z zastosowania do tego celu **ścisłej estymacji metodą najmniejszych kwadratów**.
* **Dla inżynierów** chcących czuć wyraźnie mniejsze zmęczenie po całym dniu opracowywania lokali, wynikające z wyeliminowania dziesiątek mikrodecyzji geometrycznych w czasie pracy: *„jak domknąć...”*, *„czy na pewno dobrze to domknąłem...”*, *„ciekawe, czy jakbym inaczej domknął, to powierzchnia bardziej by się zgadzała...”* itd.
* **Dla inżynierów** chcących drastycznie podnieść jakość końcowych wyników opracowania każdego lokalu poprzez dziecinnie łatwe uwzględnianie każdej pozyskanej w terenie dodatkowej miary wzmacniającej (przekątnej, rzutu ortogonalnego). Zapomnij o kolejnych, czasochłonnych gimnastykach w programie CAD: *„jak to wszystko wrysować i ze sobą wzajemnie pogodzić...”*
* **Dla inżynierów** chcących w przypadku dużej powtarzalności lokali pomiędzy kolejnymi piętrami uruchomić **ultra-wydajną taśmę produkcyjną** do ich opracowywania: *„skopiuj Excela z opracowanym lokalem → usuń stare odległości z distomatu z niższego piętra → wpisz nowe → przeklej współrzędne do CAD-a... skopiuj–usuń–wpisz–przeklej, skopiuj–usuń–wpisz–przeklej...”*

<br>

> **UWAGA!** Pod maską nie znajdują się zwykłe arkusze kalkulacyjne, tylko systemy łączące moduły obliczeniowe zbudowane ze złożonych, wielowarstwowych konstrukcji logicznych, realizujących w pełni zautomatyzowane procesy, m.in.:
> - **Pełnej estymacji WLS za pośrednictwem algebry macierzowej** — od analizy wstępnej, przez wyznaczanie współrzędnych przybliżonych, po pełną, końcową ocenę statystyczną procesów.
> - **Estymacji różnego typu** — realizowanych zarówno w ramach układów kątowo-liniowych, transformacji współrzędnych, jak także równań wyznaczających błędy instrumentalne (moduł kalibracji WLS w locie).
> - **Wielowątkowego, topologicznego porządkowania** i agregacji chaotycznych danych przestrzennych.
> - **Walidacji danych** — detekcji błędów grubych i anomalii w strukturze danych.
> - **Maksymalna czytelność i estetyka** — całość zorientowana jest na wygodę, użyteczność i wysoką estetykę zautomatyzowanych raportów, zachowując najwyższy standard excelowego Business Intelligence.

---

### ⬇️ Pliki do pobrania i instrukcje obsługi
Dokładniejszy opis udostępnionych narzędzi wraz z instrukcją użytkowania znajdują się w załączonych plikach PDF:

* 🇵🇱 **[Pobierz-Excele-POLSKIE.zip](../../releases/download/v1.0/Pobierz-Excele-POLSKIE.zip)** *(Kompletny polski pakiet: 3 arkusze`.xlsx`, 2 instrukcje`.pdf`)*
* 📖 **[Inwentaryzacja szybu windowego — Instrukcja (PDF)](../../releases/download/v1.0/POLSKI--Opracowanie-inwentaryzacji-szybu-windowego.pdf?raw=true)**
* 📖 **[Wyrównanie pomiaru powierzchni użytkowej lokalu — Instrukcja (PDF)](../../releases/download/v1.0/POLSKI--Wyrownanie-pomiaru-powierzchni-uzytkowej-lokalu.pdf?raw=true)**

`#narzędzie-do-opracowywania-inwentaryzacji-szybu-windowego` `#narzędzie-do-opracowywania-inwentaryzacji-powierzchni-użytkowej` `#szyb-windowy` `#szacht-windowy` `#powierzchnia-użytkowa` `#powierzchnia-lokalu` `#inwentaryzacja` `#inwentaryzacja-powykonawcza` `#geodezja` `#miernictwo` `#architektura` `#budownictwo` `#inżynieria` `#tachimetr` `#pionownik-optyczny` `#pionownik-laserowy` `#distomat` `#automatyzacja` `#MS-Excel` `#bez-VBA` `#opracowywanie-pomiarów` `#opracowywanie-inwentaryzacji` `#wyrównanie-ścisłe` `#metoda-najmniejszych-kwadratów` `#transformacja-Helmerta` `#CAD` `#błyskawiczne-raportowanie` `#inteligentne-raportowanie`
