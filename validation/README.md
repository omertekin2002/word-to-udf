# Editör doğrulama gözlem sayfası / Editor-validation observation sheet

Bu sayfa geliştiriciler içindir. Editör doğrulama kitindeki (`tools/editor-kit.js`) her örneğin resmi UYAP Doküman Editörü'nde verebileceği her sonucun dönüştürücüde neyi değiştirdiğini ve bir gözlemin nasıl kaydedileceğini söyler. Sonuçları ve değişiklikleri anlatır; editörün gerçekte ne yaptığını söylemez: bu örnekler henüz kimse tarafından editörde açılıp kontrol edilmedi.

This page is for developers. For each sample in the editor-validation kit (`tools/editor-kit.js`), it says what each outcome the sample can show in the official UYAP Document Editor changes in the converter, and how to record an observation. It describes outcomes and changes only; it says nothing about what the editor actually does: nobody has opened these samples in the editor and checked them yet.

## Nasıl kullanılır / How to use

1. `bun run build:editor-kit` komutunu çalıştırın. Kit `editor-kit/` klasörüne her örnek için `<id>.docx` ve `<id>.udf` dosyalarını ve dizin dosyası `editor-kit/OKU-BENI.txt`'yi yazar (bu klasör git'e eklenmez).
2. Her `editor-kit/<id>.udf` dosyasını resmi UYAP Doküman Editörü'nde açın. Belgenin ilk satırları neye bakılacağını söyler.
3. Gördüğünüzü aşağıda o örneğin bölümündeki sonuçlarla karşılaştırın ve uyan sonucun etiketini seçin (`margin`, `indent`, `inconclusive` gibi). Hiçbiri tam uymuyorsa sonuç `inconclusive` olur.
4. Gözlemi aşağıdaki **Kayıt biçimi** ile kaydedin. Kaydı yapan kişi dönüştürücüyü değiştirmez: bir plan turu kaydı okur ve bu sayfadaki değişikliği bir iyileştirme işine dönüştürür.

---

1. Run `bun run build:editor-kit`. It writes `<id>.docx` and `<id>.udf` for each sample, and the index `editor-kit/OKU-BENI.txt`, into `editor-kit/` (git-ignored).
2. Open each `editor-kit/<id>.udf` in the official UYAP Document Editor. The document's first lines say what to look for.
3. Compare what you see with the outcomes in that sample's section below and pick the label of the one that matches (such as `margin`, `indent`, `inconclusive`). If none matches exactly, the outcome is `inconclusive`.
4. Record the observation in the **Record format** below. Whoever records it doesn't change the converter: a plan turn reads the record and turns the change this page names into an improvement issue.

### Terimler / Terms

Aşağıdaki bölümler bu üç işlemi adlarıyla anar.

- **Kontrolü kaldırmak:** kontrolün `EDITOR_CHECKS` girdisini (`js/editor-checks.js`), iki dildeki `checks.<id>` iletilerini (`js/i18n.js`), README'deki "Checks in the UYAP editor" tablosundaki satırını ve `tests/editor-checks.test.js` içinde onu bekleyen testleri kaldırmak. README'nin "Limitations" bölümündeki "Check in the UYAP editor" listesinden de adı çıkarılır.
- **İstisnayı doğrulanmış saymak:** girdiyi `UNDOCUMENTED_EXCEPTIONS` ya da `UNDOCUMENTED_VALUE_EXCEPTIONS` listesinden (`tests/helpers/vocabulary-exceptions.js`) aynı dosyadaki, kaydın bağlantısını taşıyan bir "editörde doğrulanmış" listesine taşımak. `tests/vocabulary.test.js` bu listeyi de kabul eder; `tests/editor-checks.test.js` onun için kontrol istemez. Bu liste henüz yok: ilk doğrulanan girdi onu ekler. Girdinin `covers` satırı da (`js/editor-checks.js`) kaldırılır.
- **İstisnayı düşürmek:** girdiyi listeden ve `covers` satırından silmek. Üreteç onu hâlâ yazıyorsa `tests/vocabulary.test.js` başarısız olur ve değişmesi gereken her yeri gösterir; o testin derlemi (`corpus`) içinde bu değeri bekleyen satırlar da güncellenir.

The sections below name these three steps.

- **Retire a check:** remove the check's `EDITOR_CHECKS` entry (`js/editor-checks.js`), its `checks.<id>` messages in both languages (`js/i18n.js`), its row in the README's "Checks in the UYAP editor" table, and the tests in `tests/editor-checks.test.js` that expect it. Its name also comes out of the "Check in the UYAP editor" list in the README's "Limitations".
- **Count an exception as verified:** move the entry from `UNDOCUMENTED_EXCEPTIONS` or `UNDOCUMENTED_VALUE_EXCEPTIONS` (`tests/helpers/vocabulary-exceptions.js`) to an "editor-verified" list in the same file that carries the record's link. `tests/vocabulary.test.js` allows that list too; `tests/editor-checks.test.js` doesn't require a check for it. The list doesn't exist yet: the first verified entry adds it. The entry's `covers` line (`js/editor-checks.js`) is removed as well.
- **Drop an exception:** delete the entry from its list and its `covers` line. If the generator still writes it, `tests/vocabulary.test.js` fails and shows every place that has to change; the rows of that test's corpus that expect the value are updated too.

## Kayıt biçimi / Record format

Her gözlem bir kayıttır: örnek kimliği, dönüştürücü sürümü (`editor-kit/OKU-BENI.txt` dosyasının "Dönüştürücü sürümü / Converter revision" satırındaki değer), UYAP Doküman Editörü sürümü, tarih, sonuç (o örneğin bölümündeki etiketlerden biri ya da `inconclusive`) ve serbest bir not. Bir örneğin birden çok noktası varsa (`superscript-strike`, `table-borders`, `list-numbering`), her noktanın etiketini virgülle ayırarak yazın. Kaydı vizyon işine (#5) yorum olarak ya da yeni bir iş olarak ekleyin; bir plan turu onu bir iyileştirme işine dönüştürür. Makinece okunan bir `answers.json`, ilk kayıt gelene kadar ertelenmiştir.

Each observation is one record: the sample id, the converter revision (the value on the "Dönüştürücü sürümü / Converter revision" line of `editor-kit/OKU-BENI.txt`), the UYAP Document Editor version, the date, the outcome (one of the labels in that sample's section, or `inconclusive`) and a free-text note. Where a sample has several points (`superscript-strike`, `table-borders`, `list-numbering`), write each point's label, comma-separated. Post the record as a comment on the vision issue (#5) or as a new issue; a plan turn turns it into an improvement issue. A machine-read `answers.json` is deferred until a first record exists.

Şablon / Template:

```markdown
| Alan / Field | Değer / Value |
| --- | --- |
| Örnek / Sample | <id> |
| Dönüştürücü sürümü / Converter revision | <OKU-BENI.txt'deki değer / the value in OKU-BENI.txt> |
| UYAP Doküman Editörü sürümü / UYAP Document Editor version | <sürüm / version> |
| Tarih / Date | <YYYY-AA-GG / YYYY-MM-DD> |
| Sonuç / Outcome | <etiket / label> |
| Not / Note | <gördüğünüz / what you saw> |
```

## Örnekler / Samples

### `tabset-origin`

**Soru:** Sekme durağının (`TabSet`) konumu sayfa kenarından mı, paragraf girintisinden mi ölçülüyor? **Kontrol:** `tabStops`. **İstisna:** yok.

- `margin` — iki `|` de 96 pt işaretinin altında: eşleme olduğu gibi kalır. `tabStops` kontrolünü kaldırın ve README'deki "Tab stops" bölümünün `TabSet` konumlarının nereden ölçüldüğünün denetlenmediğini söyleyen satırını kaydın bağlantısıyla değiştirin. Örnek yalnızca öncüsüz bir sol durağı yoklar; ortalanmış, sağa ve ondalığa hizalı duraklar ile öncüler yazıldığı gibi kalır.
- `indent` — girintili (ikinci) satırdaki `|` 132 pt işaretinin altında: `js/udf-generator.js` içinde `buildParagraphElement`'in `TabSet`'i kurduğu yerde, her durağın konumundan paragrafın yazılan `LeftIndent` değerini çıkarın ve 0'ın altına düşeni 0 yapın. Asılı paragrafın sol girintideki örtük durağı (`js/docx-parser.js`, `hangingIndent`) böylece 0 olur. `tests/tabs.test.js` ve `tests/editor-kit.test.js` içindeki `tabset-origin` testinin girintili paragraflar için beklediği `TabSet` değerlerini ve README'deki "Tab stops" metnini ("from the left margin") güncelleyin, sonra `tabStops` kontrolünü kaldırın.
- `inconclusive` — `|` başka bir yerde: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Is a tab stop (`TabSet`) position measured from the page margin or from the paragraph indent? **Check:** `tabStops`. **Exception:** none.

- `margin` — both `|` under the 96 pt mark: keep the mapping. Retire the `tabStops` check, and replace the line of the README's "Tab stops" section that says where `TabSet` positions are measured from hasn't been checked with the record's link. The sample probes a left stop without a leader; center, right and decimal stops and leaders stay as written.
- `indent` — the `|` of the indented (second) line under the 132 pt mark: in `js/udf-generator.js`, where `buildParagraphElement` builds `TabSet`, subtract the paragraph's written `LeftIndent` from each stop's position and clamp at 0. The implied stop at a hanging paragraph's left indent (`js/docx-parser.js`, `hangingIndent`) then becomes 0. Update the `TabSet` values `tests/tabs.test.js` and the `tabset-origin` test in `tests/editor-kit.test.js` expect for indented paragraphs, and the README's "Tab stops" text ("from the left margin"), then retire the `tabStops` check.
- `inconclusive` — the `|` anywhere else: change nothing, record it.

### `hanging-indent`

**Soru:** Asılı girinti (eksi `FirstLineIndent`) Word'deki gibi gösteriliyor mu? **Kontrol:** `hangingIndent`. **İstisna:** yok.

- `hangs` — "DAVACI" sol kenarda, ":" 72 pt'de, alt satırlar başvuru paragrafıyla aynı hizada: eksi `FirstLineIndent` olduğu gibi kalır. `hangingIndent` kontrolünü kaldırın; README'deki "Indents" bölümünün ve "Limitations" bölümünün eksi ilk satır girintisinin denetlenmediğini söyleyen cümlelerini kaydın bağlantısıyla değiştirin. Liste paragraflarında `ListLevel` ile birleşimi bu örnekte yoklanmaz; onu söyleyen cümle kalır.
- `not-read` — alt satırlar sol kenarda ya da ilk satır da 72 pt'de: eksi `FirstLineIndent` okunmuyor. `js/docx-parser.js` içindeki `hangingIndent`'te ilk satır girintisini 0 yazın (sol girinti ve örtük durak kalır) ve asılı paragrafları yeni bir dönüşüm notuyla bildirin (`FINDING_CODES` içinde yeni bir kod, `js/i18n.js` içinde iki dilde iletisi). `hangingIndent` kontrolünü kaldırın (artık hiçbir çıktı onu yazmaz); `tests/indents.test.js`, `tests/editor-checks.test.js` ve `tests/editor-kit.test.js` içindeki `hanging-indent` testini ve README'deki "Indents" metnini güncelleyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Is a hanging indent (a negative `FirstLineIndent`) shown as Word shows it? **Check:** `hangingIndent`. **Exception:** none.

- `hangs` — "DAVACI" at the left margin, ":" at 72 pt, wrapped lines level with the reference paragraph: keep the negative `FirstLineIndent`. Retire the `hangingIndent` check, and replace the sentences of the README's "Indents" section and "Limitations" that say a negative first-line indent hasn't been checked with the record's link. How it combines with `ListLevel` on list paragraphs isn't probed by this sample; the sentence saying so stays.
- `not-read` — wrapped lines at the margin, or a first line that also starts at 72 pt: the negative `FirstLineIndent` isn't read. In `hangingIndent` in `js/docx-parser.js`, write the first-line indent as 0 (the left indent and the implied stop stay) and report hanging paragraphs in a new conversion note (a new code in `FINDING_CODES`, its message in both languages in `js/i18n.js`). Retire the `hangingIndent` check (no output writes it any more); update `tests/indents.test.js`, `tests/editor-checks.test.js`, the `hanging-indent` test in `tests/editor-kit.test.js` and the README's "Indents" text.
- `inconclusive` — anything else: change nothing, record it.

### `column-widths`

**Soru:** Tablo sütun genişlikleri (`columnSpans`) korunuyor mu? **Kontrol:** `tableLayout`. **İstisna:** yok.

- `kept` — sol sütun dar, sağ sütun geniş, 1:3: `columnSpans` olduğu gibi kalır. `tableLayout` kontrolü yinelenen başlık satırları (`rowType="headerRow"`) için de var, bu yüzden kaldırılmaz, daraltılır: `js/editor-checks.js` içindeki `count`'u yalnızca `headerRow` satırı olan tabloları sayacak biçimde değiştirin, iki dildeki `checks.tableLayout` iletisinden ve README'deki tablo satırından sütun genişliklerini çıkarın, `tests/editor-checks.test.js` içindeki tablo testini güncelleyin.
- `equal` — sütunlar eşit: `columnSpans` okunmuyor. Docs.md başka bir genişlik özniteliği vermediği için üreteç yerine yazacak bir şey bilmiyor: `columnSpans` yazılmaya devam eder, `tableLayout` kontrolü kalır ve README'nin "Limitations" bölümüne editörün sütunları eşit gösterdiğini söyleyen bir satır eklenir. Başka bir ölçek (noktalar yerine 300'lük paylar gibi) yeni bir örnekle denenecekse bunu bir plan turu kararlaştırır.
- `inconclusive` — başka bir oran: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are table column widths (`columnSpans`) kept? **Check:** `tableLayout`. **Exception:** none.

- `kept` — left column narrow, right one wide, 1:3: keep `columnSpans`. The `tableLayout` check also stands for repeated header rows (`rowType="headerRow"`), so it is narrowed, not retired: change its `count` in `js/editor-checks.js` to count only tables with a `headerRow` row, take column widths out of the `checks.tableLayout` message in both languages and out of its README table row, and update the table test in `tests/editor-checks.test.js`.
- `equal` — equal columns: `columnSpans` isn't read. Docs.md gives no other width attribute, so the generator has nothing to write instead: `columnSpans` is still written, the `tableLayout` check stays, and a line saying the editor shows columns equal is added to the README's "Limitations". Whether to try another scale (shares of 300 instead of points, say) with a new sample is for a plan turn to decide.
- `inconclusive` — any other ratio: change nothing, record it.

### `table-width`

**Soru:** Dar bir tablo kendi genişliğinde mi (`columnSpans` nokta olarak), yoksa sayfaya yayılarak mı gösteriliyor? **Kontrol:** `tableLayout`. **İstisna:** yok.

- `points` — tablonun sağ kenarı 240 pt işaretleriyle aynı hizada: `columnSpans` olduğu gibi kalır. `tableWidth` dönüştürme notunu (`js/docx-parser.js` ve `js/app.js` içindeki kodu, `js/i18n.js` içindeki iki dildeki iletisi, README'deki satırı ve "Table width" maddesi, `tests/table-columns.test.js` içindeki beklentileri) kaldırın. Ortalanmış, sağa yaslanmış ve girintili tabloların yeri (`tablePlacement`), tablonun soluna konacak kenarlıksız boş bir sütunla korunabilir; `table-borders` örneğinde boş hücre çizgisiz görünüyorsa bunu bir plan turu kararlaştırır.
- `full-width` — tablo sağ kenar boşluğuna kadar uzanıyor: `columnSpans` yalnızca pay olarak okunuyor. `tableWidth` notu kalır, iki dildeki iletisi tablonun sayfaya yayıldığını kesin olarak söyler, README'deki "Table width" maddesi de. Dar tabloların genişliğinin ve yerinin, tablonun iki yanına konacak kenarlıksız boş sütunlarla korunup korunmayacağını bir plan turu kararlaştırır.
- `inconclusive` — başka bir genişlik: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Is a narrow table shown at its own width (`columnSpans` as points) or stretched across the page? **Check:** `tableLayout`. **Exception:** none.

- `points` — the table's right edge level with the 240 pt marks: keep `columnSpans`. Remove the `tableWidth` conversion note (its code in `js/docx-parser.js` and `js/app.js`, its message in both languages in `js/i18n.js`, its README row and the "Table width" item, and what `tests/table-columns.test.js` expects of it). The place of centred, right-aligned and indented tables (`tablePlacement`) could then be kept with an empty borderless column left of the table; if the `table-borders` sample shows the empty cell without lines, a plan turn decides.
- `full-width` — the table reaches the right margin: `columnSpans` is read only as shares. The `tableWidth` note stays, and its message in both languages and the README's "Table width" item say for certain that the table is stretched across the page. Whether to keep the width and place of narrow tables with empty borderless columns on either side is for a plan turn to decide.
- `inconclusive` — any other width: change nothing, record it.

### `tall-row`

**Soru:** Bir sayfadan uzun bir tablo satırı (`<row>`) sonraki sayfada sürüyor mu? **Kontrol:** `tallRows`. **İstisna:** yok.

- `breaks` — 60. satır ikinci sayfada: uzun satır sayfaya bölünüyor. `tallRows` kontrolünü kaldırın. Uzun çerçeveli metnin her paragrafa bir satırla yazılması (`js/docx-parser.js` içinde `MAX_BOX_TEXT` ve `MAX_BOX_HEIGHT`, `js/pdf-parser.js` içinde `partTallBoxes`) artık gerekmez; kaldırılıp kaldırılmayacağını bir plan turu kararlaştırır.
- `cut` — satırlar ilk sayfanın sonunda kesiliyor ya da tablo hiç görünmüyor: metin kayboluyor. `tallRows` kontrolü kalır ve iki dildeki iletisi bunu kesin olarak söyler; bir sayfadan uzun hücrelerin birkaç satıra nasıl bölüneceğini bir plan turu kararlaştırır.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Does a table row (`<row>`) longer than a page go on over the next page? **Check:** `tallRows`. **Exception:** none.

- `breaks` — line 60 on the second page: a long row is broken over pages. Retire the `tallRows` check. Writing long bordered text with a row for each paragraph (`MAX_BOX_TEXT` and `MAX_BOX_HEIGHT` in `js/docx-parser.js`, `partTallBoxes` in `js/pdf-parser.js`) is then no longer needed; whether to remove it is for a plan turn to decide.
- `cut` — lines cut off at the end of the first page, or no table at all: text is lost. The `tallRows` check stays, and its message in both languages says so for certain; how to part cells longer than a page into several rows is for a plan turn to decide.
- `inconclusive` — anything else: change nothing, record it.

### `utf16-offsets`

**Soru:** Biçim konumları (`startOffset`, `length`) UTF-16 birimiyle mi sayılıyor? **Kontrol:** `astralCharacters`. **İstisna:** yok.

- `utf16` — yalnızca "kalın" sözcüğü kalın, başvuru satırındaki gibi: konumlar olduğu gibi kalır. `astralCharacters` kontrolünü kaldırın; README'deki "UDF Format" bölümüne konumların UTF-16 birimiyle sayıldığını kaydın bağlantısıyla ekleyin.
- `code-points` — kalınlık bir harf sağa kaymış ("alın "): konumlar karakter (kod noktası) olarak sayılıyor. `js/udf-generator.js` içinde `startOffset` ve `length` yazan her yer (`processParagraph`, `headerFooterElement`, `appendNotesSection`, `processTableCell`) ve `currentOffset`'i artıran her yer, `text.length` yerine kod noktası sayısını (`[...text].length`) kullanmalı. `tests/helpers/index.js` içindeki `textOf` ve `assertOffsetsInBounds` ile `tests/editor-kit.test.js` içindeki `utf16-offsets` testi de kod noktası saymalı. Kiti yeniden kurup bu örneği yeniden kaydedin; düzeltme doğrulanana kadar `astralCharacters` kontrolü kalır.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are formatting offsets (`startOffset`, `length`) counted in UTF-16 units? **Check:** `astralCharacters`. **Exception:** none.

- `utf16` — only the word "kalın" bold, as in the reference line: keep the offsets. Retire the `astralCharacters` check, and add to the README's "UDF Format" section that offsets count UTF-16 units, with the record's link.
- `code-points` — bold shifted one letter to the right ("alın "): offsets are counted in characters (code points). Everywhere `js/udf-generator.js` writes `startOffset` and `length` (`processParagraph`, `headerFooterElement`, `appendNotesSection`, `processTableCell`) and advances `currentOffset` should count code points (`[...text].length`) instead of `text.length`. `textOf` and `assertOffsetsInBounds` in `tests/helpers/index.js` and the `utf16-offsets` test in `tests/editor-kit.test.js` count code points too. Rebuild the kit and record this sample again; the `astralCharacters` check stays until the fix is confirmed.
- `inconclusive` — anything else: change nothing, record it.

### `body-newline-a` / `body-newline-b`

**Soru:** Gövde paragrafları, metinde aralarında satır sonu (`\n`) olmadan (A, dönüştürücünün bugün yazdığı) ya da olunca (B, kitin değiştirdiği) doğru ayrılıyor mu? İki dosyayı karşılaştırın; tek bir kayıt ikisini de kapsar (örnek kimliği olarak `body-newline-a / body-newline-b` yazın). **Kontrol:** yok. **İstisna:** yok.

- `a-right` — A doğru, B boş satırlı veya kaymış: dönüştürücü olduğu gibi kalır. README'deki "Editor validation kit" girişindeki açık sorular listesinden "paragraphs without a `\n` between them in the text" çıkarılır.
- `b-right` — A bitişik veya kaymış, B doğru: üreteç gövde paragrafları arasına satır sonu yazmalı. `js/udf-generator.js` içinde `processParagraph` (ve sayfa sonuyla bölünen paragrafın parçaları), ardışık iki üst düzey gövde paragrafı arasında metne, hiçbir öğenin kapsamadığı bir `\n` eklemeli ve sonraki konumları kaydırmalı; `withBodyNewlines`'ın (`tools/editor-kit.js`) yaptığı gibi. Metin havuzunu bekleyen testleri (`tests/conversion.test.js`, `tests/structure.test.js` ve benzerleri) güncelleyin; soru kapandığı için ikili örneği kitten (`SAMPLES`, `tests/editor-kit.test.js` içindeki `IDS`) ve bu sayfadan çıkarın.
- `both-right` — ikisi de doğru: ikisi de okunuyor. Dönüştürücü olduğu gibi kalır; README'deki açık sorulardan bu madde `a-right`'taki gibi çıkarılır.
- `inconclusive` — ikisi de bozuk: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are body paragraphs separated right without a line break (`\n`) between them in the text (A, what the converter writes today) or with one (B, edited by the kit)? Compare the two files; one record covers both (write `body-newline-a / body-newline-b` as the sample id). **Check:** none. **Exception:** none.

- `a-right` — A right, B with blank lines or shifted formatting: keep the converter as it is. "paragraphs without a `\n` between them in the text" comes out of the open questions listed at the start of the README's "Editor validation kit".
- `b-right` — A run together or shifted, B right: the generator should write a line break between body paragraphs. In `js/udf-generator.js`, `processParagraph` (and the parts of a paragraph a page break splits) should add a `\n` to the text, covered by no element, between every two consecutive top-level body paragraphs and shift later offsets, as `withBodyNewlines` (`tools/editor-kit.js`) does. Update the tests that expect the text pool (`tests/conversion.test.js`, `tests/structure.test.js` and the like), and, since the question is settled, take the pair out of the kit (`SAMPLES`, `IDS` in `tests/editor-kit.test.js`) and out of this page.
- `both-right` — both right: both are read. Keep the converter as it is; the item comes out of the README's open questions as for `a-right`.
- `inconclusive` — both wrong: change nothing, record it.

### `superscript-strike`

**Soru:** Belgelenmemiş `superscript` ve `strikethrough` öznitelikleri okunuyor mu? Üst simge (m² ve dipnot işareti) ile üstü çizili satır ayrı ayrı kaydedilir: her biri için bir etiket yazın. **Kontrol:** `superscriptStrike`. **İstisnalar:** `content superscript`, `content strikethrough`.

- `superscript-read` — "m2"deki 2 ve dipnot işareti 1 küçük ve yukarıda: `content superscript` istisnasını doğrulanmış sayın.
- `superscript-not-read` — iki satırda da düz başvurudan fark yok: `content superscript` istisnasını düşürün. `js/udf-generator.js` içinde `buildContentAttrs` ve not işaretlerini yazan yerler (`processParagraph`, `appendNotesSection`, `processTableCell`) `superscript="true"` yazmaz; not işaretleri `size="10"` ile küçük kalır. Üst simge metni `subscript` notunun alt simgeyi bildirdiği gibi bir dönüşüm notuyla bildirin (`js/docx-parser.js`). `tests/vocabulary.test.js`, `tests/notes.test.js`, `tests/editor-checks.test.js` ve `tests/editor-kit.test.js` içindeki `superscript-strike` testini güncelleyin.
- `strikethrough-read` — "iptal edilen metin" üstü çizili: `content strikethrough` istisnasını doğrulanmış sayın.
- `strikethrough-not-read` — üstü çizili satırda fark yok: `content strikethrough` istisnasını düşürün. `buildContentAttrs` `strikethrough="true"` yazmaz; üstü çizili metin, şimdi yalnızca çift çizgiyi bildiren `doubleStrikethrough` notunun yerine tüm üstü çizili metni bildiren bir notla bildirilir. `tests/strike.test.js`, `tests/vocabulary.test.js`, `tests/editor-checks.test.js` ve kit testini güncelleyin.
- İkisi de doğrulanırsa `superscriptStrike` kontrolünü kaldırın; ikisi de düşerse de kaldırın (artık hiçbir çıktı onu yazmaz). Yalnızca biri doğrulanırsa kontrol kalan özniteliği saymaya devam eder: `count`'u ve iletisini daraltın.
- `inconclusive` — başka bir şey görünüyor, ya da m² ile dipnot işareti farklı davranıyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are the undocumented `superscript` and `strikethrough` attributes read? Superscript (m² and the footnote mark) and the struck-through line are recorded separately: write one label for each. **Check:** `superscriptStrike`. **Exceptions:** `content superscript`, `content strikethrough`.

- `superscript-read` — the 2 of "m2" and footnote mark 1 small and raised: count the `content superscript` exception as verified.
- `superscript-not-read` — no difference from the plain reference on either line: drop the `content superscript` exception. In `js/udf-generator.js`, `buildContentAttrs` and the places that write note marks (`processParagraph`, `appendNotesSection`, `processTableCell`) stop writing `superscript="true"`; note marks stay small at `size="10"`. Report superscript text in a conversion note, as the `subscript` note reports subscript (`js/docx-parser.js`). Update `tests/vocabulary.test.js`, `tests/notes.test.js`, `tests/editor-checks.test.js` and the `superscript-strike` test in `tests/editor-kit.test.js`.
- `strikethrough-read` — "iptal edilen metin" struck through: count the `content strikethrough` exception as verified.
- `strikethrough-not-read` — no difference on the struck-through line: drop the `content strikethrough` exception. `buildContentAttrs` stops writing `strikethrough="true"`; struck text is reported by a note covering all struck text, in place of the `doubleStrikethrough` note, which now reports only the double line. Update `tests/strike.test.js`, `tests/vocabulary.test.js`, `tests/editor-checks.test.js` and the kit test.
- If both are verified, retire the `superscriptStrike` check; if both are dropped, retire it too (no output writes them any more). If only one is verified, the check keeps counting the other attribute: narrow its `count` and message.
- `inconclusive` — anything else, or m² and the footnote mark behave differently: change nothing, record it.

### `dash-numbering`

**Soru:** Belgelenmemiş `NUMBER_TYPE_NUMBER_TRE` numara türü "1-" olarak gösteriliyor mu? **Kontrol:** `dashNumbering`. **İstisna:** `paragraph NumberType="NUMBER_TYPE_NUMBER_TRE"`.

- `dash` — numaralar "1-, 2-, 3-": istisnayı doğrulanmış sayın ve `dashNumbering` kontrolünü kaldırın. README'nin "Limitations" bölümündeki belgelenmemiş iki değeri anan satırdan bu değeri çıkarın.
- `other-type` — "1., 2., 3." gibi başka bir biçim (hangisi olduğu nota yazılır): değer başka bir tür olarak okunuyor. `js/utils.js` içinde `listNumberType`, `-` sonekli ondalık düzey için tür vermesin; işaretleri böylece öteki desteklenmeyen numaralar gibi metin olarak yazılır (`listNumbersAsText`). İstisnayı düşürün ve `dashNumbering` kontrolünü kaldırın; `tests/vocabulary.test.js` (`'%1-'` derlem satırı), `tests/list-markers.test.js`, `tests/list-styles.test.js`, `tests/conversion.test.js`, `tests/petitions.test.js` ve kit testini güncelleyin.
- `no-numbers` — hiç numara yok: değer okunmuyor. `other-type`'taki değişikliğin aynısı.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Is the undocumented `NUMBER_TYPE_NUMBER_TRE` number type shown as "1-"? **Check:** `dashNumbering`. **Exception:** `paragraph NumberType="NUMBER_TYPE_NUMBER_TRE"`.

- `dash` — numbered "1-, 2-, 3-": count the exception as verified and retire the `dashNumbering` check. Take the value out of the README "Limitations" line on the two undocumented values.
- `other-type` — another style such as "1., 2., 3." (the note says which): the value is read as another type. In `js/utils.js`, `listNumberType` gives no type for a decimal level with a `-` suffix, so its markers are written as text like any other number UDF doesn't have (`listNumbersAsText`). Drop the exception and retire the `dashNumbering` check; update `tests/vocabulary.test.js` (the `'%1-'` corpus row), `tests/list-markers.test.js`, `tests/list-styles.test.js`, `tests/conversion.test.js`, `tests/petitions.test.js` and the kit test.
- `no-numbers` — no numbers at all: the value isn't read. The same change as for `other-type`.
- `inconclusive` — anything else: change nothing, record it.

### `table-borders`

**Soru:** Kenarlıksız tablo (`border="borderNone"`), dikey birleştirme, boş yer tutucu hücre ve hücre kenarlıkları (`borderSpec`) doğru gösteriliyor mu? Dört nokta ayrı ayrı kaydedilir: her biri için bir etiket yazın. **Kontrol:** `tableMergesBorders`. **İstisna:** `table border="borderNone"`.

- `table-none-read` — üstteki tabloda hiç çizgi yok: `table border="borderNone"` istisnasını doğrulanmış sayın.
- `table-none-not-read` — üstteki tabloda çizgi var: istisnayı düşürün. `js/udf-generator.js` içinde `tableElement` (`const border = ...`), görünür kenarı olmayan bir tabloyu `border="borderCell"` ve her hücresinde belgelenmiş `border="borderNone"` ile yazsın. `tests/borders.test.js`, `tests/vocabulary.test.js`, `tests/editor-checks.test.js` ve kit testindeki (`borderless.getAttribute('border')`) beklentileri güncelleyin.
- `placeholder-ok` — ikinci satırın solundaki boş yer tutucu hücrenin çizgisi yok: hücredeki `border="borderNone"` ve yer tutucu hücre olduğu gibi kalır.
- `placeholder-lines` — yer tutucu hücrenin çizgileri var: Docs.md bir hücrenin tüm kenarlarını gizlemenin başka bir yolunu vermediği için (`borderSpec` 1–14 arasıdır) üreteç değişmez. README'nin "Tables" bölümüne yer tutucu hücrelerin çizgiyle göründüğünü ekleyin; kontrol kalır.
- `merge-ok` — "Dikey birleşik" hücre iki satır boyunca tek hücre gibi, arada çizgi yok: dikey birleştirmenin `borderSpec` ile yazılışı olduğu gibi kalır.
- `merge-line` — arada yatay çizgi var: üreteç değişmez (biçimde `rowspan` yok). README'nin "Tables" bölümüne dikey birleştirmenin satırlar arasında çizgiyle göründüğünü ekleyin; kontrol kalır.
- `cellspec-ok` — "Solu ve üstü çizgisiz" hücrenin yalnızca sağ ve alt çizgisi var: README'deki "Tables" bölümünün `borderSpec`'in dikey birleştirme dışındaki hücrelerde denetlenmediğini söyleyen cümlesini kaydın bağlantısıyla değiştirin.
- `cellspec-wrong` — o hücre başka çizgiler gösteriyor: üreteç değişmez; README'ye editörün hücre kenarlarını nasıl gösterdiğini ekleyin; kontrol kalır.
- Dört nokta da doğruysa `tableMergesBorders` kontrolü kaldırılmaz, daraltılır: örneğin yoklamadığı `colspan` ve `borderStyle` çizgileri için kalır. `js/editor-checks.js` içindeki `count`'unu ve iki dildeki iletisini buna göre daraltın.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are a borderless table (`border="borderNone"`), a vertical merge, an empty placeholder cell and cell borders (`borderSpec`) shown right? The four points are recorded separately: write one label for each. **Check:** `tableMergesBorders`. **Exception:** `table border="borderNone"`.

- `table-none-read` — no lines at all in the upper table: count the `table border="borderNone"` exception as verified.
- `table-none-not-read` — lines in the upper table: drop the exception. In `js/udf-generator.js`, `tableElement` (`const border = ...`) writes a table with no visible edge as `border="borderCell"` with the documented `border="borderNone"` on every cell. Update what `tests/borders.test.js`, `tests/vocabulary.test.js`, `tests/editor-checks.test.js` and the kit test (`borderless.getAttribute('border')`) expect.
- `placeholder-ok` — the empty placeholder cell left of the second row has no lines: keep the cell's `border="borderNone"` and the placeholder cell.
- `placeholder-lines` — the placeholder cell shows lines: Docs.md gives no other way to hide all of a cell's edges (`borderSpec` runs from 1 to 14), so the generator doesn't change. Add to the README's "Tables" section that placeholder cells show with lines; the check stays.
- `merge-ok` — the "Dikey birleşik" cell looks like one cell across two rows, no line across it: keep how a vertical merge is written with `borderSpec`.
- `merge-line` — a line across it: the generator doesn't change (the format has no `rowspan`). Add to the README's "Tables" section that a vertical merge shows a line between its rows; the check stays.
- `cellspec-ok` — the "Solu ve üstü çizgisiz" cell shows only its right and bottom lines: replace the README "Tables" sentence saying `borderSpec` on cells outside a vertical merge hasn't been checked with the record's link.
- `cellspec-wrong` — that cell shows other lines: the generator doesn't change; add how the editor shows the cell's edges to the README; the check stays.
- If all four points are right, the `tableMergesBorders` check is narrowed, not retired: it stays for `colspan` and `borderStyle` lines, which the sample doesn't probe. Narrow its `count` in `js/editor-checks.js` and its message in both languages to match.
- `inconclusive` — anything else: change nothing, record it.

### `header-footer`

**Soru:** Üst bilgi ve alt bilgi, yazıları ve resimleriyle her sayfada gösteriliyor mu? **Kontrol:** `headerFooter`. **İstisna:** yok.

- `every-page` — "ÜST BİLGİ" ve "ALT BİLGİ", yazıları ve mavi kare resimleriyle iki sayfada da: `headerFooter` kontrolünü kaldırın; README'nin "Limitations" bölümündeki üst bilgi resminin denetlenmediğini söyleyen cümleyi kaydın bağlantısıyla değiştirin.
- `first-page-only` — yalnızca 1. sayfada: üreteç değişmez (biçimde tek bir üst ve alt bilgi var). `headerFooter` kontrolü kalır, iki dildeki iletisi yalnızca ilk sayfada göründüklerini söyleyecek biçimde değişir; `js/docx-parser.js` içindeki `parseHeadersFooters` belgesi ile `js/i18n.js` içindeki `notes.headerFooterOnEveryPage` iletisi, editörün üst ve alt bilgiyi her sayfada gösterdiğini söylediği için düzeltilir; README'nin "Limitations" bölümüne bir satır eklenir.
- `not-shown` — hiç görünmüyor: `<header>` ve `<footer>` okunmuyor. `js/udf-generator.js` içinde `generate`, `headerFooterElement` ile onları yazmasın; `js/docx-parser.js` her üst ve alt bilgiyi mevcut `headersFooters` notuyla bildirsin. `headerFooter` kontrolünü kaldırın; `tests/headers.test.js`, `tests/header-first-page.test.js`, `tests/vocabulary.test.js` ve kit testini güncelleyin.
- `no-picture` — yazılar görünüyor, resimler eksik: `headerFooterElement` üst ve alt bilgideki resimleri yazmasın, onları `headersFooters` notu bildirsin; yazılar kalır. `headerFooter` kontrolü yalnızca yazılar için kalır, iletisinden resimler çıkarılır; `tests/headers.test.js`, `tests/vocabulary.test.js` (`<header>` içindeki `<image>` testi) ve kit testini güncelleyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are the header and footer, with their text and pictures, shown on every page? **Check:** `headerFooter`. **Exception:** none.

- `every-page` — "ÜST BİLGİ" and "ALT BİLGİ", with their text and blue square pictures, on both pages: retire the `headerFooter` check, and replace the README "Limitations" sentence saying how a header picture shows hasn't been checked with the record's link.
- `first-page-only` — only on page 1: the generator doesn't change (the format has a single header and footer). The `headerFooter` check stays, its message in both languages changed to say they show on the first page only; the `parseHeadersFooters` doc comment in `js/docx-parser.js` and the `notes.headerFooterOnEveryPage` message in `js/i18n.js`, which say the editor shows the header and footer on every page, are corrected; a line is added to the README's "Limitations".
- `not-shown` — not at all: `<header>` and `<footer>` aren't read. In `js/udf-generator.js`, `generate` stops writing them with `headerFooterElement`, and `js/docx-parser.js` reports every header and footer in the existing `headersFooters` note. Retire the `headerFooter` check; update `tests/headers.test.js`, `tests/header-first-page.test.js`, `tests/vocabulary.test.js` and the kit test.
- `no-picture` — the text shows, the pictures don't: `headerFooterElement` stops writing pictures in the header and footer, and the `headersFooters` note reports them; the text stays. The `headerFooter` check stays for the text, with pictures taken out of its message; update `tests/headers.test.js`, `tests/vocabulary.test.js` (the `<image>` inside `<header>` test) and the kit test.
- `inconclusive` — anything else: change nothing, record it.

### `page-background`

**Soru:** `<properties>` içindeki `<bgImage>` resmi, her sayfada metnin arkasında, kenar boşluklarının bıraktığı yerde mi çiziliyor? Docs.md yalnızca öznitelikleri verir, resmin nasıl yerleştirildiğini söylemez. **Kontrol:** `pageBackground`. **İstisna:** yok.

- `placed` — mavi çerçeveli kare iki sayfada da metnin arkasında, beklenen yerde ve boyutta: `pageBackground` kontrolünü kaldırın; README'nin "Limitations" bölümündeki arka plan satırını kaydın bağlantısıyla değiştirin.
- `other-place` — her sayfada, metnin arkasında ama başka yerde, başka boyutta ya da bozuk: resmin kenar boşluklarına değil sayfaya ya da kendi boyutuna göre çizildiğini nota yazın. `js/udf-generator.js` içindeki `generateBackground` kenar boşluklarını buna göre yazar, gerekirse `js/docx-parser.js` içindeki `finishBackground` resmi önce sayfa boyutunda bir tuvale çizer; `tests/page-background.test.js` güncellenir; kontrol kalır.
- `first-page-only` — yalnızca 1. sayfada: üreteç değişmez; kontrolün iletisi iki dilde bunu söyler ve README'nin "Limitations" bölümüne bir satır eklenir.
- `over-text` ya da `not-shown` — metni örtüyor ya da hiç görünmüyor: `generateBackground` `<bgImage>` yazmasın, `chooseBackground` her arka planı `headersFooters` notuyla bildirsin; `pageBackground` kontrolünü kaldırın; `tests/page-background.test.js`, `tests/vocabulary.test.js` ve kit testini güncelleyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Is the `<bgImage>` picture in `<properties>` drawn behind the text on every page, in the room its margins leave? Docs.md gives only the attributes, not how the picture is placed. **Check:** `pageBackground`. **Exception:** none.

- `placed` — the blue-framed square behind the text on both pages, at the expected place and size: retire the `pageBackground` check, and replace the background line of the README's "Limitations" with the record's link.
- `other-place` — on every page, behind the text, but elsewhere, at another size or distorted: write in the note whether the picture is drawn by the page or by its own size rather than its margins. `generateBackground` in `js/udf-generator.js` writes the margins to match and, if needed, `finishBackground` in `js/docx-parser.js` first draws the picture on a page-sized canvas; update `tests/page-background.test.js`; the check stays.
- `first-page-only` — only on page 1: the generator doesn't change; the check's message says so in both languages, and a line is added to the README's "Limitations".
- `over-text` or `not-shown` — over the text, or not at all: `generateBackground` stops writing `<bgImage>`, and `chooseBackground` reports every background in the `headersFooters` note. Retire the `pageBackground` check; update `tests/page-background.test.js`, `tests/vocabulary.test.js` and the kit test.
- `inconclusive` — anything else: change nothing, record it.

### `list-numbering`

**Soru:** Editör bir listenin (`ListId`) numaralarını nasıl sayıyor: numarasız bir paragraftan sonra, yeni bir üst maddenin altındaki alt düzeyde ve ayrı bir `ListId`'de? #226'dan beri aynı soyut numaralandırmayı (`w:abstractNum`) paylaşan listeler, aralarında numarasız paragraflar olsa da tek bir `ListId` ile yazılır; bu, editörün `ListId` başına ve araya giren paragraflardan sonra da saymayı sürdürdüğü varsayımına dayanır. Son üç etiket birlikte görülebilir: görülen her farkın etiketini virgülle ayırarak yazın. **Kontrol:** yok. **İstisna:** yok.

- `continues` — 1., a), b), 2., a), numarasız paragraf, 3., ayrı listede 1.: editör bir `ListId`'yi Word gibi sayıyor. #226'nın gruplaması (`js/docx-parser.js` içindeki `assignListGroups` ve `groupListItems`) olduğu gibi kalır. Vizyon işinin (#5) kayıtlarındaki "Lists that share a numbering definition" maddesini kaydın bağlantısıyla kaldırın ve README'deki "Editor validation kit" girişindeki açık sorulardan `ListId` sayımını çıkarın. Hiç yeniden başlamayan bir düzeyin (`w:lvlRestart w:val="0"`) numaraları zaten metin olarak yazılır.
- `restarts-after-gap` — "üç" 1. gösteriyor: editör bir `ListId`'yi numarasız bir paragraftan sonra yeniden başlatıyor. UDF bir başlangıç değeri yazamadığı için Word'ün sürdürdüğü sayı korunamaz: `js/docx-parser.js` içinde `assignListGroups`, bir grubun maddesinden sonra liste öznitelikleri olmadan yazılan bir paragraf geldiyse o grubun sonraki numaralı paragraflarını sıra dışı saysın ve mevcut `listMarkers` notuyla bildirsin (grup kimliği değişmez). README'deki "List groups" metnine ve `listMarkers` satırına bunu ekleyin; `tests/list-continuation.test.js` ve `tests/list-markers.test.js` içinde araya numarasız paragraf giren listelerin bulgularını bekleyen testler ekleyin.
- `sublevel-continues` — ikinci "a" c) gösteriyor: editör bir düzeyi yeni bir üst maddenin altında yeniden başlatmıyor. `js/docx-parser.js` içinde `groupListItems`, bir üst madde gelince alt düzeylerin sayımını (`group.counts`, `group.numbers`) sıfırlamasın: 1'den yeniden başlayan bir alt düzey böylece editörün sayımına uymaz ve listenin numaraları metin olarak yazılır. `tests/list-continuation.test.js`, `tests/list-numbers-text.test.js` ve README'deki "Lists" metnini güncelleyin.
- `shared-counter` — ayrı liste 4. (ya da 1. dışında başka bir numara) gösteriyor: editör `ListId` başına saymıyor. Gördüğünüz numarayı nota yazın. `js/docx-parser.js` içinde `assignListGroups`, belgenin (ya da üst bilginin, alt bilginin) ilk numaralı grubundan sonraki her grubun numaralı paragraflarını sıra dışı saysın ve `listMarkers` ile bildirsin. #226'nın gruplaması kalır, çünkü aynı sayaçtaki listelerin numaraları yine sürer. README'deki "List groups" metnini ve `listMarkers` satırını, `tests/list-continuation.test.js` ile `tests/list-markers.test.js`'yi güncelleyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** How does the editor count a list's (`ListId`) numbers: after an unnumbered paragraph, at a sub-level under a new parent item, and in a separate `ListId`? Since #226, lists that share an abstract numbering (`w:abstractNum`) are written with one `ListId`, even with unnumbered paragraphs between them; that rests on the editor counting per `ListId` and going on counting after paragraphs in between. The last three labels can show together: write the label of each difference you see, comma-separated. **Check:** none. **Exception:** none.

- `continues` — 1., a), b), 2., a), the unnumbered paragraph, 3., then 1. in the separate list: the editor counts a `ListId` as Word does. Keep #226's grouping (`assignListGroups` and `groupListItems` in `js/docx-parser.js`). Remove the "Lists that share a numbering definition" record from the vision issue (#5) with the record's link, and take `ListId` counting out of the open questions listed at the start of the README's "Editor validation kit". The numbers of a level that never restarts (`w:lvlRestart w:val="0"`) are already written as text.
- `restarts-after-gap` — "üç" shows 1.: the editor restarts a `ListId` after an unnumbered paragraph. The UDF can't write a start value, so the number Word carries on can't be kept: in `js/docx-parser.js`, `assignListGroups` counts a group's later numbered paragraphs as out of step once a paragraph written without list attributes has come after one of the group's items, and reports them in the existing `listMarkers` note (the group's id doesn't change). Add this to the README's "List groups" text and its `listMarkers` row; add tests to `tests/list-continuation.test.js` and `tests/list-markers.test.js` that expect the findings of a list with an unnumbered paragraph between its items.
- `sublevel-continues` — the second "a" shows c): the editor doesn't restart a level under a new parent item. In `js/docx-parser.js`, `groupListItems` no longer clears the deeper levels' counts (`group.counts`, `group.numbers`) at a parent item: a level that restarts at 1 then doesn't match the editor's count, and the list's numbers are written as text. Update `tests/list-continuation.test.js`, `tests/list-numbers-text.test.js` and the README's "Lists" text.
- `shared-counter` — the separate list shows 4. (or any number other than 1.): the editor doesn't count per `ListId`. Write the number you see in the note. In `js/docx-parser.js`, `assignListGroups` counts the numbered paragraphs of every group after the first numbered group of the document (or of the header or footer) as out of step and reports them in `listMarkers`. #226's grouping stays, since the lists of one counter still continue one another. Update the README's "List groups" text and `listMarkers` row, `tests/list-continuation.test.js` and `tests/list-markers.test.js`.
- `inconclusive` — anything else: change nothing, record it.

### `list-level-indent`

**Soru:** Editör liste paragraflarını `ListLevel`'e göre kendiliğinden girintiliyor mu? Dönüştürücü bir düzeyin `numbering.xml`'deki girintisini (`w:lvl/w:pPr/w:ind`) Word'deki gibi çözer ve liste paragrafına `LeftIndent` olarak yazar. **Kontrol:** `automaticLists` (kalır; bu örnek yalnızca girintiyi yanıtlar). **İstisna:** yok.

- `uses-left-indent` — ilk iki madde 36 ve 72 pt işaretlerinin altında: editör `LeftIndent`'i kullanıyor. Eşleme doğru, olduğu gibi kalır. Üçüncü madde (`LeftIndent="0.0"`) sol kenarda değilse editör girintisi 0 olan bir maddeyi düzeyine göre girintiliyor demektir; nota yazın. Liste paragraflarındaki asılı girinti `hanging-indent` örneğini bekler.
- `additive` — ilk iki madde işaretlerin sağında: editör kendi düzey girintisini `LeftIndent`'e ekliyor. Üçüncü maddenin konumu 0. düzeyin ek girintisini gösterir. `js/udf-generator.js` içindeki `buildParagraphElement`, liste paragrafının `LeftIndent`'inden editörün o `ListLevel` için eklediğini çıkarsın ve 0'ın altına düşeni 0 yapsın. `tests/list-numbers-text.test.js`, `tests/indents.test.js`, `tests/editor-kit.test.js` içindeki `list-level-indent` testini ve README'deki "Lists" metnini güncelleyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Does the editor indent list paragraphs by their `ListLevel` on its own? The converter resolves a level's indent in `numbering.xml` (`w:lvl/w:pPr/w:ind`) as Word does and writes it as the list paragraph's `LeftIndent`. **Check:** `automaticLists` (stays; this sample answers only the indent). **Exception:** none.

- `uses-left-indent` — the first two items under the 36 and 72 pt marks: the editor uses `LeftIndent`. The mapping is right, keep it. If the third item (`LeftIndent="0.0"`) isn't at the margin, the editor indents an item whose indent is 0 by its level; write it in the note. Hanging indents on list paragraphs wait on the `hanging-indent` sample.
- `additive` — the first two items right of the marks: the editor adds its own level indent to `LeftIndent`. The third item's position shows what it adds at level 0. `buildParagraphElement` in `js/udf-generator.js` subtracts what the editor adds for the paragraph's `ListLevel` from a list paragraph's `LeftIndent`, clamped at 0. Update `tests/list-numbers-text.test.js`, `tests/indents.test.js`, the `list-level-indent` test in `tests/editor-kit.test.js` and the README's "Lists" text.
- `inconclusive` — anything else: change nothing, record it.

### `tabs-justified`

**Soru:** Sekme durakları (`TabSet`) iki yana yaslı bir paragrafta (`Alignment="3"`) da uygulanıyor mu? Türk dilekçeleri çoğunlukla baştan sona iki yana yaslıdır ve taraf bloğu (`DAVACI :<sekme>Ad Soyad`) bu paragraflarda sekme duraklarıyla hizalanır. UDF bir Swing biçemli belgesidir ve standart Swing'in `ParagraphView`'ı sola yaslı olmayan bir paragrafta `TabSet`'i yok sayar (sekme sabit 10 pt ilerler). Örnek, sola yaslı bir satırı, iki yana yaslı bir satırı ve iki yana yaslı, birden çok satırlı bir paragrafı aynı 96 pt durağıyla yoklar; ölçünün nereden alındığı sorusu `tabset-origin`'indir. **Kontrol:** `tabStops` (kalır; bu örnek onu kaldırmaz). **İstisna:** yok.

- `honours` — üç `|` de 96 pt işaretinin altında: editör iki yana yaslı paragraflarda da `TabSet`'i uyguluyor. Hiçbir şeyi değiştirmeyin; kaydedin ve README'deki "Editor validation kit" girişindeki açık sorulardan "whether `TabSet` applies in a justified paragraph" sorusunu ve "Tab stops" bölümünde onu söyleyen satırı kaydın bağlantısıyla çıkarın.
- `ignores-justified` — sola yaslı satırdaki `|` işaretin altında, iki yana yaslı satırlardakiler "etiket"ten kısa, sabit bir boşluk sonra: editör iki yana yaslı paragrafta `TabSet`'i yok sayıyor. `js/udf-generator.js` içinde `buildParagraphElement`, sekme içeren iki yana yaslı bir paragrafı sola yaslı (`Alignment="0"`) yazsın: Word bir paragrafın son satırını iki yana yaslamaz ve sekmeyle hizalanan bir taraf bloğu ya da imza satırı tek satırdır. README'nin "Tab stops" bölümü ve hizalama metni bunu söylesin, `tests/tabs.test.js` içinde bir test bunu sabitlesin. Birden çok satırlı paragrafın öteki satırlarının iki yana yaslanıp yaslanmadığını da nota yazın.
- `ignores-all` — hiçbir `|` işaretin altında değil: bu, `tabset-origin` sorusunun alanıdır. O örneğin sonucuyla birlikte kaydedin; burada hiçbir şeyi değiştirmeyin.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Are tab stops (`TabSet`) applied in a justified paragraph (`Alignment="3"`) too? Turkish petitions are usually justified throughout, and the party block (`DAVACI :<tab>Ad Soyad`) is aligned with tab stops in those paragraphs. The UDF is a Swing styled document, and stock Swing's `ParagraphView` ignores `TabSet` in a paragraph that isn't left-aligned (a tab moves a fixed 10 pt). The sample probes a left-aligned line, a justified line and a justified paragraph of several lines with the same 96 pt stop; where the position is measured from is `tabset-origin`'s question. **Check:** `tabStops` (it stays; this sample doesn't retire it). **Exception:** none.

- `honours` — all three `|` under the 96 pt mark: the editor applies `TabSet` in justified paragraphs too. Change nothing; record it, and take "whether `TabSet` applies in a justified paragraph" out of the open questions at the start of the README's "Editor validation kit", and the line of its "Tab stops" section that says so, with the record's link.
- `ignores-justified` — the `|` of the left-aligned line under the mark, those of the justified lines a short fixed gap after "etiket": the editor ignores `TabSet` in a justified paragraph. In `js/udf-generator.js`, `buildParagraphElement` writes a justified paragraph that holds a tab as left-aligned (`Alignment="0"`), since Word leaves a paragraph's last line unjustified and a tab-aligned party block or signature line is one line. The README's "Tab stops" section and alignment text say so, and a test in `tests/tabs.test.js` pins it. Also record in the note whether the multi-line paragraph's other lines were justified.
- `ignores-all` — no `|` under the mark: that is the `tabset-origin` question's ground. Record it with that sample's outcome and change nothing here.
- `inconclusive` — anything else: change nothing, record it.

### `page-number`

**Soru:** Editör, Docs.md'deki tek örneğin `pageNumber-*` alt bilgi özniteliklerinden (`pageNumber-spec="BSP32_40"`, `pageNumber-fontBold`, `pageNumber-fontItalic`, `pageNumber-fontFace`, `pageNumber-fontSize`, `pageNumber-color`) bir sayfa numarası çiziyor mu? Dönüştürücü, alt bilgideki (yoksa üst bilgideki) `PAGE` alanı için `<footer>`'a bu altı özniteliği, alanın yazı tipi, boyutu, kalınlığı, eğikliği ve rengiyle yazar, alt bilginin sonuna da numara için boş bir satır ekler. UDF okuyan başka projeler belirteci bir bit kümesi olarak okuyor (8: sayfanın altı, 32: orta, yalnız numara); burada resmî editörde denenmedi. **Kontrol:** `headerFooter`. **İstisna:** yok.

- `shown` — her sayfanın altında, ortada, alt bilgi yazısının altındaki boş satırda doğru numara: hiçbir şey değişmez. README'deki "Headers and footers" bölümü, bunun editörde görüldüğünü kaydın bağlantısıyla söyler.
- `shown-elsewhere` — numara var ama başka yerde, başka biçimde ya da yazının üstünde: yerini (sol, orta, sağ; üst, alt) ve biçimini (`1`, `- 1 -`, `Sayfa 1`, `1/2`…) nota yazın. `js/udf-generator.js` içindeki `withPageNumberLine` ile `js/i18n.js` içindeki `notes.pageNumbers` buna göre değişir.
- `not-shown` — numara yok: `js/i18n.js` içindeki `notes.pageNumbers`, numaranın editörde elle eklenmesi gerektiğini söyler.
- `refused` — editör dosyayı açmıyor ya da hata veriyor: `js/udf-generator.js` içindeki `pageNumberAttrs` öznitelikleri yazmaz, `PAGE` alanı `headersFooters` notuyla bırakılır; iletiyi nota yazın.
- `inconclusive` — başka bir şey görünüyor: hiçbir şeyi değiştirmeyin, yalnızca kaydedin.

**Question:** Does the editor draw a page number from the `pageNumber-*` footer attributes of Docs.md's only example (`pageNumber-spec="BSP32_40"`, `pageNumber-fontBold`, `pageNumber-fontItalic`, `pageNumber-fontFace`, `pageNumber-fontSize`, `pageNumber-color`)? For a `PAGE` field in the footer (else the header), the converter writes those six attributes on `<footer>`, with the field's font, size, bold, italic and color, and adds an empty line for the number at the end of the footer. Other projects that read UDF files take the specification for a set of bits (8: bottom of the page, 32: middle, the number alone); it hasn't been tried in the official editor here. **Check:** `headerFooter`. **Exception:** none.

- `shown` — the right number at the bottom of each page, in the middle, on the empty line under the footer's text: nothing changes. The README's "Headers and footers" section says it was seen in the editor, with the record's link.
- `shown-elsewhere` — a number, but in another place or form, or over the text: write its position (left, centre, right; top, bottom) and form (`1`, `- 1 -`, `Sayfa 1`, `1/2`…) in the note. `withPageNumberLine` in `js/udf-generator.js` and `notes.pageNumbers` in `js/i18n.js` change to match.
- `not-shown` — no number: `notes.pageNumbers` in `js/i18n.js` says the number has to be added in the editor by hand.
- `refused` — the editor won't open the file or reports an error: `pageNumberAttrs` in `js/udf-generator.js` stops writing the attributes and the `PAGE` field is left out with the `headersFooters` note; write the message in the note.
- `inconclusive` — anything else: change nothing, record it.
