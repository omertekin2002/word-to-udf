/**
 * Interface language: Turkish by default, with English available
 * Strings live in the dictionaries below; markup marks them with data-i18n attributes:
 *   data-i18n="key"            - sets the element's text
 *   data-i18n-params='{"n":1}' - values for the {placeholders} of its data-i18n string (JSON);
 *                                a value {"dateTime": ms} or {"time": ms} is a moment, written
 *                                in the active language each time the string is shown
 *   data-i18n-html="key"       - sets the element's markup (dictionary strings only, never user input)
 *   data-i18n-attr="attr:key"  - sets an attribute; separate several pairs with ";"
 */

const I18N_STORAGE_KEY = 'word-to-udf.lang';
const I18N_DEFAULT_LANG = 'tr';

const I18N_STRINGS = {
    tr: {
        'meta.title': 'Word ve PDF’den UDF’ye Dönüştürücü | UYAP Belge Dönüştürücü',
        'meta.description': 'Word (.docx) ve PDF belgelerini çevrimiçi olarak UYAP UDF biçimine dönüştürün, UDF dosyalarını birleştirin. Ücretsiz, hızlı ve güvenli: dosyalarınız tarayıcınızdan hiç çıkmaz.',
        'banner.tagline': '.DOCX VE .PDF’TEN UYAP UDF’YE.',
        'lang.label': 'Dil',
        'nav.quickLinks': 'Hızlı bağlantılar',
        'nav.source': 'KAYNAK',
        'privacy.lead': 'Dosyalarınız tarayıcınızdan hiç çıkmaz.',
        'privacy.body': 'Dönüştürme ve birleştirme tamamen kendi bilgisayarınızda yapılır; hiçbir şey bir sunucuya yüklenmez.',
        'converts.title': 'DÖNÜŞTÜRÜLENLER',
        'converts.formatting': 'Kalın, italik, yazı tipleri, hizalama',
        'converts.tables': 'Tablolar ve kenarlıklar',
        'converts.lists': 'Numaralı ve madde işaretli listeler',
        'converts.notes': 'Dipnotlar, son notlar, ana üst ve alt bilgi',
        'converts.images': 'Görseller, OLE önizlemeleri dahil',
        'converts.pdf': 'PDF’lerdeki metin, tablolar ve görseller',
        'notYet.title': 'HENÜZ YOK',
        'notYet.fields': 'Otomatik güncellenen alanlar ve toplam sayfa sayısı',
        'notYet.comments': 'Açıklamalar',
        'notYet.trackChanges': 'Değişiklik izleme: değişiklikler kabul edilmiş sayılır ve bildirilir',
        'notYet.ocr': 'Taranmış PDF’lerde metin tanıma (OCR): bu sayfalar görsel olarak yazılır',
        'notYet.check': 'Atlanan ya da tam aktarılamayan kısımlar her dönüştürmeden sonra listelenir; imzalamadan önce sonucu UYAP editöründe kontrol edin',
        'convert.heading': 'DÖNÜŞTÜR',
        'upload.title': 'BİR WORD YA DA PDF BELGESİ SEÇİN',
        'upload.inputLabel': 'Word ya da PDF belgesi yükleyin',
        'upload.text': '<strong>.docx</strong> ya da <strong>.pdf</strong> dosyanızı buraya sürükleyip bırakın',
        'upload.subtext': 'ya da <u>göz atmak için tıklayın</u>',
        'file.remove': 'Kaldır',
        'file.removeLabel': 'Dosyayı kaldır',
        'file.onlyOne': 'Dosyalar birer birer dönüştürülür: yalnızca “{name}” alındı. Diğerlerini bu dönüştürme bitince ayrı ayrı ekleyin.',
        'convert.button': 'UDF’YE DÖNÜŞTÜR →',
        'progress.label': 'Dönüştürme ilerlemesi',
        'progress.parsing': 'Belge okunuyor...',
        'progress.page': 'Sayfa {page} / {pages}',
        'progress.converting': 'UDF biçimine dönüştürülüyor...',
        'progress.complete': 'Dönüştürme tamamlandı!',
        'download.burst': 'TAMAM!',
        'download.success': 'Dönüştürme tamamlandı.',
        'download.button': 'UDF DOSYASINI İNDİR',
        'download.another': 'Başka bir dosya dönüştür',
        'download.replace': 'KAYNAĞI DEĞİŞTİR',
        'download.replaceInputLabel': 'Yeni kaynak Word ya da PDF belgesini seçin',
        'download.saveNotes': 'NOTLARI KAYDET (.TXT)',
        'download.print': 'NOTLARI YAZDIR',
        'receipt.title': 'WORD TO UDF: DÖNÜŞÜM NOTLARI',
        'receipt.notVerified': 'Bu notlar Word to UDF dönüştürücüsüyle tarayıcıda hazırlandı ve UYAP Doküman Editörü’nde kontrol edilmedi. İmzalamadan önce .udf dosyasını UYAP Doküman Editörü’nde açıp kontrol edin.',
        'receipt.sourceHash': 'Kaynak SHA-256: {hash}',
        'receipt.output': 'UDF dosyası: {output}',
        'receipt.outputHash': 'UDF SHA-256: {hash}',
        'receipt.converted': 'Dönüştürüldü: {time}',
        'receipt.noNotes': 'Dönüştürücü bu dönüşümle ilgili bir not bildirmedi.',
        'receipt.filename': '{name}-donusum-notlari.txt',
        'checks.title': 'UYAP editöründe kontrol edin',
        'checks.help': 'Bu belgede, UYAP Doküman Editörü’nde nasıl göründüğü henüz doğrulanmamış şu öğeler var. İmzalamadan önce .udf dosyasını editörde açıp bunlara bakın.',
        'checks.headerFooter': 'Üst ve alt bilgi: her sayfada, görselleriyle birlikte göründüğünü; sayfa numarası varsa her sayfanın altında, ortada, doğru numaranın çıktığını ve alt bilgi yazısıyla üst üste gelmediğini kontrol edin.',
        'checks.pageBackground': 'Sayfa arka planı: antetli kâğıt ya da filigran resminin her sayfada, metnin arkasında, doğru yerde ve boyutta göründüğünü ve metnin okunduğunu kontrol edin.',
        'checks.hangingIndent': 'Asılı girintiler: asılı ve numaralı paragrafların ilk satırının, diğer satırlarından daha solda başladığını kontrol edin.',
        'checks.tabStops': 'Sekme durakları: taraf bloklarında, tutarlarda, imza satırlarında ve noktalı öncülerde hizalı metni, altı çizili sekmelerle yapılan doldurma çizgilerini kontrol edin.',
        'checks.tableLayout': 'Tablolar: tablonun ve sütunların genişliğini ve, varsa, her sayfada yinelenen başlık satırlarını kontrol edin.',
        'checks.tallRows': 'Bir sayfadan uzun tablo satırları: satırın sonraki sayfada sürdüğünü ve metninin sonuna kadar göründüğünü kontrol edin.',
        'checks.tableMergesBorders': 'Birleştirilmiş hücreler ve hücre kenarlıkları: birleşik hücrelerin ve kenarlıkların özgün belgedeki gibi göründüğünü kontrol edin.',
        'checks.dashNumbering': '“1-” biçimli numaralar: liste numaralarının “1-”, “2-” biçiminde göründüğünü kontrol edin.',
        'checks.automaticLists': 'Otomatik listeler: numaraların ve madde işaretlerinin özgün belgedeki gibi sıralandığını, girintilendiğini ve biçimlendiğini, alt satırların hizasını kontrol edin.',
        'checks.superscriptStrike': 'Üst simge ve üstü çizili metin: dipnot işaretlerinin ve üst simgelerin yukarıda durduğunu, üstü çizili metnin çizili göründüğünü kontrol edin.',
        'checks.astralCharacters': 'Emoji gibi özel karakterler: bu karakterlerden sonra gelen metnin biçiminin kaymadığını kontrol edin.',
        'fileSize.shown': '{size}',
        'fileSize.bytes': 'bayt',
        'result.source': 'Kaynak: {name} ({size}, değiştirilme {modified})',
        'result.sourceUndated': 'Kaynak: {name} ({size})',
        'result.converted': 'Dönüştürüldü: {time}',
        'result.output': 'İndirilecek: {output}',
        'result.announce': 'Dönüştürme tamamlandı.',
        'result.announceOneNote': 'Dönüştürme tamamlandı. Bu dönüşümle ilgili 1 not var.',
        'result.announceNotes': 'Dönüştürme tamamlandı. Bu dönüşümle ilgili {count} not var.',
        'notes.title': 'Bu dönüşümle ilgili notlar',
        'notes.count': 'Sayı: {count}',
        'notes.tierContent': 'İçerik değişti ya da atlandı',
        'notes.tierLayout': 'Yapı ve düzen değişti',
        'notes.tierFormatting': 'Biçim yaklaşık olarak korundu',
        'notes.examples': 'Örnekler:',
        'notes.where': 'Nerede:',
        'notes.locationHelp': 'Paragraf numaraları, belgenin gövdesindeki paragrafları baştan sayar: boş satırlar dahil, tablolardaki ve metin kutularındaki paragraflar hariç. Word’de Giriş sekmesindeki ¶ düğmesi her paragrafın sonunu gösterir. Tablolar da baştan sayılır; satırlar yukarıdan aşağıya, hücreler soldan sağa.',
        'notes.location.paragraph': 'Paragraf {paragraph}',
        'notes.location.cell': 'Tablo {table}, satır {row}, hücre {cell}',
        'notes.location.header': 'Üst bilgi',
        'notes.location.footer': 'Alt bilgi',
        'notes.location.page': 'Sayfa {page}',
        'notes.location.footnote': 'Dipnot',
        'notes.location.endnote': 'Son not',
        'notes.location.heading': '“{heading}” başlığı altında',
        'notes.damagedParts': 'Word dosyasının bazı parçaları hasarlı ya da eksik. Örneklerde adı geçen parçalar: footnotes dipnotlar, endnotes son notlar, header üst bilgi, footer alt bilgi, styles stiller, numbering listeler, document asıl metin. Okunabilen içerik yazıldı, geri kalanı eksik ya da yanlış olabilir. Dönüştürülen dosyayı Word’deki belgeyle karşılaştırın; Word belgeyi eksiksiz açıyorsa yeniden kaydedip o dosyayı dönüştürün.',
        'notes.headersFooters': 'Üst ve alt bilgilerin bir kısmı dönüştürülmedi. UDF’de tek bir üst bilgi ve tek bir alt bilgi var; bunlar belgenin en uzun bölümünden alındı. Şunlar yazılmadı: UDF’ye aktarılamayan sayfa numaraları (1’den başlamayan, baştan başlayan ya da Romen rakamlı olanlar) ve tek başına duran sayfa sayısı, çizilemeyen filigranlar, birden çok filigran ya da arka plan resmi varsa biri dışındakiler, çift sayfaların ve öteki bölümlerin farklı üst/alt bilgileri ile başka bir alt bilgi varken ilk sayfanınki. Üst ya da alt bilgideki bir tablonun yazıları, kenarlıkları olmadan, sekmeli satırlar olarak yazıldı. Eksik kalan gerekiyorsa UYAP editöründe ekleyin ya da Word’de ana üst veya alt bilgiye yazın.',
        'notes.pageNumbers': 'Sayfa numarası, UYAP editörünün kendi sayfa numarası olarak yazıldı: her sayfanın altında, ortada, yalnız numara görünür ve 1’den başlar. Belgede numaranın yanında “Sayfa” gibi bir söz ya da toplam sayfa sayısı varsa bunlar yazılmadı (başka bir yazının parçası gibi duran bir söz ise numarasız kaldı); numara başka bir yerdeyse, örneğin sağda ya da üst bilgide, yeri değişti. İmzalamadan önce UYAP editöründe kontrol edin.',
        'notes.headerFooterOnEveryPage': 'Üst bilgi, alt bilgi ya da sayfa arka planı her sayfaya yazıldı, ancak Word onu bazı sayfalarda göstermiyor: “Farklı İlk Sayfa” ya da “Tek ve Çift Sayfalarda Farklı” seçili ve o sayfaların kendi üst/alt bilgisi var ya da boş, veya belgenin bir bölümünde hiç yok. UDF’de tek bir üst ve alt bilgi var ve UYAP editörü onu her sayfada gösteriyor. İlk sayfanın kendi üst bilgisi, örneğin bir antet, o sayfanın metninin başına yazıldı. Bazı sayfalarda görünmemesi gerekiyorsa UYAP editöründe kontrol edin.',
        'notes.comments': 'Açıklamalar (yorumlar) dönüştürülmedi. Gerekli bir açıklama varsa metnini Word’de belgenin gövdesine yazın.',
        'notes.hiddenText': 'Gizli metin ve nesneler dönüştürülmedi: Word’de gizli olarak biçimlendirilmiş metin ile Seçim Bölmesi’nde gizlenmiş resim ve metin kutuları, Word’ün göstermediği ve yazdırmadığı gibi UDF’ye de yazılmadı. Dilekçede yer almaları gerekiyorsa Word’de metni seçip Yazı Tipi ayarlarında “Gizli” seçeneğini kaldırın, nesneleri de Düzen › Seçim Bölmesi’nden görünür yapın.',
        'notes.coveredText': 'Bir şekil, metin kutusu ya da resim yazının ya da başka bir resmin üstünde (ya da hemen kenarında) duruyor; altında kalan UDF’de görünüyor. UDF’de bir şeyi yazının ya da resmin üstüne koymanın yolu olmadığı için üstteki şekil atlandı ya da satırın içine alındı, Word’de kapattığı yer ise açıkta kaldı. Orası gizli kalacaksa Word’de şekli kenara çekip altındaki yazıyı silin, resmi de o yeri karalanmış ya da kırpılmış olarak kaydedip yeniden ekleyin ve belgeyi yeniden dönüştürün: şekil yalnızca örter, altındaki Word dosyasında da durur.',
        'notes.clippedText': 'Bir metin kutusunun, yüksekliği tam olarak belirlenmiş bir tablo satırının ya da çerçevenin yazısı oraya sığmıyor, bir yazı girintisi ya da yeri yüzünden sayfanın dışında kalıyor veya bir yazı ya da resim, aralığı “Tam” olarak ayarlı satırından yüksek görünüyor: Word dışarıda kalan kısmı göstermez, ama UDF’de metin kutusu, çerçeve ve kesin yükseklik olmadığı için yazının tamamı ve resmin bütünü yazıldı. Word’de görünmeyen bir satır ya da resmin görünmeyen kısmı UDF’de görülebilir. Unutulmuş ya da gizli kalması gereken bir şey varsa Word’de silin veya resmi kırpın; hepsi görünecekse kutuyu, çerçeveyi, tablo satırını ya da satır aralığını büyütün ve belgeyi yeniden dönüştürün.',
        'notes.sameColorText': 'Bazı yazılar arkalarındaki renkle aynı renkte ya da saydam olduğu için görünmüyor: örneğin siyah zemine siyah ya da beyaz sayfaya beyaz yazılmış. UDF’de de görünmezler (Word’de koyu bir şeklin ya da resmin üstünde okunan beyaz yazı da böyle), ama dosyanın içindedirler; seçilip kopyalanabilirler. Gizli kalacaklarsa Word’de silin, okunmaları gerekiyorsa renklerini ya da saydamlıklarını değiştirin ve belgeyi yeniden dönüştürün.',
        'notes.doubtfulText': 'Dolgusu düz bir renk olmayan bir metin kutusundaki yazının arkasında ne olduğu anlaşılamadı: örneğin bir resim, renk geçişi ya da başka bir şekil. UDF’de bunlar yazının arkasına konamadığı için yazı, okunabilsin diye beyaz sayfaya yazıldı; açık renkli olanı siyah oldu. Word’de arkasındakiyle aynı renkte olduğu için görünmeyen bir yazı varsa UDF’de okunur. Gizli kalacak bir yazıysa Word’de silin ve belgeyi yeniden dönüştürün; Word’de zaten okunuyorsa bir şey yapmanız gerekmez.',
        'notes.tinyText': 'Bazı yazılar gözle görülemeyecek kadar küçük (en çok 1 punto). UDF’ye aynı boyutta yazıldılar, yani orada da okunamazlar, ama dosyanın içindedirler; seçilip kopyalanabilir, aranabilir ve büyütülebilirler. Gizli kalacaklarsa Word’de silin, okunmaları gerekiyorsa yazı boyutunu büyütün ve belgeyi yeniden dönüştürün.',
        'notes.nestedTables': 'Üç ya da daha fazla tablonun içine yerleştirilmiş bir tablo düzleştirildi: metni, içinde bulunduğu hücreye sırayla yazıldı. Düzen önemliyse Word’de bu tabloyu daha az iç içe olacak şekilde taşıyın ya da düz metne dönüştürün.',
        'notes.missingImage': 'Verisi belgede bulunmayan ya da hasarlı olan görseller atlandı. Bu görselleri Word’de silip Ekle › Resimler ile yeniden ekleyin.',
        'notes.unsupportedImage': 'Bazı görseller PNG ya da JPEG değil; UDF yalnızca bu iki biçimi tanımlar, bu yüzden UYAP’ta görünmeyebilirler. Görselleri PNG ya da JPEG olarak kaydedip Word’de yeniden ekleyin.',
        'notes.damagedImage': 'Bazı görseller belgede bozuk: verileri yarıda kesilmiş ya da boyutları belirtilmemiş. Bunlar yine de yazıldı, ancak UYAP’ta hiç görünmeyebilir, yarım görünebilir ya da Word’dekinden farklı boyutta olabilirler. Bu görselleri Word’de silip özgün dosyalarından yeniden ekleyin, kaydedip dosyayı yeniden seçin.',
        'notes.croppedImages': 'Word’de kırpılmış bazı görseller kırpılmadan eklendi: UDF’te görselin tamamı, kırpıp gizlediğiniz kısımlar da var. Word’de görseli seçip Resim Biçimi › Resimleri Sıkıştır’da “Resimlerin kırpılmış alanlarını sil” seçeneğini işaretleyin, kaydedip dosyayı yeniden seçin.',
        'notes.rotatedImages': 'Word’de döndürülmüş ya da yansıtılmış bazı görseller özgün yönleriyle eklendi: UDF’te yan, ters ya da ayna görüntüsü olarak görünebilirler. Görsel dosyasını bir resim düzenleyicide döndürüp Word’e yeniden ekleyin ya da Word’de görseli düzeltin (Resim Biçimi › Döndür › Diğer Döndürme Seçenekleri’nde Döndürme 0°), kaydedip dosyayı yeniden seçin.',
        'notes.pictureEffects': 'Word’de rengi, saydamlığı, kenarlığı, gölgesi ya da şekli değiştirilmiş bazı görseller bu değişiklikler olmadan, özgün renkleriyle eklendi: UDF’te soluk ya da gri değil tam renkli, saydam yerleri dolu, çerçevesiz ve dikdörtgen görünebilirler. Önemliyse değişikliği bir resim düzenleyicide görsel dosyasının kendisine uygulayıp Word’e yeniden ekleyin ya da Word’de kaldırın (Resim Biçimi › Resmi Sıfırla), böylece belge dosyalanacak hâliyle aynı olsun; kaydedip dosyayı yeniden seçin.',
        'notes.unconvertedDrawing': 'Bazı grafikler, SmartArt diyagramları, şekiller ya da gömülü nesneler dönüştürülemediği için atlandı; SmartArt diyagramlarının okunabilen yazıları, bulundukları paragraftan sonra düz metin olarak yazıldı. Gerekiyorsa Word’de her birini kopyalayıp Özel Yapıştır › Resim (PNG) ile resim olarak yapıştırın ve belgeyi yeniden dönüştürün.',
        'notes.groupedDrawings': 'Gruplanmış çizimler ve çizim tuvalleri ayrıldı: içlerindeki resimler kendi boyutlarında, art arda satır içine yazıldı, çünkü UDF’de resimler yan yana ya da üst üste yerleştirilemiyor; gruptaki çizgiler ve şekiller (örneğin bir logonun yanındaki çizgi ya da bir imzanın üstündeki kaşe çerçevesi) ve resimlerin birbirine göre yerleşimi korunamadı. Gerekiyorsa Word’de grubu çözün (Grupla › Grubu Çöz) ve resimleri “Metinle Aynı Hizada” yapın ya da grubu kopyalayıp Özel Yapıştır › Resim (PNG) ile tek bir resim olarak yapıştırın ve belgeyi yeniden dönüştürün.',
        'notes.shrunkImages': 'Yazı alanına ya da tablo hücresine sığmayan bazı görseller, oranları korunarak küçültüldü: UDF sayfası Word’deki sayfadan dar olabilir (örneğin yatay bir ek dikey sayfaya yazılır) ve görsel sayfa kenarına kadar uzanamaz, bu yüzden kendi boyutuyla yazılsa sağı ya da altı görünmezdi. Görseldeki küçük yazıların okunup okunmadığını UYAP editöründe kontrol edin; okunmuyorsa o sayfayı ayrı bir belge olarak dönüştürün.',
        'notes.notesMoved': 'Dipnotlar sayfalarının altında değil: metinleri biçimlendirmeleri ve paragraflarıyla, bir sonraki sayfa sonundan önceye ya da belgenin sonuna yazıldı. Dönüştürülen dosyada dipnot numaralarını ve yerlerini kontrol edin.',
        'notes.endnotesMoved': 'Belge son notları her bölümün sonuna koyuyor ya da numaralarını yeniden başlatıyor, ancak hepsi belgenin sonuna taşındı ve baştan numaralandı. Dönüştürülen dosyada son not numaralarını ve yerlerini kontrol edin ya da Word’de son notları sürekli numarayla belgenin sonuna alın.',
        'notes.noteNumbering': 'Belge dipnotları ya da son notları dönüştürücünün yazamadığı bir numara biçimiyle (örneğin daire içinde rakamlar) numaralandırıyor; bu yüzden numaraları düz rakamlarla (1, 2, 3) yazıldı. Örneklerde Word’deki biçimin adı gösterilir. Dönüştürülen dosyada not numaralarını ve metindeki atıfları kontrol edin ya da Word’ün Dipnot ve Son Not ayarlarında 1, 2, 3; a, b, c; i, ii, iii ya da *, †, ‡ biçimini seçin.',
        'notes.noteRestarts': 'Belgede dipnot numaraları her sayfada ya da bir bölümde yeniden başlayabiliyor; dönüştürücü Word’ün sayfalarını bilmediği için numaralar kesintisiz sürdürüldü. Bu yüzden Word’dekinden farklı olabilirler. Dönüştürülen dosyada dipnot numaralarını ve metindeki atıfları kontrol edin ya da Word’de dipnotları sürekli numaralandırın.',
        'notes.noteTables': 'Dipnot ya da son notlardaki tablolar tablo olarak yazılmadı: UDF’de notlar sıradan paragraflar olduğu için tablonun her hücresi, notun içinde ayrı bir paragraf olarak sırayla yazıldı. Düzen önemliyse Word’de tabloyu notun dışına, belge metnine taşıyın ya da hücrelerdeki bilgiyi düz metin olarak yazın.',
        'notes.lineSpacing': 'Bazı paragraflarda satır aralığı “Tam” ya da “En az” olarak punto ile ayarlı. UDF’de satır aralığı yalnızca tek satırın katı olarak verilebildiği için bu paragraflara yazı boyutuna göre en yakın kat yazıldı; satırlar Word’dekine yakın, ama tam aynı değil. Tek satırdan daha sıkı satırlar tek aralıklı yazıldı. Sayfa sonlarını UYAP editöründe kontrol edin.',
        'notes.tabStops': 'Bazı sekme durakları atlandı ya da sadeleşti: çubuk sekmeleri yazılmadı; UDF’de alt çizgi ve kalın çizgi öncü karakterleri olmadığı için bunlar tire öncü karakteriyle yazıldı, yani “Ad Soyad: ____” gibi doldurma çizgileri kesik çizgili görünür. Bu satırları UYAP editöründe kontrol edin.',
        'notes.positionalTabs': 'Bazı paragraflarda Word’ün hizalama sekmesi (Üst Bilgi ve Alt Bilgi › Hizalama Sekmesi Ekle) var ve bu paragraflarda olduğu gibi yazılamadı: tabloda ya da metin kutusunda oldukları, düz sekmelerle birlikte kullanıldıkları ya da sıraları Word’deki konumlarıyla uyuşmadığı için sekmeden sonraki metin Word’deki yerine (ortaya ya da sağ kenar boşluğuna) hizalanmayabilir. UYAP editöründe kontrol edin ya da Word’de hizalama sekmesi yerine bir sekme durağı kullanın.',
        'notes.marginIndents': 'Bazı paragraflar Word’de sayfa kenar boşluğuna taşıyor (sol ya da sağ girintisi eksi değerde); UDF’de kenar boşluğundan başlayıp kenar boşluğunda bitecek şekilde yazıldılar, bu yüzden satırları farklı yerden bölünebilir. Önemliyse Word’ün Paragraf ayarlarında girintiyi 0 ya da daha büyük yapın veya Düzen › Kenar Boşlukları’ndan kenar boşluklarını daraltıp metin alanını genişletin.',
        'notes.rightToLeft': 'Bazı paragraflar Word’de sağdan sola yazılmış (Arapça, Farsça ya da İbranice metin gibi). UDF’de paragraf yönü olmadığı için bu paragraflar aynı tarafa hizalanarak ve girintileri aynı tarafta kalacak biçimde yazıldı; ilk satır girintisi yazılmadı, sekmelerin ve soldan sağa yazılan sözcük ya da sayıların sırası farklı görünebilir. Bu paragrafları UYAP editöründe kontrol edin.',
        'notes.symbols': 'Sembol yazı tiplerinden eklenen bazı semboller (onay kutuları, işaretler, madde imleri gibi) Unicode karşılıklarıyla yazıldı; örneklerde okun ardından gösterilir. UYAP editörünün yazı tipleri bunları farklı çizebilir, dönüştürülen dosyada kontrol edin. Örneklerde oku olmayan sembollerin karşılığı yok, bu yüzden atlandı: gerekiyorsa Word’de düz metinle değiştirin.',
        'notes.tableBorders': 'Bazı tablo hücrelerinin kenarlıkları sadeleşti: UDF her hücreye tek bir çizgi stili, kalınlığı ve rengi verir. Kenarları farklı çizgilerle çizilmiş hücrelerin tüm kenarları en kalın çizgiyle yazıldı; düz, noktalı, kesik ve çift çizgi dışındaki stiller (üçlü, dalgalı, kabartma gibi) düz çizgi olarak yazıldı; hücreyi köşeden köşeye geçen çapraz çizgiler ise yazılmadı. Bu hücrelerin kenarlıklarını UYAP editöründe kontrol edin ya da Word’ün Kenarlıklar ayarlarında hücrenin tüm kenarlarına aynı düz, noktalı, kesik ya da çift çizgiyi verin.',
        'notes.tablePlacement': 'Bazı tablolar sol kenar boşluğunda, metnin akışı içinde yazıldı: UDF’de tablonun hizalaması, girintisi ya da konumu tanımlı değil, bu yüzden ortalanmış, sağa yaslanmış, girintili ya da metnin kaydırıldığı (kayan) tablolar sola yaslı ve metin içinde, sağdan sola düzenlenmiş tabloların sütunları da soldan sağa yazıldı. Tablonun yeri önemliyse Word’de tabloyu sola hizalayıp kaydırmasını kaldırın (Tablo Özellikleri → Tablo → Hizalama: Sol, Metni kaydırma: Hiçbiri) ya da tabloyu UYAP editöründe kontrol edin.',
        'notes.tableWidth': 'Bazı tablolar Word’de metin genişliğinden (iç içe tablolarda, içinde bulunduğu hücreden) dardı. Sütun genişlikleri Word’deki gibi yazıldı, ancak UYAP editörünün tabloyu dar mı göstereceği yoksa sayfa genişliğine mi yayacağı doğrulanmadı. Tablonun genişliğini UYAP editöründe kontrol edin.',
        'notes.tableStyleConditional': 'Bazı tablolarda tablo stilinin başlık satırına, ilk ya da son sütuna ve bantlı satırlara verdiği hücre düzeni (örneğin hücre kenar boşlukları) ya da tablo özellikleri korunmadı; bu hücrelerin yazı biçimi, paragraf düzeni, gölgelendirmesi, kenarlıkları ve dikey hizalaması uygulandı. Önemliyse Word’de Tablo Kılavuzu gibi düz bir stil seçin ya da tabloyu UYAP editöründe kontrol edin.',
        'notes.rowHeights': 'Bazı tablo satırlarının yüksekliği yaklaşık olarak korundu: Word’de bu satırlara tam ya da en az bir yükseklik verilmişti (Tablo Özellikleri → Satır → Yükseklik belirt). UDF’de satır yüksekliğinin nasıl uygulandığı kesin olmadığı için imza, kaşe ya da harç için bırakılan boşluk, satırdaki bir hücrenin metninin altına ya da üstüne paragraf boşluğu olarak yazıldı; metnin doldurduğu satırlar metin kadar yüksek. İmza veya kaşe için ayrılan satırları UYAP editöründe kontrol edin.',
        'notes.rowPageBreaks': 'Bazı tablo satırları yeni sayfadan başlatılmadı: Word’de bu satırdaki bir paragrafın önüne sayfa sonu konması istenmişti (Paragraf → Satır ve Sayfa Sonu), ancak UDF’de sayfa sonu tablonun ortasına konamaz, bu yüzden satır tablonun akışında yazıldı. Önemliyse Word’de tabloyu bu satırdan bölün (Düzen → Tabloyu Böl) ve belgeyi yeniden dönüştürün.',
        'notes.cellLayout': 'Bazı tabloların hücre düzeni yazılmadı: Word’de hücre kenar boşlukları (iç boşluk) varsayılandan farklıydı, hücreler arasında boşluk bırakılmıştı ya da hücrede “Metni kaydırma” veya “Metni sığdır” açıktı (Tablo Özellikleri → Hücre → Seçenekler, Tablo → Seçenekler) ya da birkaç satır boyunca birleştirilmiş bir hücrenin metni ortaya veya alta hizalanmıştı, ancak UDF’de hücre iç boşluğu, hücre aralığı, bu seçenekler ve satırları kapsayan hücre yok. Bu yüzden hücreler varsayılan düzenle, birleştirilmiş hücrenin metni de ilk satırında yazıldı; metin hücrede farklı yerden bölünebilir. Tabloyu UYAP editöründe kontrol edin ya da Word’de bu ayarları varsayılana döndürüp belgeyi yeniden dönüştürün.',
        'notes.tableShading': 'Bazı tabloların ya da tablo satırlarının gölgelendirmesi yazılmadı: Word’de bu gölgelendirme hücrelere değil, hücreler arasındaki boşluğa (tablo ya da satır gölgelendirmesi) uygulanmıştı; UDF’de ise hücre aralığı ve tablo gölgelendirmesi yok, yalnızca hücrelerin kendi dolgu rengi var. Gölgelendirme önemliyse Word’de hücreleri seçip gölgelendirmeyi hücrelere uygulayın ve belgeyi yeniden dönüştürün.',
        'notes.verticalText': 'Bazı tablo hücrelerindeki dikey metin yatay yazıldı: UDF’de metin yönü yok, bu yüzden Word’de Metin Yönü ile aşağıdan yukarıya ya da yukarıdan aşağıya döndürülmüş hücre metni düz yazıldı ve hücre daha yüksek ya da daha geniş görünebilir. Önemliyse Word’de metin yönünü yataya çevirin veya tabloyu UYAP editöründe kontrol edin.',
        'notes.equations': 'Denklemler düz, tek satırlık metin olarak yazıldı (kesirler a/b, üsler a^b biçiminde). Bunları UYAP editöründe kontrol edin ya da Word’de düz metin veya resimle değiştirin.',
        'notes.embeddedContent': 'Bu dosyaya başka bir programın gömdüğü içerik (HTML, RTF ya da Word parçaları) dönüştürülmedi. Dosyayı Word’de açıp yeniden kaydedin ve kaydettiğiniz dosyayı dönüştürün: Word gömülü içeriği normal metne çevirir.',
        'notes.trackedChanges': 'Belgede kabul edilmemiş izlenen değişiklikler var (eklenen, silinen ya da taşınan metin, satırlar, biçim değişiklikleri). Belge, tüm değişiklikler kabul edilmiş gibi dönüştürüldü: eklenen metin yazıldı, silinen metin, paragraflar, satırlar ve hücreler atlandı. İzlenen hücre birleştirmeleri varsa uygulanmadı. Emin olmak için değişiklikleri Word’de kabul edin ya da reddedin (Gözden Geçir › Kabul Et) ve belgeyi yeniden dönüştürün.',
        'notes.sectionLayout': 'Bölümlerin sayfa düzeninin bir kısmı korunamadı: UDF’de tüm belge için tek bir sayfa yapısı var. Bu, belgenin en uzun bölümünden alındı; öteki bölümlerin farklı sayfa yönü (yatay ya da dikey), kâğıt boyutu ya da kenar boşlukları korunmadı; birden çok sütun tek sütun olarak yazıldı; tek ya da çift numaralı sayfada başlayan bölüm sonları düz sayfa sonu olarak yazıldı. Bu sayfaları, özellikle yatay sayfadaki geniş tabloları, UYAP editöründe kontrol edin ya da ayrı bir belge olarak dönüştürün.',
        'notes.paperSize': 'Belgenin kâğıt boyutu A4 değil: UDF’de yalnızca A4 kâğıt boyutu var, bu yüzden metin belgenin kendi kenar boşluklarıyla A4 sayfaya yerleştirildi ve satırlar ile sayfalar Word’dekinden farklı yerlerden bölünebilir. Word’de Düzen › Boyut’tan A4’ü seçip belgeyi yeniden dönüştürün ya da UYAP editöründe sayfa sonlarını ve imza bloğunu kontrol edin.',
        'notes.pageDecorations': 'Sayfa kenarlıkları, satır numaraları ya da sayfa rengi yazılmadı: UDF’de sayfanın çevresine çizilen kenarlık, kenar boşluğundaki satır numarası ya da sayfa rengi yok, bu yüzden belge bunlar olmadan dönüştürüldü. Word, sayfa rengini ve Sayfa Rengi’nden konan arka plan resmini ekranda gösterir, varsayılan olarak yazdırmaz. Satırlara numarayla atıf yapılıyorsa ya da kenarlık önemliyse Word’de Sayfa Kenarlıkları ve Satır Numaraları ayarlarını kaldırıp gerekirse numarayı metne yazın veya belgeyi UYAP editöründe kontrol edin.',
        'notes.pageLayout': 'Sayfa düzeninin bir kısmı yazılmadı: Word’de metin sayfada dikey olarak ortalanmış, alta ya da iki yana yaslanmıştı (Düzen › Sayfa Yapısı › Düzen › Dikey hizalama), kenar boşlukları karşılıklıydı (Yansıtılmış kenar boşlukları), metin sayfada dikey yazılmıştı (Metin Yönü) ya da satırlar sayfa kılavuzuna göre açılmıştı (Sayfa Yapısı › Belge Kılavuzu). UDF’de bunların hiçbiri yok, bu yüzden metin sayfanın üstünden başlar, yatay ve kendi satır aralığıyla yazılır ve her sayfanın sol ve sağ kenar boşluğu aynıdır. Kapak sayfasını, kenar boşluklarını ve sayfa sonlarını UYAP editöründe kontrol edin ya da Word’de bu ayarları kaldırıp belgeyi yeniden dönüştürün.',
        'notes.subscript': 'Alt simge korunamadı: UDF’de alt simge tanımlı değil, bu yüzden alt simge olarak biçimlendirilmiş metin (H₂O’daki 2 gibi) normal satır üzerinde yazıldı. Bu metni UYAP editöründe kontrol edin ya da Word’de alt simge kullanmadan yeniden yazın (örneğin “H2O”).',
        'notes.doubleStrikethrough': 'Çift üstü çizili metin tek çizgiyle yazıldı: UDF’de çift üstü çizili biçim tanımlı değil, bu yüzden Word’de çift çizgiyle üstü çizilmiş metin tek çizgiyle üstü çizili olarak yazıldı. Bu metni UYAP editöründe kontrol edin.',
        'notes.underlineStyles': 'Bazı altı çizili metinler düz tek çizgiyle yazıldı: UDF’de yalnızca tek çizgili altı çizili biçim var, bu yüzden çift, kalın, noktalı, kesik ya da dalgalı çizgiyle altı çizilmiş metin tek çizgiyle yazıldı; yalnızca sözcüklerin altı çizilmiş metinde sözcükler arasındaki boşlukların da altı çizildi. Word’de tek çizgili altı çizili biçim kullanın ya da bu metni UYAP editöründe kontrol edin.',
        'notes.listMarkers': 'Bazı liste işaretleri Word’deki gibi yazılamadı, en yakın işaretle yazıldı: resimli madde işaretleri, karşılığı bulunamayan simgeler, dönüştürücünün tanımadığı numara biçimleri ve düzeyi Word dosyasında tanımlanmamış listeler. Listenin numaralarını ya da madde işaretlerini UYAP editöründe kontrol edin.',
        'notes.listNumbersAsText': 'Bazı listelerin numaraları ya da madde işaretleri düz metin olarak yazıldı: “1.2.”, “MADDE 1 -”, “(a)” gibi numaralar, 1’den başlamayan ya da kendine özgü sırayla ilerleyen numaralar ve tire, onay işareti gibi madde işaretleri UDF’nin otomatik listelerinde yok. Hepsi Word’de göründüğü gibi korundu, ancak artık kendiliğinden güncellenmez: UYAP editöründe madde ekler ya da silerseniz sonraki numaraları elle düzeltin.',
        'notes.listMarkerFormatting': 'Bazı otomatik liste numaralarının ya da madde işaretlerinin kendine özgü biçimi (kalın, italik, altı çizili, renkli ya da farklı punto gibi) UDF’ye aktarılamadı: UDF’de liste işaretinin biçimini belirten bir özellik yok. Numaraların kendisi değişmedi; nasıl göründüklerini UYAP editöründe kontrol edin.',
        'notes.paragraphBorders': 'Bazı paragrafların kenarlıkları yazılmadı: UDF yalnızca tablo hücrelerine kenarlık verebilir, bu yüzden liste maddelerinin, tablo hücresi, metin kutusu, üst bilgi ya da dipnot içindeki paragrafların ve bir tabloya bitişik ya da tabloya sığmayan paragrafların çizgileri dönüştürülmedi. Kenarlık önemliyse Word’de paragrafı tek hücreli bir tabloya taşıyın (tablo kenarlıklarıyla birlikte dönüştürülür) ya da paragrafı UYAP editöründe kontrol edin.',
        'notes.paragraphShading': 'Bazı paragrafların gölgelendirmesi yazılmadı: UDF’de paragrafa arka plan rengi verilemiyor, bu yüzden gölgeli liste maddeleri, tablo hücresi, metin kutusu, üst bilgi ya da dipnot içindeki gölgeli paragraflar ve bir tabloya bitişik ya da tabloya sığmayanlar arka plansız yazıldı; koyu gölge üzerindeki açık renkli yazı okunabilsin diye gölgenin rengi yalnızca harflerin arkasına verildi. Renk önemliyse Word’de paragrafı tek hücreli bir tabloya taşıyıp hücreye gölgelendirme verin (hücre gölgelendirmesi dönüştürülür) ya da paragrafı UYAP editöründe kontrol edin.',
        'notes.paragraphBoxes': 'Kenarlıklı ya da gölgeli bazı paragraflar tablo olarak yazıldı: UDF’de kenarlık ve arka plan rengi yalnızca tablo hücrelerine verilebiliyor. Metin aynı kaldı, ama artık bir tablonun hücrelerinde. UYAP editöründe çerçeveye ve çevresindeki boşluğa bakın.',
        'notes.textFrames': 'Çerçeve içindeki paragraflar yerinde yazılmadı: UDF’de paragraf sayfada belirli bir yere konamıyor, bu yüzden Word’de sağ üst köşedeki bir kaşe ya da referans kutusu gibi çerçeveye alınmış paragraflar sol kenar boşluğundan, metindeki sıralarıyla ve tam genişlikte yazıldı. Yerleşim önemliyse Word’de çerçeveyi kaldırıp içeriği bir tablo hücresine ya da sıradan bir paragrafa taşıyın veya UYAP editöründe kontrol edin.',
        'notes.textBoxes': 'Metin kutuları yerinde yazılmadı: UDF’de metin sayfada belirli bir yere konamıyor, bu yüzden Word’de mahkeme başlığının sağ üstündeki bir “TEDBİR TALEPLİDİR” kaşesi ya da taraflar bölümünün yanındaki bir referans kutusu gibi metin kutularının metni, sabitlendikleri paragraftan sonra, sıradan paragraflar olarak sol kenar boşluğundan ve tam genişlikte yazıldı. Yerleşim önemliyse Word’de metni görünmesi gereken yerde bir tablo hücresine ya da sıradan bir paragrafa taşıyın veya UYAP editöründe kontrol edin.',
        'notes.floatingImages': 'Metnin etrafında kaydırılan ya da metnin arkasına veya önüne konan resimler sabitlendikleri yerde, satırın içinde yazıldı: UDF’de resim sayfada belirli bir yere konamıyor, metin resmin etrafından akıtılamıyor ve resim metnin arkasına alınamıyor, bu yüzden Word’de sayfanın sağ üstüne yerleştirilmiş bir logo ya da imza satırının arkasındaki bir kaşe, sabitlendiği yerde satır içine, metni iterek yazıldı. Nasıl görüneceğini görmek için Word’de resmin Metni Kaydır ayarını “Metinle Aynı Hizada” yapın ya da yerleşimi UYAP editöründe kontrol edin.',
        'notes.dropCaps': 'Büyük ilk harfler (Word’ün “Büyük Harf” özelliği) normal boyutta yazıldı: UDF’de büyük ilk harf yok, bu yüzden harf, başladığı paragrafın başına o paragrafın yazı boyutuyla eklendi; ilk sözcük bütün kalır. Büyük harf görünümü önemliyse UYAP editöründe kontrol edin.',
        'notes.joinedParagraphs': 'Word’ün tek paragraf olarak gösterdiği paragraflar tek paragraf olarak yazıldı: bir paragraf işareti gizli olduğunda (örneğin Word’ün “Stil Ayırıcı” özelliğiyle, Ctrl+Alt+Enter) Word o paragrafı ve sonrakini tek satırda gösterir; “1. OLAYLAR:” gibi bir başlık ile ardından gelen metin bu yüzden aynı paragrafa yazıldı. Paragrafın hizalaması, girintisi ve numarası ilk paragraftan alındı. Bu satırları UYAP editöründe kontrol edin.',
        'notes.characterSpacing': 'Karakter aralığı, konumu, ölçeği ve metni sığdırma yazılmadı: UDF’de harf aralığı, yükseltilmiş ya da alçaltılmış metin, yatay ölçek ve belirli bir genişliğe sığdırılmış metin (Metni Sığdır) yok, bu yüzden “D A V A C I” gibi harf aralığı açılmış başlıklar ve konumu, ölçeği ya da genişliği değiştirilmiş metinler normal yazıldı. Görünüm önemliyse Word’de Yazı Tipi > Gelişmiş’ten aralığı, konumu ve ölçeği, Giriş › Paragraf › Asya Düzeni’nden Metni Sığdır’ı kaldırıp gerekirse harflerin arasına boşluk koyun veya metni UYAP editöründe kontrol edin.',
        'notes.characterBorders': 'Metin kenarlıkları yazılmadı: UDF’de seçili metnin çevresine kenarlık yok, bu yüzden Word’de Kenarlıklar ve Gölgelendirme ile kutu içine alınmış sözcükler (örneğin bir dosya numarası) kenarlıksız yazıldı. Kenarlık önemliyse Word’de metni tek hücreli bir tabloya taşıyın (tablo kenarlıklarıyla birlikte dönüştürülür) ya da UYAP editöründe kontrol edin.',
        'notes.textEffects': 'Metin efektleri ve vurgu işaretleri yazılmadı: UDF’de kabartma, oyma, anahat ve gölge efekti ya da harflerin üstüne veya altına konan vurgu işareti yok, bu yüzden bu metin düz yazıldı. Vurgu önemliyse Word’de metni kalın, italik ya da altı çizili yapın (bunlar korunur) veya UYAP editöründe kontrol edin.',
        'notes.hyperlinks': 'Bazı bağlantıların adresi yazılmadı: UDF’de bağlantı tanımlı değil, bu yüzden yalnızca bağlantının metni yazıldı, gösterdiği web ya da e-posta adresi atlandı. Örneklerde adres okun ardından gösterilir. Okuyucunun adrese ihtiyacı varsa adresi Word’de metnin içine yazın (örneğin bağlantıdan sonra parantez içinde) ve belgeyi yeniden dönüştürün.',
        'notes.formFields': 'Form alanları o anki değerleriyle yazıldı ve artık doldurulamıyor: Word’ün eski tip onay kutuları (☒ işaretli, ☐ boş), açılır listeleri (seçili seçenek) ve metin alanları (girilen metin) UDF’ye düz metin olarak yazıldı; örneklerde yazılan değer okun ardından gösterilir. Bir yanıtı değiştirmek için Word’de değiştirip belgeyi yeniden dönüştürün. UYAP editörünün yazı tipleri ☒ ve ☐ işaretlerini farklı çizebilir, dönüştürülen dosyada kontrol edin.',
        'notes.placeholderText': 'Doldurulmamış içerik denetimlerinin ve şablonlardaki üzerine yazılacak istem alanlarının (MACROBUTTON) yer tutucu metni olduğu gibi yazıldı: Word’ün “Metin girmek için buraya tıklayın.” ya da “[Davacının adı]” gibi gösterdiği bu metin UDF’de sıradan metin olarak görünür ve ayırt edilemez. Örneklerde yazılan yer tutucu metni gösterilir. Word’de alanı doldurun (ya da içerik denetimini veya istem alanını silin) ve belgeyi yeniden dönüştürün.',
        'notes.mergeFields': 'Belge bir adres mektup birleştirmenin (Word’ün Postalar sekmesi) ana belgesi: birleştirme alanları Word’ün son gösterdiği haliyle, ya «AdSoyad» gibi « » içinde alan adı olarak ya da önizlenen tek bir kaydın bilgisiyle, düz metin olarak yazıldı. UDF’de bunlar sıradan metin gibi görünür; dilekçede taraf adı ya da tutar yerine alan adı kalabilir, ya da belgenin bir şablon olduğu anlaşılmaz. Örneklerde alan ve okun ardından yazılan değer gösterilir. Birleştirmeyi Word’de tek tek belgeleri düzenleme seçeneğiyle tamamlayın, vereceğiniz dilekçeyi kendi .docx dosyası olarak kaydedin ve o dosyayı dönüştürün.',
        'notes.fieldNumbering': 'Alanlarla numaralanan paragrafların numaraları yazılmadı: Word, LISTNUM ve AUTONUM gibi alanların numarasını sayfayı çizerken hesaplar ve dosyaya kaydetmez, bu yüzden bu numaralar UDF’de eksik kalır. Örneklerde numarası eksik paragrafın başı gösterilir. Numaraları korumak için Word’de alanı seçip Ctrl+Shift+F9 ile düz metne çevirin ya da Word’ün liste numaralandırmasını kullanın ve belgeyi yeniden dönüştürün.',
        'notes.emptyFields': 'Bazı alanların sonucu dosyada yok: Word, hiç güncellenmemiş ya da kendisinin çizdiği alanların (DISPLAYBARCODE karekodu gibi) yalnızca kodunu kaydeder, bu yüzden yerlerine bir şey yazılamadı. Örneklerde alan kodları gösterilir. Bu yerlerde metin eksik kalmadığını Word’de kontrol edin: alanı F9 ile güncelleyin ya da metnini yazın, sonra yeniden dönüştürün.',
        'notes.boundControls': 'Bazı içerik denetimleri belgede saklanan verilere bağlı ve bu veriler denetimin gösterdiği metinden farklıydı. Word’ün belgeyi açarken yaptığı gibi saklanan veri yazıldı; verisi boş olan ya da biçimine uymayan denetimin metni olduğu gibi kaldı. Örneklerde eski metin, okun ardından da saklanan değer gösterilir. Buralardaki adları, tarihleri ve dosya numaralarını kontrol edin.',
        'notes.underlinedTabs': 'Altı çizili, üstü çizili ya da vurgulu sekmelerle yapılan doldurma ve imza çizgileri, aynı biçimdeki boşluklarla ve ardından sekmeyle yazıldı: UDF’de sekmenin altı çizilemiyor ya da rengi verilemiyor. Çizgi Word’dekinden biraz kısa ya da uzun olabilir. Boşlukların yanındaki metni kaydırabileceği yerlerde sekme çizgisiz bırakıldı. Bu çizgileri UYAP editöründe kontrol edin.',
        'notes.fieldResults': 'Word’ün kendisi güncellediği alanlar son gösterdikleri değerle, düz metin olarak yazıldı: sayfa numaraları (PAGE, NUMPAGES), sayfa ve madde göndermeleri (PAGEREF, REF), sıra numaraları (SEQ), içindekiler tabloları (TOC) ve tarihler (DATE) UYAP editöründe güncellenmez. UYAP editörü sayfaları kendisi böldüğü için sayfa numaraları ve göndermeler yanlış kalabilir; bir tarih alanı da dilekçenin verildiği günü değil, belgenin Word’de son açıldığı günü gösterir. Örneklerde yazılan değer okun ardından gösterilir. Sayfa numaralarını, göndermeleri ve tarihleri UYAP editöründe kontrol edin ya da Word’de alanı seçip Ctrl+Shift+F9 ile düz metne çevirip doğru değeri yazın.',
        'notes.phoneticGuides': 'Fonetik kılavuz metni yazılmadı: UDF’de karakterlerin üstüne küçük okunuş metni koyulamıyor, bu yüzden Word’ün Fonetik Kılavuz özelliğiyle eklenen metnin yalnızca kendisi yazıldı, üstündeki okunuş metni atlandı. Örneklerde atlanan okunuş okun ardından gösterilir. Okunuş önemliyse Word’de metnin ardına parantez içinde yazın ve belgeyi yeniden dönüştürün.',
        'notes.unrecognizedContent': 'Word içeriğinin bir kısmı tanınmadı ve yazılmadı: dönüştürücünün bilmediği öğeler, örneğin eski tip tarih ve sayfa numarası blokları, ana belgeye bağlı alt belgeler ya da kalemle çizilmiş el yazısı veya imza (mürekkep), UDF’ye yazılmadı. Örneklerde atlanan öğenin Word’ün kaydettiği adı gösterilir. Bu yerleri Word’de kontrol edin; içerik önemliyse metin olarak yazın (bir tarihi ya da sayfa numarasını elle) veya resim olarak ekleyin (bir imzayı) ve belgeyi yeniden dönüştürün.',
        'notes.pdfXfaForm': 'Bu PDF, içeriğini yalnızca Adobe Reader’ın gösterebildiği bir form (XFA). Formun soruları ve doldurulmuş bilgileri okunamadı; UDF’de onların yerine PDF’in “Lütfen bekleyin” türünden uyarı sayfası olabilir. Formu Adobe Reader’da açıp yeni bir PDF olarak yazdırın ve onu dönüştürün.',
        'notes.pdfLostPages': 'Bazı sayfalar hasarlı ya da tarayıcının çizemeyeceği kadar büyük olduğu için okunamadı ve UDF’de yok. Bu sayfaları özgün PDF’de açıp eksik içeriği UYAP editöründe ekleyin.',
        'notes.pdfUncountedPages': 'PDF dosyasında, dosyanın bildirdiği sayfa sayısını aşan sayfalar da var. PDF görüntüleyicilerin çoğu bu sayfaları göstermez; UDF’ye de yazılmadılar. Belgenin eksik olabileceğini düşünüyorsanız PDF’yi hazırlayandan yeni bir kopya isteyin.',
        'notes.pdfDamagedPages': 'Bazı sayfaların bir bölümü dosyada hasarlı ya da eksik olduğu için okunamadı; bu sayfalarda UDF’ye geçmeyen ya da yanlış geçen içerik olabilir. Bu sayfaları özgün PDF ile karşılaştırıp eksikleri UYAP editöründe tamamlayın.',
        'notes.pdfMissingText': 'Bazı yazılar UDF’de yok: PDF’teki yazı tipleri açılamadığı için bu yazılar ne metin ne de görsel olarak yazılabildi. Bu sayfaları özgün PDF’de açıp eksik yazıları UYAP editöründe ekleyin.',
        'notes.pdfLostPictures': 'PDF’deki bazı görseller hasarlı, dosyada eksik ya da tarayıcının çizemeyeceği kadar büyük olduğu için okunamadı ve UDF’de yok. Bu sayfaları özgün PDF ile karşılaştırıp görselleri UYAP editöründe ekleyin.',
        'notes.pdfFormFields': 'Bazı form alanlarının değeri PDF sayfasında görünmüyor, yalnızca dosyanın içinde kayıtlı. Bu değerler belgeye yazılmadı, aşağıda gösterilir. Gerekli olanları UYAP editöründe yerine yazın.',
        'notes.pdfCoveredText': 'Bu sayfalarda üzeri bir kutu, şerit ya da görselle kapatılmış, bulunduğu zeminle aynı renkte veya neredeyse tümüyle saydam olan yazılar var. Sayfada görünmedikleri için UDF’ye yazılmadılar; koyu şeritlerin yeri █ ile gösterildi. Kapatılan yazılar PDF’in içinde hâlâ duruyor ve kopyalanabilir: gizli kalmaları gerekiyorsa PDF’in kendisini paylaşmayın.',
        'notes.pdfWhiteText': 'Bu sayfalarda beyaz kâğıda beyaz yazılmış, bu yüzden görünmeyen yazılar var. UDF’ye de beyaz olarak yazıldılar: orada da görünmezler, ama dosyanın içindedirler; seçilip kopyalanabilirler. Gizli kalacaklarsa UDF’den silin, okunmaları gerekiyorsa renklerini değiştirin.',
        'notes.pdfCutText': 'Bazı satırların bir bölümü, hücrenin ya da çerçevenin kenarında kesildiği için sayfada görünmüyor. Yalnızca görünen bölüm UDF’ye yazıldı. Yazının tamamı gerekiyorsa belgeyi hazırlayandan isteyin.',
        'notes.pdfFadedText': 'Bazı yazılar PDF’de saydam bir maskenin ya da bir desenin altında, bir bölümü başka bir şekille kapatılmış veya kendileri neredeyse saydam: sayfada soluk görünüyor veya hiç görünmüyor olabilirler. Bu yazılar UDF’ye olağan metin olarak yazıldı. Özgün PDF ile karşılaştırın, görünmemesi gerekenleri silin.',
        'notes.pdfScannedPages': 'Taranmış ya da tamamı çizimden oluşan sayfalar görsel olarak yazıldı: dönüştürücü resimdeki yazıyı metne çevirmez, bu yüzden bu sayfaların yazısı UDF’de düzenlenemez ve aranamaz. Metin gerekiyorsa belgenin Word dosyasını dönüştürün ya da metni UYAP editöründe yazın.',
        'notes.pdfUnreadableText': 'Bazı sayfalar görsel olarak yazıldı: PDF bu sayfalardaki harflerin hangi harf olduğunu belirtmediği, harfleri şekil olarak çizdiği ya da yazılar eğik durduğu için metin olarak okunamadı. Metin gerekiyorsa belgenin Word dosyasını dönüştürün.',
        'notes.pdfUnreadableLines': 'Bazı satırlar görsel olarak yazıldı: PDF bu satırlardaki harflerin hangi harf olduğunu belirtmediği için yanlış harf yazmak yerine satırın kendisi resim olarak kondu. Metin gerekiyorsa bu satırları UYAP editöründe yazın.',
        'notes.pdfCrossedText': 'Bazı yazıların üzerinden eğik bir çizgi, çarpı ya da karalama geçiyor veya yazı yuvarlak içine alınmış. Üstü açıkça çizilmiş olanlar UDF’ye üstü çizili yazıldı; ötekiler olağan metin olarak yazıldı, çizim de yanına resim olarak kondu. Hangilerinin geçerli olduğunu özgün PDF ile karşılaştırın.',
        'notes.pdfFigureText': 'Grafik, kaşe ve çizimlerin içindeki kısa yazılar metin olarak değil, çizimle birlikte görselin içinde yazıldı: UDF’de düzenlenemez ve aranamazlar. Metin olarak gerekiyorsa UYAP editöründe yazın.',
        'notes.pdfSymbols': 'Bazı işaretler yazılmadı: PDF bunların hangi karakter olduğunu belirtmiyor (genellikle özel semboller ve madde imleri). Bu sayfaları özgün PDF ile karşılaştırın.',
        'notes.pdfTinyText': 'Bu sayfalarda gözle görülemeyecek kadar küçük (en çok 1 punto) ya da harfleri üst üste sıkıştırılmış yazılar var; UDF’ye yazılmadılar. PDF’in içinde hâlâ duruyorlar ve kopyalanabilirler. Belgeye ait bir metinse UYAP editöründe ekleyin.',
        'notes.pdfBarcodes': 'Barkodlar görsel olarak yazıldı; karşılık geldikleri numara ya da metin aşağıdadır. Okutulmaları gerekiyorsa UDF’den alınan çıktıda deneyin.',
        'notes.pdfTurkishLetters': 'PDF’de yanlış kodlanmış Türkçe harfler ve işaretler (kesme, tırnak, tire, € gibi) düzeltildi; örneklerde okun ardından gösterilir. Özel adları, sayıları ve yabancı sözcükleri özgün PDF ile karşılaştırın.',
        'notes.pdfLetterOrder': 'Hintçe gibi bazı yazılarda harfler, yazıldıklarından farklı bir sırayla çizilir ve PDF asıl sırayı belirtmez. Örneklerde gösterilen sözcüklerin harf sırası bozulmuş olabilir; özgün PDF ile karşılaştırın.',
        'notes.pdfSignature': 'Bu PDF elektronik imza taşıyor. İmza UDF’ye aktarılmadı: UDF yeni ve imzasız bir belgedir, gerekiyorsa ayrıca imzalanmalıdır.',
        'notes.pdfPageNumberWritten': 'Sayfa numarası, UYAP editörünün kendi sayfa numarası olarak yazıldı: her sayfanın altında, ortada, yalnız numara görünür ve 1’den başlar. PDF’de numaranın yanında “Sayfa” gibi bir söz ya da toplam sayfa sayısı varsa bunlar yazılmadı; numara başka bir yerdeyse, örneğin sağda ya da üst bilgide, yeri değişti. İmzalamadan önce UYAP editöründe kontrol edin.',
        'notes.pdfPageNumbers': 'Sayfa numaraları yazılmadı: 1’den başlayıp sırayla gitmiyorlar ya da sayfaların çoğunda yoklar, düz metin olarak yazılsalar da sayfalar kaydığında yanlış kalırlardı. Gerekiyorsa sayfa numarasını UYAP editöründe ekleyin.',
        'notes.pdfRotatedText': 'Döndürülmüş yazılar (sayfa kenarındaki onay ve imza yazıları gibi), zeminde yinelenen yazılar ve metnin üzerine basılmış filigranlar yazılmadı. Gerekiyorsa UYAP editöründe metin olarak ekleyin.',
        'notes.pdfOverlaps': 'Başka bir yazının üzerine basılmış yazılar (kaşe, imza bilgisi ya da sonradan eklenmiş bir değer gibi) üzerinde durdukları paragrafın ardına ayrı satır olarak yazıldı. Yerlerini özgün PDF ile karşılaştırın.',
        'notes.pdfDrawings': 'Yazının arkasındaki ya da çevresindeki çizim ve görseller (çerçeve, zemin, filigran gibi) ile bazı düz çizgiler (tablo dışındaki satır çizgileri, dar aralıktaki ayırıcılar gibi) ve küçük işaretler yazılmadı; içlerindeki yazılar metin olarak yazıldı. Bu sayfaları özgün PDF ile karşılaştırın.',
        'notes.pdfComments': 'PDF’ye sonradan eklenmiş notlar ve yorumlar dönüştürülmedi. Gerekli olanların metnini UYAP editöründe belgeye yazın.',
        'notes.pdfAttachments': 'PDF’in içine eklenmiş dosyalar UDF’ye aktarılmadı. Gerekiyorsa bunları PDF’ten kaydedip ayrıca sunun.',
        'notes.pdfLinks': 'Bağlantıların yalnızca görünen metni yazıldı; adresleri aşağıda. Adres gerekiyorsa UYAP editöründe metnin yanına yazın.',
        'notes.pdfHyphenation': 'Satır sonunda tireyle bitip alt satırda süren sözcükler: okla gösterilenler tiresiz birleştirildi, ötekilerde tire bırakıldı. Tirenin sözcüğe ait olup olmadığını özgün PDF’den kontrol edin.',
        'notes.pdfFractions': 'Alt alta yazılmış kesirler satır içinde a/b biçiminde yazıldı. Formülleri özgün PDF ile karşılaştırın.',
        'notes.pdfLineNumbers': 'Sayfa kenarındaki satır numaraları yazılmadı, çünkü UDF’de satır numarası yoktur ve metnin içine karışırlardı. Belgede satır numarasına atıf varsa kontrol edin.',
        'notes.pdfLayout': 'PDF paragrafları, tabloları ve listeleri kaydetmez; dönüştürücü bunları yazıların sayfadaki yerinden çıkardı. Paragrafları, hizalamayı, tabloları ve sayfa sonlarını özgün PDF ile karşılaştırın. Belgenin Word dosyası (.docx) elinizdeyse onu dönüştürmek daha doğru sonuç verir.',
        'notes.pdfHeadersFooters': 'Sayfaların başındaki ya da sonundaki, metinden ayrı duran satırlar ve görseller üst ya da alt bilgi olarak bir kez yazıldı; UDF bunları her sayfada gösterir.',
        'notes.pdfVaryingHeaders': 'Üst ya da alt bilgi bazı sayfalarda yoktu ya da farklıydı. UDF’de tüm sayfaların üst ve alt bilgisi aynıdır, bu yüzden aşağıdaki satırlar yanlarında yazan sayfalarda da görünür.',
        'notes.pdfBlankPages': 'Belgenin başındaki ya da sonundaki boş sayfalar yazılmadı.',
        'notes.pdfFootnotes': 'Dipnotlar sayfalarının altında değil: metinleri belgenin sonuna, bir çizginin altına yazıldı. Dipnot numaralarını kontrol edin.',
        'notes.pdfColumns': 'Sütunlu sayfalar tek sütun olarak yazıldı: soldaki sütunun ardından sağdaki gelir. Kenardaki kısa notlar da sütun sayılır. Bu sayfalarda metnin sırasını kontrol edin.',
        'notes.pdfPageSetup': 'Bazı sayfalar A4 değil ya da belgenin geri kalanından farklı yönde. UDF belgenin tamamı için tek bir A4 sayfa düzeni kullanır, bu yüzden bu sayfaların satırları farklı yerden bölünebilir.',
        'notes.pdfTables': 'Bazı tablolar PDF’de metin genişliğinden dar, sayfanın ortasında ya da sağında, bir metnin yanında ya da yüksek satırlıydı. UDF’de tablonun yeri tanımlı olmadığı için bu tablolar sol kenar boşluğunda, yanındaki metinden önce ya da sonra yazıldı; satırlardaki boşluk, metnin altında ya da üstünde paragraf boşluğu olarak yaklaşık korundu. Tablonun yerini, genişliğini ve imza ya da kaşe için bırakılan satırları UYAP editöründe kontrol edin.',
        'notes.pdfPicturePlacement': 'Yazının yanında duran bazı görseller kendi satırlarına yazıldı, çünkü UDF’de metin görselin çevresinden akmaz. Bu görsellerin (kaşe ve imza gibi) yerini kontrol edin.',
        'notes.pdfVerticalText': 'Bir tablo hücresindeki dik yazı düz (yatay) yazıldı, çünkü UDF’de dik yazı yoktur. İlgili hücrelere bakın.',
        'notes.pdfDropCaps': 'Paragraf başındaki büyük harfler (gömme harf) normal boyutta yazıldı: UDF’de gömme harf olmadığı için harf, başladığı sözcüğe eklendi.',
        'notes.pdfFonts': 'Bazı yazı tipleri benzerleriyle değiştirildi, çünkü adları PDF’de yok ya da UDF için uygun değil; örneklerde okun ardından gösterilir.',
        'notes.pdfSubscript': 'Alt simge korunamadı: UDF’de alt simge tanımlı değil, bu yüzden satırın altına inen küçük yazılar (H₂O’daki 2 gibi) normal satır üzerinde ve satırın boyutunda yazıldı. Bu yerleri UYAP editöründe kontrol edin.',
        'error.icon': 'HATA',
        'error.default': 'Bir hata oluştu',
        'error.invalidType': 'Lütfen geçerli bir Word belgesi (.docx) ya da PDF dosyası (.pdf) seçin.',
        'error.parse': 'DOCX dosyası okunamadı. Geçerli bir Word belgesi olduğundan emin olun.',
        'error.corrupt': 'Word belgesi bozuk: metni okunamıyor. Belgeyi Word’de açıp yeniden kaydedin, sonra dosyayı yeniden seçin.',
        'error.embeddedOnly': 'Bu Word belgesinin içeriğinin tamamı başka bir programın gömdüğü içerikten (HTML, RTF ya da Word parçaları) oluşuyor ve doğrudan dönüştürülemiyor. Belgeyi Word’de açıp yeniden kaydedin ve kaydettiğiniz dosyayı dönüştürün: Word gömülü içeriği normal metne çevirir.',
        'error.encrypted': 'Bu Word belgesi parolayla korunuyor. Parolayı Word’de kaldırın (Dosya › Bilgi › Belgeyi Koru), belgeyi kaydedin ve dosyayı yeniden seçin.',
        'error.legacyDoc': 'Bu dosya eski bir Word 97–2003 belgesi (.doc). Word’de açıp “Farklı Kaydet” ile .docx olarak kaydedin ve kaydettiğiniz dosyayı seçin.',
        'error.pdfParse': 'PDF dosyası okunamadı. Geçerli bir PDF olduğundan emin olun.',
        'error.pdfCorrupt': 'PDF dosyası bozuk ya da gerçekte bir PDF değil. Dosyayı bir PDF okuyucuda açıp yeniden kaydedin, sonra dosyayı yeniden seçin.',
        'error.pdfEncrypted': 'Bu PDF parolayla korunuyor. Parolasız bir kopyasını kaydedin ve o kopyayı seçin.',
        'error.pdfLibrary': 'PDF okuyucu yüklenemedi. İnternet bağlantınızı kontrol edip sayfayı yenileyin ve tekrar deneyin. Siteyi bilgisayarınızdaki dosyalardan açtıysanız PDF dönüştürmek için bir yerel sunucu üzerinden açın.',
        'error.pdfProtected': 'Bu PDF, dönüştürücünün açamadığı bir yöntemle (sertifika ya da belge koruma sistemi gibi) korunuyor. Dosyayı açabildiğiniz programdan korumasız bir kopyasını kaydedin ya da PDF olarak yazdırın, sonra o kopyayı seçin.',
        'error.pdfTooLarge': 'Bu PDF tarayıcıda dönüştürülemeyecek kadar büyük. PDF’i daha küçük parçalara bölün, her parçayı dönüştürün ve UDF dosyalarını aşağıdaki BİRLEŞTİR bölümünde birleştirin.',
        'error.otherWordFormat': 'Bu dosya bir Word şablonu ya da makro içeren bir Word belgesi. Word’de açıp “Farklı Kaydet” ile “Word Belgesi (.docx)” olarak kaydedin ve kaydettiğiniz dosyayı seçin.',
        'error.otherTextFormat': 'Yalnızca Word belgeleri (.docx) ve PDF dosyaları dönüştürülebiliyor. Dosyayı Word’de ya da LibreOffice’te açıp “Farklı Kaydet” ile .docx olarak kaydedin ve kaydettiğiniz dosyayı seçin.',
        'error.alreadyUdf': 'Bu dosya zaten bir UDF dosyası; UYAP Doküman Editörü’nde açın. Birden çok UDF dosyasını tek dosya yapmak için aşağıdaki BİRLEŞTİR bölümünü kullanın.',
        'error.tooLarge': 'Bu Word belgesi tarayıcıda dönüştürülemeyecek kadar büyük ya da bozuk. Belgeyi Word’de açıp yeniden kaydedin; olmazsa büyük resimleri sıkıştırın (Resim Biçimi › Resimleri Sıkıştır) veya kaldırıp belgeyi kaydedin. Sonra dosyayı yeniden seçin.',
        'error.fileChanged': 'Dosya, siz onu seçtikten sonra değişti ya da taşındı veya şu anda okunamıyor. Dosyayı yeniden seçin.',
        'error.generic': 'Dönüştürme sırasında bir hata oluştu. Lütfen tekrar deneyin.',
        'merge.heading': 'BİRLEŞTİR',
        'merge.title': 'UDF DOSYALARINI TEK DOSYA YAPIN',
        'merge.inputLabel': 'Birleştirilecek UDF dosyalarını ekleyin',
        'merge.text': '<strong>.udf</strong> dosyalarınızı buraya sürükleyip bırakın',
        'merge.subtext': 'ya da <u>göz atmak için tıklayın</u>; birden çok dosya seçebilirsiniz',
        'merge.listTitle': 'Birleştirme sırası',
        'merge.listHelp': 'Dosyalar bu sırayla birleştirilir. Sayfa düzeni, üst bilgi ve alt bilgi ilk dosyadan alınır.',
        'merge.moveUp': '{name}: yukarı taşı',
        'merge.moveDown': '{name}: aşağı taşı',
        'merge.remove': '{name}: kaldır',
        'merge.removeShort': 'Kaldır',
        'merge.pageBreaks': 'Her dosyayı yeni bir sayfada başlat',
        'merge.button': 'UDF’LERİ BİRLEŞTİR →',
        'merge.needTwo': 'Birleştirmek için en az iki UDF dosyası ekleyin.',
        'merge.added': 'Listede {count} dosya var.',
        'merge.moved': '{name}, {position}. sıraya taşındı.',
        'merge.removed': '{name} kaldırıldı. Listede {count} dosya var.',
        'merge.working': 'UDF dosyaları birleştiriliyor...',
        'merge.success': 'Birleştirme tamamlandı.',
        'merge.announce': 'Birleştirme tamamlandı. {count} not var.',
        'merge.output': 'İndirilecek: {output}',
        'merge.filename': '{name}-birlesik.udf',
        'merge.download': 'BİRLEŞİK UDF’Yİ İNDİR',
        'merge.another': 'Listeyi temizle, yeniden başla',
        'merge.check': 'Birleşik dosya UYAP Doküman Editörü’nde kontrol edilmedi. İmzalamadan önce editörde açıp baştan sona kontrol edin.',
        'merge.notesTitle': 'Bu birleştirmeyle ilgili notlar',
        'merge.notesFiles': 'Dosyalar:',
        'merge.notes.mergeSignatures': 'Bu dosyalar elektronik imzalı. İmzalar birleşik dosyaya aktarılmadı, çünkü bir imza yalnızca imzalanan dosya için geçerlidir. İmzalı özgün dosyaları saklayın; birleşik dosyanın ayrıca imzalanması gerekir.',
        'merge.notes.mergeHeaders': 'Bu dosyaların üst ve alt bilgisi (metni, görünümü ya da sayfa numarası) ilk dosyanınkiyle aynı değil. UDF’de tek bir üst ve alt bilgi vardır: ilk dosyanınki (yoksa hiçbiri) bu dosyaların sayfalarında da görünür, kendi üst ve alt bilgileri ise yazılmadı.',
        'merge.notes.mergeOffsets': 'Bu dosyalarda emoji gibi özel karakterler var. Birleşik dosyada bu karakterlerden sonraki metnin, izleyen dosyalarınki dahil, eksiksiz olduğunu ve biçiminin kaymadığını UYAP editöründe kontrol edin.',
        'merge.notes.mergeUnshownText': 'Bu dosyaların içinde, sayfalarında hiçbir yerde görünmeyen yazılar var (örneğin silinmiş bir metnin kalıntısı). Bunlar silinmedi: UYAP editöründe görünmez, ancak birleşik dosyanın içinde de duruyor. Belgede eksik bir metin olup olmadığını kontrol edin; gizli kalması gereken bir bilgi olabilirse dosyayı göndermeden önce metni yeni bir belgeye kopyalayın.',
        'merge.notes.mergeParts': 'Bu dosyalarda belge metninin dışında ek veri var (örneğin bir şablonun alan bilgileri); bu veri birleşik dosyaya aktarılmadı.',
        'merge.notes.mergePageSetup': 'Bu dosyaların kenar boşlukları ya da sayfa yönü ilk dosyanınkinden farklı. UDF’de tek bir sayfa düzeni vardır, ilk dosyanınki kullanıldı; satırlar ve sayfalar farklı yerden bölünebilir.',
        'merge.notes.mergeFitted': 'Bu dosyaların sayfası ilk dosyanınkinden geniş ya da yüksek. İlk dosyanın sayfasından taşacak tablolar ve resimler küçültüldü, girintiler ve sekme durakları daraltıldı. Tablolardaki satırları ve resimlerin okunaklılığını kontrol edin; içerik bu genişlikte okunmuyorsa bu dosyaları ayrı gönderin.',
        'merge.notes.mergeBackground': 'Bu dosyaların sayfa arka planı ilk dosyanınkinden farklı ve yazılmadı: UDF’de tek bir arka plan vardır, ilk dosyanınki kullanıldı.',
        'merge.notes.mergeDefaultFont': 'Bu dosyalar metinlerinin bir bölümü için yazı tipi ya da boyutu belirtmiyor. Bu metin, ilk dosyanınkini almasın diye varsayılan yazı tipi ya da boyutuyla yazıldı (dosyada tanımlı değilse Times New Roman, 11 punto). UYAP editöründe özgün dosyayla karşılaştırın.',
        'merge.error.notUdf': '“{name}” bir UDF dosyası değil. Dosyayı listeden kaldırın; Word ya da PDF belgesiyse önce yukarıdaki DÖNÜŞTÜR bölümünde UDF’ye dönüştürün.',
        'merge.error.damaged': '“{name}” hasarlı ve okunamadı. Dosyayı listeden kaldırın; birleştirmek istiyorsanız UYAP Doküman Editörü’nde açıp yeniden kaydedin ve kaydettiğiniz dosyayı ekleyin.',
        'merge.error.tooLarge': 'Dosyalar tarayıcıda birleştirilemeyecek kadar büyük; sınır “{name}” dosyasında aşıldı. Daha az dosyayla tekrar deneyin.',
        'merge.error.wrongType': 'Yalnızca .udf dosyaları birleştirilebilir; eklenmeyen dosyalar: {names}. Word ve PDF belgelerini önce yukarıdaki DÖNÜŞTÜR bölümünde UDF’ye dönüştürün.',
        'merge.error.fileChanged': 'Şu dosyalar listeye eklendikten sonra değişti ya da taşındı veya şu anda okunamıyor: {names}. Bunları listeden kaldırıp yeniden ekleyin ve sıralarını kontrol edin.',
        'merge.error.generic': 'Birleştirme sırasında bir hata oluştu. Lütfen tekrar deneyin.',
        'seal.local.label': '%100 tarayıcıda',
        'seal.local.top': '%100',
        'seal.local.mid': 'YEREL',
        'seal.local.bot': 'SUNUCUSUZ',
        'seal.open.label': 'Ücretsiz ve açık kaynak',
        'seal.open.top': 'ÜCRETSİZ',
        'seal.open.mid': 'AÇIK',
        'seal.open.bot': 'KAYNAK',
        'footer.navLabel': 'Alt bilgi',
        'footer.convert': 'DÖNÜŞTÜR',
        'footer.merge': 'BİRLEŞTİR',
        'footer.source': 'KAYNAK',
        'footer.copyright': 'Telif hakkı',
        'footer.license': 'MIT Lisansı.',
        'footer.smallPrint': 'Bu site en iyi 3.0 ve üzeri tarayıcı sürümleriyle görüntülenir.'
    },
    en: {
        'meta.title': 'Word and PDF to UDF Converter | UYAP Document Converter',
        'meta.description': 'Convert Word (.docx) and PDF documents to the UYAP UDF format online, and merge UDF files. Free, fast and secure: your files never leave your browser.',
        'banner.tagline': '.DOCX AND .PDF TO UYAP UDF.',
        'lang.label': 'Language',
        'nav.quickLinks': 'Quick links',
        'nav.source': 'SOURCE',
        'privacy.lead': 'Your files never leave your browser.',
        'privacy.body': 'Conversion and merging happen entirely on your own computer; nothing is uploaded to a server.',
        'converts.title': 'CONVERTS',
        'converts.formatting': 'Bold, italic, fonts, alignment',
        'converts.tables': 'Tables & borders',
        'converts.lists': 'Numbered & bulleted lists',
        'converts.notes': 'Footnotes, endnotes, main header & footer',
        'converts.images': 'Pictures, including OLE previews',
        'converts.pdf': 'Text, tables and pictures in PDFs',
        'notYet.title': 'NOT YET',
        'notYet.fields': 'Live fields and the total page count',
        'notYet.comments': 'Comments',
        'notYet.trackChanges': 'Track changes: changes are accepted, and reported',
        'notYet.ocr': 'Text recognition (OCR) in scanned PDFs: those pages are written as pictures',
        'notYet.check': 'What the conversion drops or approximates is listed after each conversion; check the result in the UYAP editor before signing',
        'convert.heading': 'CONVERT',
        'upload.title': 'SELECT A WORD OR PDF DOCUMENT',
        'upload.inputLabel': 'Upload Word or PDF document',
        'upload.text': 'Drag and drop your <strong>.docx</strong> or <strong>.pdf</strong> file here',
        'upload.subtext': 'or <u>click to browse</u>',
        'file.remove': 'Remove',
        'file.removeLabel': 'Remove file',
        'file.onlyOne': 'Files are converted one at a time: only “{name}” was taken. Add the others one by one once this one is done.',
        'convert.button': 'CONVERT TO UDF →',
        'progress.label': 'Conversion progress',
        'progress.parsing': 'Reading the document...',
        'progress.page': 'Page {page} / {pages}',
        'progress.converting': 'Converting to UDF format...',
        'progress.complete': 'Conversion complete!',
        'download.burst': 'DONE!',
        'download.success': 'Conversion complete.',
        'download.button': 'DOWNLOAD UDF FILE',
        'download.another': 'Convert another file',
        'download.replace': 'REPLACE SOURCE',
        'download.replaceInputLabel': 'Choose the new source Word or PDF document',
        'download.saveNotes': 'SAVE NOTES (.TXT)',
        'download.print': 'PRINT NOTES',
        'receipt.title': 'WORD TO UDF: CONVERSION NOTES',
        'receipt.notVerified': 'These notes were made by the Word to UDF converter in the browser and have not been checked in the UYAP Document Editor. Open the .udf in the UYAP Document Editor and check it before signing.',
        'receipt.sourceHash': 'Source SHA-256: {hash}',
        'receipt.output': 'UDF file: {output}',
        'receipt.outputHash': 'UDF SHA-256: {hash}',
        'receipt.converted': 'Converted: {time}',
        'receipt.noNotes': 'The converter reported no notes on this conversion.',
        'receipt.filename': '{name}-conversion-notes.txt',
        'checks.title': 'Check in the UYAP editor',
        'checks.help': 'This document has these features, whose look in the UYAP Document Editor hasn’t been verified yet. Before signing, open the .udf in the editor and look at them.',
        'checks.headerFooter': 'Header and footer: check that they appear on every page, with their pictures, and that any page number shows at the bottom of every page, in the middle, is right and doesn’t run into the footer’s text.',
        'checks.pageBackground': 'Page background: check that the letterhead or watermark picture shows behind the text on every page, at the right place and size, and that the text can be read.',
        'checks.hangingIndent': 'Hanging indents: check that hanging and numbered paragraphs start their first line to the left of their other lines.',
        'checks.tabStops': 'Tab stops: check aligned text: party blocks, amounts, signature lines and dot leaders, and fill-in lines made of underlined tabs.',
        'checks.tableLayout': 'Tables: check the width of the table and its columns, and any header rows repeated on each page.',
        'checks.tallRows': 'Table rows longer than a page: check that the row goes on over the next page and that its text shows to the end.',
        'checks.tableMergesBorders': 'Merged cells and cell borders: check that merged cells and borders look as they do in the original document.',
        'checks.dashNumbering': '“1-” style numbers: check that list numbers show as “1-”, “2-”.',
        'checks.automaticLists': 'Automatic lists: check that numbers and bullets run, are indented and are formatted as in the original document, and that the lines under the first one line up.',
        'checks.superscriptStrike': 'Superscript and strikethrough: check that note marks and superscript are raised, and struck-through text shows struck through.',
        'checks.astralCharacters': 'Special characters such as emoji: check that the formatting of the text after them hasn’t shifted.',
        'fileSize.shown': '{size}',
        'fileSize.bytes': 'bytes',
        'result.source': 'Source: {name} ({size}, modified {modified})',
        'result.sourceUndated': 'Source: {name} ({size})',
        'result.converted': 'Converted: {time}',
        'result.output': 'Downloads as: {output}',
        'result.announce': 'Conversion complete.',
        'result.announceOneNote': 'Conversion complete. 1 note on this conversion.',
        'result.announceNotes': 'Conversion complete. {count} notes on this conversion.',
        'notes.title': 'Notes on this conversion',
        'notes.count': 'Count: {count}',
        'notes.tierContent': 'Content omitted or changed',
        'notes.tierLayout': 'Structure and layout changed',
        'notes.tierFormatting': 'Formatting approximated',
        'notes.examples': 'Examples:',
        'notes.where': 'Where:',
        'notes.locationHelp': 'Paragraph numbers count the paragraphs in the body of the document from the start: empty lines included, paragraphs in tables and text boxes not. In Word, the ¶ button on the Home tab marks the end of each paragraph. Tables are counted from the start too; rows top to bottom, cells left to right.',
        'notes.location.paragraph': 'Paragraph {paragraph}',
        'notes.location.cell': 'Table {table}, row {row}, cell {cell}',
        'notes.location.header': 'Header',
        'notes.location.footer': 'Footer',
        'notes.location.page': 'Page {page}',
        'notes.location.footnote': 'Footnote',
        'notes.location.endnote': 'Endnote',
        'notes.location.heading': 'under “{heading}”',
        'notes.damagedParts': 'Some parts of the Word file are damaged or missing. The parts named in the examples: footnotes, endnotes, header, footer, styles, numbering (lists), document (the main text). What could be read was written; the rest may be missing or wrong. Compare the converted file with the document in Word; if Word opens it in full, save it again and convert that file.',
        'notes.headersFooters': 'Some header and footer content was not converted. UDF has a single header and a single footer, taken from the document’s longest section. Left out are page numbers the UDF can’t hold (ones that don’t start at 1, start over, or are Roman) and page counts on their own, watermarks that couldn’t be drawn, all but one of several watermarks or background pictures, even pages’ and other sections’ different headers and footers, and a first page’s footer when there is another one. The text of a table in a header or footer was written as lines with tabs, without its borders. If something is missing, add it in the UYAP editor, or type it in the main header or footer in Word.',
        'notes.pageNumbers': 'The page number was written as the UYAP editor’s own: only the number, at the bottom of every page, in the middle, starting at 1. Any words beside it in the document, such as “Page”, and the total number of pages were not written (words that look like part of another text stayed, without the number), and a number that stood elsewhere, on the right or in the header, say, has moved. Check it in the UYAP editor before signing.',
        'notes.headerFooterOnEveryPage': 'A header, footer or page background is written on every page, but Word leaves it off some pages: Different First Page or Different Odd & Even Pages is ticked and those pages’ own header or footer is another one or empty, or a section of the document has none. UDF has a single header and footer, which the UYAP editor shows on every page. A first page’s own header, such as a letterhead, was written at the top of that page’s text. If it must not appear on some pages, check it in the UYAP editor.',
        'notes.comments': 'Comments were not converted. If a comment matters, write its text into the body of the document in Word.',
        'notes.hiddenText': 'Hidden text and objects were left out: text formatted as hidden in Word, and pictures and text boxes hidden in the Selection Pane, which Word neither shows nor prints, were not written into the UDF. If they belong in the filing, select the text in Word and clear “Hidden” in the Font settings, and turn the objects back on in Layout › Selection Pane.',
        'notes.coveredText': 'A shape, text box or picture lies over text or another picture (or right at its edge), and what is under it shows in the UDF. UDF can’t place anything over text or a picture, so what was on top was left out or moved into the line, and what it covered in Word is now in the open. If that has to stay hidden, move the shape aside in Word, delete the text under it, replace a picture with a copy that has that part blacked out or cropped off, and convert again: a shape only covers things, which are still in the Word file too.',
        'notes.clippedText': 'The text of a text box, or of a table row or frame with an exact height, seems not to fit in it, some text stands off the page because of its indents or its place, or text or a picture is higher than its line, whose spacing is set to “Exactly”: Word doesn’t show the part outside, but the UDF has no text boxes, frames or exact heights, so all of the text and the whole picture were written. A line, or a part of a picture, that can’t be seen in Word can be seen in the UDF. If something was left there or has to stay hidden, delete it or crop the picture in Word; if all of it should show, make the box, frame, table row or line spacing larger, and convert again.',
        'notes.sameColorText': 'Some text can’t be seen because it has the color of what is behind it or is transparent: black on black, say, or white on the white page. It can’t be seen in the UDF either (nor can white text that Word shows on a dark shape or picture), but it is in the file and can be selected and copied. If it has to stay hidden, delete it in Word; if it should be read, change its color or transparency, and convert again.',
        'notes.doubtfulText': 'What is behind the text of a text box without a plain fill couldn’t be told: a picture, a color gradient or another shape, say. UDF can’t put these behind text, so the text was written on the white page where it can be read, in black if it was light. If Word doesn’t show it because it has the color of what is behind it, it can be read in the UDF. If it has to stay hidden, delete it in Word and convert again; if it can be read in Word, there is nothing to do.',
        'notes.tinyText': 'Some text is too small to be seen (1 point or less). It is written in the UDF in the same size, so it can’t be read there either, but it is in the file and can be selected, copied, searched and enlarged. If it has to stay hidden, delete it in Word; if it should be read, make it larger, and convert again.',
        'notes.nestedTables': 'A table nested inside three or more other tables was flattened: its text was written into the cell holding it, in reading order. If the layout matters, nest that table less deeply or turn it into plain text in Word.',
        'notes.missingImage': 'Pictures whose image data is missing from the document, or damaged, were skipped. Delete them in Word and insert them again with Insert › Pictures.',
        'notes.unsupportedImage': 'Some pictures are not PNG or JPEG, the only formats UDF defines, so they may not show in UYAP. Save them as PNG or JPEG and insert them again in Word.',
        'notes.damagedImage': 'Some pictures are damaged in the document: their data is cut short, or their size isn’t given. They were written anyway, but in UYAP they may not show at all, show only in part, or have a different size than in Word. Delete them in Word, insert them again from the original files, save and choose the file again.',
        'notes.croppedImages': 'Some pictures cropped in Word were embedded uncropped: the UDF holds the whole picture, including the parts you cropped away. In Word, select the picture, choose Picture Format › Compress Pictures, tick “Delete cropped areas of pictures”, save and choose the file again.',
        'notes.rotatedImages': 'Some pictures rotated or flipped in Word were embedded in their original orientation: in the UDF they may appear sideways, upside down or mirrored. Rotate the image file itself in an image editor and insert it again, or straighten the picture in Word (Picture Format › Rotate › More Rotation Options, Rotation 0°), save and choose the file again.',
        'notes.pictureEffects': 'Some pictures whose colors, transparency, border, shadow or shape were changed in Word were embedded without those changes, in their original colors: in the UDF they may appear at full strength instead of washed out or gray, with their transparent parts filled, unframed and rectangular. If it matters, apply the change to the image file itself in an image editor and insert it again, or remove it in Word (Picture Format › Reset Picture) so the document matches what will be filed; save and choose the file again.',
        'notes.unconvertedDrawing': 'Some charts, SmartArt diagrams, shapes or embedded objects could not be converted and were left out; the words found in a SmartArt diagram were written as plain text after the paragraph it is in. If they matter, copy each one in Word, paste it back as a picture with Paste Special › Picture (PNG), and convert again.',
        'notes.groupedDrawings': 'Grouped drawings and drawing canvases were taken apart: their pictures were written inline one after another, each at its own size, because UDF can’t place pictures beside or over each other, and the lines and shapes in the group (such as a rule beside a letterhead logo or a frame around a stamp) and how the pictures sit relative to each other couldn’t be kept. If it matters, ungroup it in Word (Group › Ungroup) and set the pictures to “In Line with Text”, or copy the group and paste it back as one picture with Paste Special › Picture (PNG), then convert again.',
        'notes.shrunkImages': 'Some pictures that don’t fit the text area or their table cell were made smaller, in proportion: the UDF page can be narrower than the page in Word (a landscape annex is written on a portrait page, for example), and a picture can’t reach to the edge of the paper, so at its own size its right side or bottom would have been cut off. Check in the UYAP editor that any small print in the picture can still be read; if not, convert that page as a document of its own.',
        'notes.notesMoved': 'Footnotes are no longer at the bottom of their page: their text, with its formatting and paragraphs, was written before the next page break, or at the end of the document. Check the note numbers and placement in the converted file.',
        'notes.endnotesMoved': 'The document places endnotes at the end of each section or restarts their numbering, but they were all moved to the end of the document and numbered from the start. Check the endnote numbers and placement in the converted file, or set endnotes to the end of the document with continuous numbering in Word.',
        'notes.noteNumbering': 'The document numbers its footnotes or endnotes in a number format the converter can’t write (such as circled numbers), so their numbers were written as plain digits (1, 2, 3). The examples name the format in Word. Check the note numbers and the references to them in the converted file, or choose 1, 2, 3; a, b, c; i, ii, iii or *, †, ‡ in Word’s Footnote and Endnote settings.',
        'notes.noteRestarts': 'The document’s footnote numbers may start again on each page or in a section. The converter doesn’t know Word’s pages, so the numbers were written without starting again and can differ from Word’s. Check the footnote numbers and the references to them in the converted file, or set footnotes to continuous numbering in Word.',
        'notes.noteTables': 'Tables in footnotes or endnotes were not written as tables: the UDF’s notes are ordinary paragraphs, so each cell of the table was written in turn as a paragraph of its own in the note. If the layout matters, move the table out of the note into the body text in Word, or write what the cells say as plain text.',
        'notes.lineSpacing': 'Some paragraphs have an “Exactly” or “At least” line spacing, set in points. UDF can only give line spacing as a multiple of a single line, so they got the closest multiple for their font size: the lines are close to Word’s, but not identical, and lines tighter than single are single-spaced. Check where the pages end in the UYAP editor.',
        'notes.tabStops': 'Some tab stops were dropped or simplified: bar tab stops were left out, and since UDF has no underline or heavy leader, those were written with the hyphen leader, so fill-in lines such as “Ad Soyad: ____” show as dashed lines. Check these lines in the UYAP editor.',
        'notes.positionalTabs': 'Some paragraphs hold Word’s alignment tabs (Header & Footer › Insert Alignment Tab) that couldn’t be written as they are: because they are in a table or text box, mixed with ordinary tabs, or out of order with the positions Word aligns them to, the text after the tab may not line up where Word aligns it (centred or at the right margin). Check it in the UYAP editor, or use a tab stop instead of an alignment tab in Word.',
        'notes.marginIndents': 'Some paragraphs extend into the page margin in Word (a negative left or right indent); in the UDF they start and end at the margin, so their lines may wrap differently. If it matters, set the indent to 0 or more in Word’s Paragraph settings, or make the margins narrower in Layout › Margins so the text area is wider.',
        'notes.rightToLeft': 'Some paragraphs run from right to left in Word (Arabic, Persian or Hebrew text, for example). UDF has no paragraph direction, so they were aligned to the same side, with their indents on the same side; the first-line indent was left out, and tabs and left-to-right words or numbers in them may appear in another order. Check these paragraphs in the UYAP editor.',
        'notes.symbols': 'Some symbols inserted from symbol fonts (such as check boxes, marks and bullets) were written as their Unicode equivalents, shown after the arrow in the examples. The UYAP editor’s fonts may draw them differently, so check them in the converted file. Symbols with no arrow have no equivalent and were left out: if they matter, replace them with plain text in Word.',
        'notes.tableBorders': 'Some table cell borders were simplified: UDF gives each cell a single line style, width and color. Cells whose edges are drawn with different lines had all their edges written with the heaviest one, and line styles other than single, dotted, dashed and double (such as triple, wavy or 3-D) were written as solid lines; diagonal lines across a cell were left out. Check these cells’ borders in the UYAP editor, or give all of a cell’s edges the same single, dotted, dashed or double line in Word’s Borders settings.',
        'notes.tablePlacement': 'Some tables were written at the left margin, in the text flow: UDF tables have no alignment, indent or position, so centred, right-aligned, indented and floating (text-wrapped) tables were written left-aligned and inline, and the columns of right-to-left tables from left to right. If a table’s position matters, align it left and make it non-floating in Word (Table Properties → Table → Alignment: Left, Text wrapping: None), or check it in the UYAP editor.',
        'notes.tableWidth': 'Some tables were narrower in Word than the text (or, for a table inside a table, than the cell it is in). Their column widths were written as in Word, but whether the UYAP editor shows the table narrow or stretches it across the page hasn’t been verified. Check the table’s width in the UYAP editor.',
        'notes.tableStyleConditional': 'In some tables, the cell layout (such as cell margins) or table properties that the table style gives the header row, first or last column and banded rows weren’t kept; their text formatting, paragraph layout, shading, borders and vertical alignment were. If it matters, choose a plain style such as Table Grid, or check the table in the UYAP editor.',
        'notes.rowHeights': 'The height of some table rows was kept only roughly: in Word they were given an exact or minimum height (Table Properties → Row → Specify height). How UDF applies a row height isn’t certain, so the space left for a signature, stamp or fee was written as paragraph spacing below or above the text of a cell in the row; rows their text fills are as tall as the text. Check rows meant for a signature or stamp in the UYAP editor.',
        'notes.rowPageBreaks': 'Some table rows don’t start on a new page: in Word, a paragraph in the row had Page break before on, but UDF can’t break the page in the middle of a table, so the row was written in the flow of the table. If it matters, split the table at that row in Word (Layout → Split Table) and convert the document again.',
        'notes.cellLayout': 'Some tables’ cell layout was left out: in Word their cell margins (padding) differed from the default, the cells had spacing between them, or a cell had Don’t wrap text or Fit text on (Table Properties → Cell → Options, Table → Options), or the text of a cell merged over several rows was centred or bottom-aligned, but the UDF has no cell padding, cell spacing, these options or cells that span rows. So the cells were written with the default layout, and a merged cell’s text in its first row; text may break differently in them. Check these tables in the UYAP editor, or set these options back to the default in Word and convert the document again.',
        'notes.tableShading': 'Some tables’ or table rows’ shading was left out: in Word that shading appears in the spacing between cells rather than inside the cells themselves, but the UDF has no cell spacing or table-level shading, only a fill color for each cell. If the shading matters, select the cells in Word, apply the shading with “Apply to: Cell” and convert the document again.',
        'notes.verticalText': 'Vertical text in some table cells was written horizontally: UDF has no text direction, so cell text turned to read bottom to top or top to bottom with Text Direction in Word was written straight, and the cell may look taller or wider. If it matters, set the text direction back to horizontal in Word, or check the table in the UYAP editor.',
        'notes.equations': 'Equations were written as plain linear text (fractions as a/b, powers as a^b). Check them in the UYAP editor, or replace them in Word with ordinary text or a picture.',
        'notes.embeddedContent': 'Content embedded in this file by another program (HTML, RTF or Word chunks) was left out. Open the file in Word, save it again, and convert the saved file: Word turns embedded content into ordinary text.',
        'notes.trackedChanges': 'The document has tracked changes that haven’t been accepted (inserted, deleted or moved text, rows, formatting changes). It was converted as if every change were accepted: inserted text was written, and deleted text, paragraphs, rows and cells were left out. Tracked cell merges, if any, were not applied. To be sure, accept or reject the changes in Word (Review › Accept) and convert again.',
        'notes.sectionLayout': 'Some section layout couldn’t be kept: UDF has one page setup for the whole document. It was taken from the document’s longest section, so other sections’ different orientation (landscape or portrait), paper size or margins were not kept; multiple columns were written as a single column; and section breaks that start on an odd or even page were written as plain page breaks. Check these pages in the UYAP editor, wide tables on landscape pages above all, or convert them as a document of their own.',
        'notes.paperSize': 'The document’s paper size isn’t A4: UDF has only the A4 paper size, so the text was laid out on an A4 page with the document’s own margins, and lines and pages may break in different places than in Word. Set Layout › Size to A4 in Word and convert the document again, or check the page breaks and the signature block in the UYAP editor.',
        'notes.pageDecorations': 'Page borders, line numbers or a page color were left out: UDF has no border drawn around the page, no line numbers in the margin and no page color, so the document was converted without them. Word shows a page color, or a background picture set with Page Color, on screen but by default doesn’t print it. If lines are cited by number, or the border matters, turn off Page Borders and Line Numbers in Word, typing a number into the text where one is cited, or check the document in the UYAP editor.',
        'notes.pageLayout': 'Part of the page layout was left out: in Word the text was centred, bottom-aligned or justified vertically on the page (Layout › Page Setup › Layout › Vertical alignment), the margins were mirrored for binding (Mirror margins), the text ran down or up the page (Text Direction), or its lines were spread out on a page grid (Page Setup › Document Grid). UDF has none of these, so the text starts at the top of the page, runs across it with its own line spacing, and every page has the same left and right margins. Check the cover page, the margins and the page breaks in the UYAP editor, or turn these settings off in Word and convert the document again.',
        'notes.subscript': 'Subscript couldn’t be kept: UDF defines no subscript, so text formatted as subscript (such as the 2 in H₂O) was written on the baseline. Check it in the UYAP editor, or rewrite it in Word without subscript (e.g. “H2O”).',
        'notes.doubleStrikethrough': 'Double strikethrough was written as a single strikethrough: UDF defines no double strikethrough, so text struck through with two lines in Word was written struck through with one. Check it in the UYAP editor.',
        'notes.underlineStyles': 'Some underlines were written as a plain single underline: UDF has only a single underline, so text underlined with a double, thick, dotted, dashed or wavy line was written with a single one, and for words-only underlining the spaces between words were underlined too. Use a single underline in Word, or check the text in the UYAP editor.',
        'notes.listMarkers': 'Some list markers couldn’t be written as Word shows them, so the closest one was used: picture bullets, symbols with no known character, number formats the converter doesn’t know, and lists whose level isn’t defined in the Word file. Check the list’s numbering or bullets in the UYAP editor.',
        'notes.listNumbersAsText': 'The numbers or bullets of some lists were written as plain text: UDF’s automatic lists have no numbers such as “1.2.”, “MADDE 1 -” or “(a)”, no numbering that doesn’t start at 1 or follows its own order, and no bullets such as dashes or check marks. They read exactly as in Word, but no longer update by themselves: if you add or remove an item in the UYAP editor, correct the numbers after it by hand.',
        'notes.listMarkerFormatting': 'The numbers or bullets of some automatic lists have formatting of their own (such as bold, italic, underline, a color or another size) that couldn’t be carried over: UDF has no attribute for the formatting of a list marker. The numbers themselves are unchanged; check how they look in the UYAP editor.',
        'notes.paragraphBorders': 'The borders of some paragraphs were left out: UDF can only give table cells borders, so the lines around list items, around paragraphs in a table cell, text box, header or footnote, and around paragraphs that are right next to a table or don’t fit in one were not converted. If a border matters, move the paragraph into a one-cell table in Word (its borders are converted), or check the paragraph in the UYAP editor.',
        'notes.paragraphShading': 'The shading of some paragraphs was left out: UDF can’t give a paragraph a background color, so shaded list items, shaded paragraphs in a table cell, text box, header or footnote, and those that are right next to a table or don’t fit in one were written without one; light text on dark shading got that color behind its letters only, so it stays readable. If the color matters, move the paragraph into a one-cell table in Word and shade the cell (cell shading is converted), or check the paragraph in the UYAP editor.',
        'notes.paragraphBoxes': 'Some paragraphs with borders or shading were written as a table: UDF gives only table cells borders and a background color. The text is the same, but it is now in the cells of a table. Check the frame and the space around it in the UYAP editor.',
        'notes.textFrames': 'Paragraphs in frames were not placed where they were: UDF can’t position a paragraph on the page, so framed paragraphs, such as a stamp or reference box at the top right, were written at the left margin, at full width, where they come in the text. If the placement matters, remove the frame in Word and put its content in a table cell or an ordinary paragraph, or check it in the UYAP editor.',
        'notes.textBoxes': 'Text boxes were not placed where they were: UDF can’t position text on the page, so the text of a text box, such as a “TEDBİR TALEPLİDİR” stamp at the top right of the court heading or a reference box beside the parties, was written as ordinary paragraphs after the paragraph it is anchored in, at the left margin and at full width. If the placement matters, move the text in Word into a table cell or an ordinary paragraph where it should appear, or check it in the UYAP editor.',
        'notes.floatingImages': 'Pictures that float were written inline where they are anchored: UDF can’t position a picture on the page, wrap text around it or put it behind the text, so a picture Word places with text wrapping, behind or in front of the text, such as a logo at the top right of the page or a stamp behind the signature line, was written inline where it is anchored, pushing the text aside. To see how it will come out, set its Wrap Text to “In Line with Text” in Word, or check the placement in the UYAP editor.',
        'notes.dropCaps': 'Drop caps were written at normal size: UDF has no drop cap, so the letter was joined to the start of the paragraph it begins, at that paragraph’s font size, so the first word reads whole. If the large letter matters, check it in the UYAP editor.',
        'notes.joinedParagraphs': 'Paragraphs Word shows as one were written as one paragraph: when a paragraph mark is hidden (for example by Word’s Style Separator, Ctrl+Alt+Enter), Word shows that paragraph and the next on the same line, so a heading such as “1. OLAYLAR:” and the text after it were written in one paragraph. Its alignment, indents and number come from the first paragraph. Check these lines in the UYAP editor.',
        'notes.characterSpacing': 'Character spacing, position, scale and fit text were left out: UDF has no letter-spacing, raised or lowered text, horizontal scale, or text fitted to a set width (Fit Text), so letter-spaced headings such as “D A V A C I”, and text with a changed position, scale or width, were written normally. If the look matters, remove the spacing, position and scale under Font > Advanced, and Fit Text under Home › Paragraph › Asian Layout, in Word, typing spaces between the letters if needed, or check the text in the UYAP editor.',
        'notes.characterBorders': 'Text borders were left out: UDF has no border around selected text, so words boxed with Borders and Shading in Word, such as a file number, were written without the border. If the border matters, move the text into a one-cell table in Word (its borders are converted), or check it in the UYAP editor.',
        'notes.textEffects': 'Text effects and emphasis marks were left out: UDF has no emboss, engrave, outline or shadow effect, and no emphasis mark above or below the letters, so this text was written plainly. If the emphasis matters, make the text bold, italic or underlined in Word (these are kept), or check it in the UYAP editor.',
        'notes.hyperlinks': 'Some links’ addresses were left out: UDF has no links, so only a link’s text was written and the web or e-mail address it points to was left out. Examples show the address after the arrow. If the reader needs the address, type it into the text in Word (for example in brackets after the link) and convert again.',
        'notes.formFields': 'Form fields were written as their current values and can no longer be filled in: Word’s legacy check boxes (☒ checked, ☐ unchecked), drop-down lists (the selected entry) and text fields (the text entered) were written into the UDF as plain text. Examples show the value written after the arrow. To change an answer, change it in Word and convert again. The UYAP editor’s fonts may draw ☒ and ☐ differently, so check them in the converted file.',
        'notes.placeholderText': 'The placeholder text of unfilled content controls and of templates’ type-over prompts (MACROBUTTON fields) was written as it is: text such as “Click here to enter text.” or “[Plaintiff’s name]”, which Word shows as a placeholder, appears in the UDF as ordinary text and can’t be told apart. Examples show the placeholder text written. Fill in the field in Word (or delete the content control or prompt) and convert again.',
        'notes.mergeFields': 'The document is the main document of a mail merge: its merge fields were written as plain text, as Word last showed them, either as the field’s name in « », such as «AdSoyad», or as one previewed record’s data. In the UDF they read as ordinary text, so a petition can show a field name where a party’s name or an amount belongs, or not show that it is a template. Examples show the field and, after the arrow, the value written. In Word, finish the merge (Mailings › Finish & Merge › Edit Individual Documents), save the petition you will file as its own .docx, and convert that.',
        'notes.fieldNumbering': 'The numbers of paragraphs numbered with fields were not written: Word computes the number of a field such as LISTNUM or AUTONUM when it draws the page and doesn’t store it in the file, so these numbers are missing in the UDF. Examples show the start of the paragraph whose number is missing. To keep the numbers, in Word select the field and press Ctrl+Shift+F9 to turn it into plain text, or use Word’s list numbering, then convert again.',
        'notes.emptyFields': 'Some fields have no result in the file: Word saves only the code of a field that was never updated, or that it draws itself (such as a DISPLAYBARCODE barcode), so nothing could be written in its place. Examples show the field codes. In Word, check that these places aren’t missing text: press F9 to update the field, or type its text, then convert again.',
        'notes.boundControls': 'Some content controls are linked to data stored in the document, and that data differed from the text they showed. As Word does when it opens the document, the stored data was written; a control whose data is empty or can’t be shown in its format kept its text. Examples show the old text and, after the arrow, the stored value. Check names, dates and case numbers there.',
        'notes.underlinedTabs': 'Fill-in and signature lines made of underlined, struck-through or highlighted tabs were drawn with spaces in the same formatting, followed by the tab: UDF can’t underline or color a tab. A line may be a little shorter or longer than in Word. Where spaces could have moved the text beside it, a tab was left without its line. Check these lines in the UYAP editor.',
        'notes.fieldResults': 'Fields Word updates itself were written as plain text, with the value they last showed: page numbers (PAGE, NUMPAGES), page and paragraph cross-references (PAGEREF, REF), sequence numbers (SEQ), tables of contents (TOC) and dates (DATE) are not updated in the UYAP editor. The UYAP editor lays out its own pages, so page numbers and cross-references can be wrong there, and a date field shows the day the document was last opened in Word, not the filing date. Examples show the value written after the arrow. Check page numbers, cross-references and dates in the UYAP editor, or in Word select the field, press Ctrl+Shift+F9 to turn it into plain text, and type the right value.',
        'notes.phoneticGuides': 'Phonetic guide text was left out: UDF can’t put small reading text above characters, so for text with a Phonetic Guide in Word only the text itself was written, and the guide above it was left out. Examples show the guide left out after the arrow. If the guide matters, type it in brackets after the text in Word and convert again.',
        'notes.unrecognizedContent': 'Some Word content wasn’t recognised and was left out: elements the converter doesn’t know, such as old-style date and page number blocks, a master document’s subdocuments, or ink (handwriting or a signature drawn with a pen), were not written into the UDF. Examples name the element left out as Word stores it. Check these places in Word, and if the content matters, type it as text (a date or page number by hand) or insert it as a picture (a signature), then convert again.',
        'notes.pdfXfaForm': 'This PDF is a form whose content only Adobe Reader can show (XFA). Its questions and the values filled in couldn’t be read; the UDF may hold the PDF’s “Please wait” page instead. Open the form in Adobe Reader, print it to a new PDF, and convert that.',
        'notes.pdfLostPages': 'Some pages are damaged, or too large for the browser to draw, and are missing from the UDF. Open those pages in the original PDF and add the missing content in the UYAP editor.',
        'notes.pdfUncountedPages': 'The PDF file holds more pages than it says it has. Most PDF viewers don’t show these pages, and they are not in the UDF either. If you think the document may be incomplete, ask whoever made the PDF for a new copy.',
        'notes.pdfDamagedPages': 'Part of some pages is damaged or missing in the file and couldn’t be read; content on those pages may be missing from the UDF or wrong in it. Compare those pages with the original PDF and complete them in the UYAP editor.',
        'notes.pdfMissingText': 'Some text is missing from the UDF: its fonts in the PDF could not be opened, so it could be written neither as text nor as a picture. Open those pages in the original PDF and add the missing text in the UYAP editor.',
        'notes.pdfLostPictures': 'Some pictures in the PDF are damaged, missing from the file or too large for the browser to draw, and are not in the UDF. Compare those pages with the original PDF and add the pictures in the UYAP editor.',
        'notes.pdfFormFields': 'Some form fields have a value that the PDF’s page doesn’t show; it is only stored in the file. These values were not written into the document and are listed below. Add the ones you need in the UYAP editor.',
        'notes.pdfCoveredText': 'These pages have text covered by a box, a bar or a picture, in the same color as what it stands on, or almost fully transparent. The page doesn’t show it, so it was not written to the UDF; █ marks where dark bars are. The covered text is still inside the PDF and can be copied from it: if it has to stay hidden, don’t share the PDF itself.',
        'notes.pdfWhiteText': 'These pages have white text on the white page, which can’t be seen. It was written to the UDF in white too: it can’t be seen there either, but it is in the file and can be selected and copied. If it has to stay hidden, delete it from the UDF; if it should be read, change its color.',
        'notes.pdfCutText': 'Part of some lines doesn’t show on the page, as it is cut off at the edge of a cell or a frame. Only the part that shows was written to the UDF. If you need the whole text, ask whoever prepared the document for it.',
        'notes.pdfFadedText': 'Some text in the PDF is under a transparency mask or a pattern, is covered in part by something else, or is almost transparent itself: the page may show it faded, or not at all. It was written to the UDF as ordinary text. Compare it with the original PDF and delete what isn’t meant to be seen.',
        'notes.pdfScannedPages': 'Scanned pages, and pages that are one drawing, were written as pictures: the converter doesn’t turn writing in a picture into text, so those pages can’t be edited or searched in the UDF. If you need the text, convert the document’s Word file, or type the text in the UYAP editor.',
        'notes.pdfUnreadableText': 'Some pages were written as pictures: their text couldn’t be read, because the PDF doesn’t say which letters it is made of, draws them as shapes, or runs them at a slant. If you need the text, convert the document’s Word file.',
        'notes.pdfUnreadableLines': 'Some lines were written as pictures: the PDF doesn’t say which letters they are made of, so the line itself was kept as a picture rather than risk wrong letters. If you need the text, type those lines in the UYAP editor.',
        'notes.pdfCrossedText': 'Some text has a slanted line, an X or a scribble drawn through it, or a ring around it. Text that is clearly crossed out was written to the UDF struck through; the rest was written as ordinary text, with the drawing beside it as a picture. Compare with the original PDF which of it still counts.',
        'notes.pdfFigureText': 'Short text inside charts, stamps and drawings was not written as text: it is in the picture, with the drawing, and can’t be edited or searched in the UDF. If you need it as text, type it in the UYAP editor.',
        'notes.pdfSymbols': 'Some marks were not written: the PDF doesn’t say which characters they are (usually special symbols and bullets). Compare those pages with the original PDF.',
        'notes.pdfTinyText': 'These pages have text too small to be seen (1 point or less), or with its letters squeezed on top of each other; it was not written to the UDF. It is still inside the PDF and can be copied from it. If it belongs to the document, add it in the UYAP editor.',
        'notes.pdfBarcodes': 'Barcodes were written as pictures; the number or text they stand for is listed below. If they have to be scanned, try them on a printout of the UDF.',
        'notes.pdfTurkishLetters': 'Turkish letters and signs (such as apostrophes, quotes, dashes and €) that were wrongly encoded in the PDF were corrected; the examples show them after the arrow. Compare names, numbers and foreign words with the original PDF.',
        'notes.pdfLetterOrder': 'Some scripts, such as Hindi’s, draw letters in another order than they are written in, and the PDF doesn’t give the written order. The letters of the words in the examples may be out of order; compare them with the original PDF.',
        'notes.pdfSignature': 'This PDF carries an electronic signature. The signature was not carried over: the UDF is a new, unsigned document, and has to be signed on its own if needed.',
        'notes.pdfPageNumberWritten': 'The page number was written as the UYAP editor’s own: only the number, at the bottom of every page, in the middle, starting at 1. Any words beside it in the PDF, such as “Page”, and the total number of pages were not written, and a number that stood elsewhere, on the right or in the header, say, has moved. Check it in the UYAP editor before signing.',
        'notes.pdfPageNumbers': 'Page numbers were not written: they don’t run from 1 in order, or most pages have none, and as plain text they would be wrong once the pages shift. If you need them, add page numbers in the UYAP editor.',
        'notes.pdfRotatedText': 'Rotated text (such as approval and signature lines along the page edge), text repeated all over the background and watermarks printed across the text were not written. If you need them, add them as text in the UYAP editor.',
        'notes.pdfOverlaps': 'Text printed over other text (such as a stamp, signature details or a value added later) was written on lines of its own after the paragraph it covers. Compare its place with the original PDF.',
        'notes.pdfDrawings': 'Drawings and pictures behind or around text (such as frames, backgrounds and watermarks) and some straight lines (such as lines between rows outside a table, or separators with no room of their own) and small marks were not written; the text in them was. Compare those pages with the original PDF.',
        'notes.pdfComments': 'Notes and comments added to the PDF were not converted. Write the ones you need into the document in the UYAP editor.',
        'notes.pdfAttachments': 'Files attached inside the PDF were not carried over to the UDF. If you need them, save them from the PDF and submit them separately.',
        'notes.pdfLinks': 'Only the visible text of links was written; their addresses are listed below. If an address is needed, write it next to the text in the UYAP editor.',
        'notes.pdfHyphenation': 'Words that ended a line with a hyphen and went on in the next: those shown with an arrow were joined without it, and the others kept it. Check in the original PDF whether the hyphen belongs to the word.',
        'notes.pdfFractions': 'Fractions written one part above the other were written on the line as a/b. Compare the formulas with the original PDF.',
        'notes.pdfLineNumbers': 'The line numbers in the page margin were not written: UDF has none, and they would have ended up inside the text. Check any references to line numbers.',
        'notes.pdfLayout': 'A PDF doesn’t record paragraphs, tables or lists; the converter worked them out from where the text sits on the page. Compare the paragraphs, alignment, tables and page breaks with the original PDF. If you have the document’s Word file (.docx), converting that is more accurate.',
        'notes.pdfHeadersFooters': 'Lines and pictures at the top or bottom of the pages, apart from the text, were written once, as the header or footer; the UDF shows them on every page.',
        'notes.pdfVaryingHeaders': 'The header or footer was missing or different on some pages. In a UDF it is the same on every page, so the lines below also show on the pages listed with them.',
        'notes.pdfBlankPages': 'Empty pages at the start or end of the document were not written.',
        'notes.pdfFootnotes': 'Footnotes are not at the bottom of their pages: their text was written at the end of the document, under a line. Check the footnote numbers.',
        'notes.pdfColumns': 'Pages with columns were written as a single column: the left column, then the right one. Short notes in the margin count as a column too. Check the order of the text on those pages.',
        'notes.pdfPageSetup': 'Some pages are not A4, or are turned differently from the rest of the document. UDF uses one A4 page setup for the whole document, so lines on those pages may break differently.',
        'notes.pdfTables': 'In the PDF, some tables were narrower than the text, placed toward the middle or right of the page, had text beside them, or had tall rows. UDF tables have no position, so these were written at the left margin, before or after the text beside them, and the empty space in their rows was kept roughly, as paragraph spacing below or above the text. Check the tables’ place and width, and any rows left for a signature or stamp, in the UYAP editor.',
        'notes.pdfPicturePlacement': 'Some pictures beside text were written on lines of their own, because text doesn’t flow around pictures in UDF. Check where those pictures (such as stamps and signatures) ended up.',
        'notes.pdfVerticalText': 'Text turned sideways in table cells was written horizontally, because UDF has no vertical text. Take a look at those cells.',
        'notes.pdfDropCaps': 'Drop caps were written at normal size: UDF has none, so the letter was joined to the word it starts.',
        'notes.pdfFonts': 'Some fonts were replaced with similar ones, because the PDF doesn’t name them or they don’t suit UDF; the examples show them after the arrow.',
        'notes.pdfSubscript': 'Subscript couldn’t be kept: UDF defines no subscript, so small text set below the line (such as the 2 in H₂O) was written on the line, in the line’s size. Check it in the UYAP editor.',
        'error.icon': 'ERROR',
        'error.default': 'An error occurred',
        'error.invalidType': 'Please select a valid Word document (.docx) or PDF file (.pdf).',
        'error.parse': 'Failed to parse DOCX file. Make sure it is a valid Word document.',
        'error.corrupt': 'The Word document is damaged: its text can’t be read. Open it in Word, save it again, then choose the file again.',
        'error.embeddedOnly': 'All of this Word document’s content is embedded by another program (HTML, RTF or Word chunks), which can’t be converted directly. Open it in Word, save it again, and convert the saved file: Word turns embedded content into ordinary text.',
        'error.encrypted': 'This Word document is password-protected. Remove the password in Word (File › Info › Protect Document), save it, and choose the file again.',
        'error.legacyDoc': 'This file is an old Word 97–2003 document (.doc). Open it in Word, use “Save As” to save it as .docx, and choose the saved file.',
        'error.pdfParse': 'Failed to read the PDF file. Make sure it is a valid PDF.',
        'error.pdfCorrupt': 'The PDF file is damaged, or isn’t really a PDF. Open it in a PDF reader, save it again, then choose the file again.',
        'error.pdfEncrypted': 'This PDF is password-protected. Save a copy without the password and choose that copy.',
        'error.pdfLibrary': 'The PDF reader couldn’t be loaded. Check your internet connection, reload the page and try again. If you opened the site from files on your computer, open it through a local server to convert PDFs.',
        'error.pdfProtected': 'This PDF is protected in a way the converter can’t open, such as with a certificate or a document protection system. In the program that opens it, save an unprotected copy or print it to a PDF, then choose that copy.',
        'error.pdfTooLarge': 'This PDF is too large to convert in the browser. Split it into smaller parts, convert each one, and join the UDF files in the MERGE section below.',
        'error.otherWordFormat': 'This file is a Word template or a macro-enabled Word document. Open it in Word, use “Save As” to save it as “Word Document (.docx)”, and choose the saved file.',
        'error.otherTextFormat': 'Only Word documents (.docx) and PDF files can be converted. Open the file in Word or LibreOffice, use “Save As” to save it as .docx, and choose the saved file.',
        'error.alreadyUdf': 'This file is already a UDF: open it in the UYAP Document Editor. To make one file out of several UDF files, use the MERGE section below.',
        'error.tooLarge': 'This Word document is too large, or too damaged, to convert in the browser. Open it in Word and save it again; if that doesn’t help, compress (Picture Format › Compress Pictures) or remove large pictures and save it. Then choose the file again.',
        'error.fileChanged': 'The file has changed or moved since you chose it, or can’t be read right now. Choose the file again.',
        'error.generic': 'An error occurred during conversion. Please try again.',
        'merge.heading': 'MERGE',
        'merge.title': 'TURN UDF FILES INTO ONE',
        'merge.inputLabel': 'Add the UDF files to merge',
        'merge.text': 'Drag and drop your <strong>.udf</strong> files here',
        'merge.subtext': 'or <u>click to browse</u>; you can choose several files',
        'merge.listTitle': 'Merge order',
        'merge.listHelp': 'The files are merged in this order. The page setup, header and footer come from the first file.',
        'merge.moveUp': '{name}: move up',
        'merge.moveDown': '{name}: move down',
        'merge.remove': '{name}: remove',
        'merge.removeShort': 'Remove',
        'merge.pageBreaks': 'Start each file on a new page',
        'merge.button': 'MERGE UDF FILES →',
        'merge.needTwo': 'Add at least two UDF files to merge.',
        'merge.added': 'Files in the list: {count}.',
        'merge.moved': '{name} moved to position {position}.',
        'merge.removed': '{name} removed. Files in the list: {count}.',
        'merge.working': 'Merging the UDF files...',
        'merge.success': 'Merge complete.',
        'merge.announce': 'Merge complete. Notes: {count}.',
        'merge.output': 'Downloads as: {output}',
        'merge.filename': '{name}-merged.udf',
        'merge.download': 'DOWNLOAD MERGED UDF',
        'merge.another': 'Clear the list and start again',
        'merge.check': 'The merged file has not been checked in the UYAP Document Editor. Open it there and check it from start to end before signing.',
        'merge.notesTitle': 'Notes on this merge',
        'merge.notesFiles': 'Files:',
        'merge.notes.mergeSignatures': 'These files are electronically signed. The signatures were not carried over, because a signature is valid only for the file that was signed. Keep the signed originals; the merged file has to be signed on its own.',
        'merge.notes.mergeHeaders': 'These files’ header and footer (their text, look or page number) aren’t the same as the first file’s. A UDF has one header and one footer: the first file’s (or none, if it has none) also appear on these files’ pages, and their own were not written.',
        'merge.notes.mergeOffsets': 'These files contain special characters such as emoji. Check in the UYAP editor that the text after them in the merged file, that of the following files included, is complete and its formatting hasn’t shifted.',
        'merge.notes.mergeUnshownText': 'These files hold text that none of their pages show (such as what is left of deleted text). It was not removed: the UYAP editor doesn’t show it, but the merged file holds it too. Check that no text is missing from the document; if it could be something confidential, copy the text into a new document before you send the file.',
        'merge.notes.mergeParts': 'These files hold extra data outside the document text (such as a template’s field data), which was not carried over to the merged file.',
        'merge.notes.mergePageSetup': 'These files’ margins or page orientation differ from the first file’s. A UDF has one page setup, and the first file’s was used, so lines and pages may break differently.',
        'merge.notes.mergeFitted': 'These files’ pages are wider or higher than the first file’s. Tables and pictures that would run off the first file’s page were made smaller, and indents and tab stops narrower. Check the lines in the tables and that the pictures can still be read; if the content can’t be read at this width, send these files separately.',
        'merge.notes.mergeBackground': 'These files’ page background differs from the first file’s and was not written: a UDF has one background, and the first file’s was used.',
        'merge.notes.mergeDefaultFont': 'These files don’t say which font or size some of their text has. So that it doesn’t take the first file’s, it was written in the default font or size (Times New Roman, 11 pt, where the file defines none). Compare it with the original file in the UYAP editor.',
        'merge.error.notUdf': '“{name}” is not a UDF file. Remove it from the list; if it is a Word or PDF document, convert it to UDF in the CONVERT section above first.',
        'merge.error.damaged': '“{name}” is damaged and couldn’t be read. Remove it from the list; to merge it, open it in the UYAP Document Editor, save it again and add the saved file.',
        'merge.error.tooLarge': 'The files are too large to merge in the browser; the limit was reached at “{name}”. Try again with fewer files.',
        'merge.error.wrongType': 'Only .udf files can be merged; not added: {names}. Convert Word and PDF documents to UDF in the CONVERT section above first.',
        'merge.error.fileChanged': 'These files have changed or moved since you added them, or can’t be read right now: {names}. Remove them from the list, add them again and check their order.',
        'merge.error.generic': 'An error occurred during merging. Please try again.',
        'seal.local.label': '100% client-side',
        'seal.local.top': '100%',
        'seal.local.mid': 'LOCAL',
        'seal.local.bot': 'NO UPLOAD',
        'seal.open.label': 'Free and open source',
        'seal.open.top': 'OPEN',
        'seal.open.mid': 'FREE',
        'seal.open.bot': 'SOURCE',
        'footer.navLabel': 'Footer',
        'footer.convert': 'CONVERT',
        'footer.merge': 'MERGE',
        'footer.source': 'SOURCE',
        'footer.copyright': 'Copyright',
        'footer.license': 'MIT License.',
        'footer.smallPrint': 'This site is best viewed with browser versions 3.0 and higher.'
    }
};

// How moment params ({"dateTime": ms} or {"time": ms}) are written, in the active language
const I18N_MOMENT_FORMATS = {
    dateTime: { year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' },
    time: { hour: '2-digit', minute: '2-digit', second: '2-digit' }
};

let currentLang = I18N_DEFAULT_LANG;

function isSupportedLang(lang) {
    return Object.prototype.hasOwnProperty.call(I18N_STRINGS, lang);
}

/**
 * Look up a string in the active language
 * @param {string} key - Dictionary key
 * @param {Object} [params] - Values for {name} placeholders
 * @returns {string} The translated string, or the key itself if it is missing
 */
function t(key, params = {}) {
    const dictionary = I18N_STRINGS[currentLang];
    const text = Object.prototype.hasOwnProperty.call(dictionary, key) ? dictionary[key] : key;
    return text.replace(/\{(\w+)\}/g, (match, name) => (name in params ? formatParam(params[name]) : match));
}

/**
 * Write a placeholder value in the active language: a moment ({dateTime: ms} or {time: ms}) with
 * Intl.DateTimeFormat, a file's size ({fileSize: bytes}) with its unit, anything else as a string
 * @param {*} value
 * @returns {string}
 */
function formatParam(value) {
    if (value !== null && typeof value === 'object') {
        if (typeof value.fileSize === 'number') return formatFileSize(value.fileSize);
        for (const [style, options] of Object.entries(I18N_MOMENT_FORMATS)) {
            if (typeof value[style] === 'number') return new Intl.DateTimeFormat(currentLang, options).format(value[style]);
        }
    }
    return String(value);
}

/**
 * Pick the language: ?lang= in the URL, then a saved choice, then Turkish.
 * The browser's own language is deliberately ignored.
 * @returns {string}
 */
function detectLanguage() {
    const fromUrl = new URLSearchParams(window.location.search).get('lang');
    if (isSupportedLang(fromUrl)) return fromUrl;

    let saved = null;
    try {
        saved = window.localStorage.getItem(I18N_STORAGE_KEY);
    } catch (e) {
        // Storage can be unavailable (privacy modes, file:// in some browsers)
    }
    return isSupportedLang(saved) ? saved : I18N_DEFAULT_LANG;
}

/**
 * Show the whole page in a language
 * @param {string} lang - 'tr' or 'en'
 */
function applyLanguage(lang) {
    currentLang = isSupportedLang(lang) ? lang : I18N_DEFAULT_LANG;

    document.documentElement.lang = currentLang;
    document.title = t('meta.title');

    for (const el of document.querySelectorAll('[data-i18n]')) {
        el.textContent = t(el.dataset.i18n, el.dataset.i18nParams ? JSON.parse(el.dataset.i18nParams) : {});
    }
    for (const el of document.querySelectorAll('[data-i18n-html]')) {
        el.innerHTML = t(el.dataset.i18nHtml);
    }
    for (const el of document.querySelectorAll('[data-i18n-attr]')) {
        for (const pair of el.dataset.i18nAttr.split(';')) {
            const [attr, key] = pair.split(':').map(part => part.trim());
            if (attr && key) el.setAttribute(attr, t(key));
        }
    }
    for (const button of document.querySelectorAll('[data-set-lang]')) {
        button.setAttribute('aria-pressed', String(button.dataset.setLang === currentLang));
    }
}

/**
 * Switch language from the toggle: apply it, remember it, and keep a ?lang= in the URL in step
 * @param {string} lang - 'tr' or 'en'
 */
function setLanguage(lang) {
    if (!isSupportedLang(lang)) return;
    applyLanguage(lang);

    try {
        window.localStorage.setItem(I18N_STORAGE_KEY, lang);
    } catch (e) {
        // Not saved; the choice still holds for this visit
    }

    const url = new URL(window.location.href);
    if (url.searchParams.has('lang')) {
        url.searchParams.set('lang', lang);
        window.history.replaceState(null, '', url);
    }
}

/**
 * Show a dictionary string in an element and keep it translated on later language changes
 * @param {HTMLElement} el
 * @param {string} key - Dictionary key
 * @param {Object} [params] - Values for {name} placeholders, kept for later language changes
 */
function setTranslatedText(el, key, params) {
    el.dataset.i18n = key;
    if (params) el.dataset.i18nParams = JSON.stringify(params);
    else delete el.dataset.i18nParams;
    el.textContent = t(key, params);
}

function currentLanguage() {
    return currentLang;
}

function initI18n() {
    for (const button of document.querySelectorAll('[data-set-lang]')) {
        button.addEventListener('click', () => setLanguage(button.dataset.setLang));
    }
    applyLanguage(detectLanguage());
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initI18n);
} else {
    initI18n();
}
