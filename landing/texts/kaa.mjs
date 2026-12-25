// Karakalpak (the Latin alphabet of 2016: á ǵ ı ń ó ú, sh, c). Office buttons keep their Russian names;
// the add-in's own buttons are named in Uzbek, the language most people there use it in.
import { CMD_Z, CTRL_Z, EXCEL_NEW, MAC_CACHE, TG, WEF_EXCEL, WEF_WORD, WIN_CACHE, WIN_FILE, WIN_REMOVE, WORD_NEW, manifests, tgButton, WEF_PPT } from "./parts.mjs";

export const meta = {
  "index.html": ["Word, Excel hám PowerPoint ushın AI járdemshi: awdarma, formulalar | qalamly", "Word, Excel hám PowerPoint ishindegi AI járdemshi: tekstti awdaradı, qátelerdi dúzetedi, hújjet jazadı, formula qoyadı hám diagramma sızadı. Biypul baslań."],
  "install.html": ["Word, Excel hám PowerPoint'ke qalamly ornatıw: video qollanba", "Video qollanba: qalamly plaginin Windows, Mac hám brauzerdegi Word, Excel hám PowerPoint'ke qosıw. Túymeler rus, inglis yamasa ózbek tilinde kórsetiledi."],
  "support.html": ["qalamly'di Word, Excel hám PowerPoint'ke ornatıw — járdem", "qalamly plaginin Windows, Mac hám brauzerdegi Word, Excel hám PowerPoint'ke ornatıw: qádemli hám video qollanba, mashqalalardı sheshiw, jazılıw hám tólem."],
  "privacy.html": ["Qupıyalıq siyasatı — qalamly", "Word, Excel hám PowerPoint ushın qalamly plagininiń qupıyalıq siyasatı: qanday maǵlıwmatlar jıynaladı, ne ushın kerek hám qansha waqıt saqlanadı."],
  "terms.html": ["Paydalanıw shártleri — qalamly", "Word, Excel hám PowerPoint ushın qalamly plagininen paydalanıw shártleri: akkaunt, jazılıw, tólem hám puldı qaytarıw."],
};

export const t = {
  "in.menu": "Qollanba",
  "in.menu.d": "Ornatıw qollanbası",
  "in.nav": "Ornatıw qollanbası",
  "in.h1": "qalamly <em>ornatıw</em>: <span data-app-name>Word</span>",
  "in.lead": "Videonı kóriń hám janındaǵı qádemlerdi birim-birim tákirarlań.",
  "in.pc": "Kompyuterińiz",
  "in.ui": "<span data-app-name>Word</span> joqarısında ne jazılǵan?",
  "in.watch": "Videoda kóriw",
  "in.bit": "Word, Excel hám PowerPoint ushın AI járdemshi",
  "in.dlx": "Júklep alıw",
  "in.phone": "Ornatıw kompyuterde islenedi. Videonı bolsa usı jerde kóriwge boladı.",
  "in.soon.t": "PowerPoint jaqında",
  "in.soon.p": "Házirshe qalamly Word hám Excel ishinde isleydi. PowerPoint tayar bolǵanda qollanbası usı jerde shıǵadı.",
  "in.soon.b": "Word qollanbasın ashıw",
  "in.tips": "Basqasha shıqtı ma?",
  "in.w1.t": "Fayldı júklep alıń",
  "in.w1.d": "Bir fayl Word, Excel hám PowerPoint ushın jetedi. Brauzer sorasa, <b data-u=\"Keep\">Keep</b> túymesin basıń.",
  "in.w2.t": "Fayldı eki márte basıń",
  "in.w2.d": "<b data-u=\"Downloads\">Downloads</b> papkasın ashıń hám <b>qalamly-windows.cmd</b> faylın eki márte basıń.",
  "in.w3.t": "Kók ayna shıqsa, ruqsat beriń",
  "in.w3.d": "Aldın <b data-u=\"More info\">More info</b>, keyin <b data-u=\"Run anyway\">Run anyway</b> túymesin basıń. Ayna shıqpasa, keyingi qádemge ótiń.",
  "in.w4.t": "«Tayyor!» jazıwın kútiń",
  "in.w4.d": "Qara ayna hámmesin ózi isleydi hám Word qosımshasın ashadı. Word, Excel yamasa PowerPoint ashıq bolsa, hújjetti saqlań hám <b>2</b> sanın basıń.",
  "in.w5.t": "qalamly túymesin basıń",
  "in.w5.d": "<span data-app-name>Word</span> qosımshasın ashıń. <b>qalamly</b> túymesi <b data-u=\"Home\">Home</b> betiniń oń shetinde turadı.",
  "in.m1.t": "Fayldı júklep alıń",
  "in.m1.d": "Bul fayl tek <span data-app-name>Word</span> ushın.",
  "in.m2.t": "wef papkasın jaratıń",
  "in.m2.d": "Finder'de <b data-u=\"Go\">Go</b> → <b data-u=\"Go to Folder…\">Go to Folder…</b> basıń hám usı mánzildi qoyıń. Ashılǵan jerde <b>wef</b> atlı papka jaratıń. Ol bar bolsa, sonı ashıń.",
  "in.m3.t": "Fayldı wef papkasına kóshiriń",
  "in.m3.d": "<b data-u=\"Downloads\">Downloads</b> papkasındaǵı <b data-app-file>qalamly.xml</b> faylın kóshirip, <b>wef</b> papkasına qoyıń.",
  "in.m4.t": "<span data-app-name>Word</span> qosımshasın qayta ashıń",
  "in.m4.d": "<b>⌘ Q</b> menen tolıq jabıń hám qayta ashıń. Aynanı jabıwdıń ózi jetpeydi.",
  "in.m5.t": "qalamly túymesin basıń",
  "in.m5.d": "<b data-u=\"Insert\">Insert</b> → <b data-u=\"My Add-ins\">My Add-ins</b> ashıp, <b>qalamly</b> tańlań.",
  "in.b1.t": "Fayldı júklep alıń",
  "in.b1.d": "Bul fayl tek <span data-app-name>Word</span> ushın.",
  "in.b2.t": "Brauzerde <span data-app-name>Word</span> ashıń",
  "in.b2.d": "<a data-app-new href=\"https://word.new\" target=\"_blank\" rel=\"noopener\">word.new</a> ashıń. Keyin <b data-u=\"Home\">Home</b> → <b data-u=\"Add-ins\">Add-ins</b> → <b data-u=\"More Add-ins\">More Add-ins</b> basıń.",
  "in.b3.t": "Fayldı qosıń",
  "in.b3.d": "<b data-u=\"Manage My Add-ins\">Manage My Add-ins</b> → <b data-u=\"Upload My Add-in\">Upload My Add-in</b> → <b data-u=\"Browse…\">Browse…</b> basıń. Júklep alǵan fayldı tańlań hám <b data-u=\"Upload\">Upload</b> basıń.",
  "in.b4.t": "qalamly túymesin basıń",
  "in.b4.d": "<b data-u=\"Home\">Home</b> betinde <b>qalamly</b> payda boladı.",
  "in.q1": "Brauzer fayldı júklemedi",
  "in.a1": "Júklengenler diziminde fayl janındaǵı <b>⋯</b> basıń hám <b data-u=\"Keep\">Keep</b> tańlań.",
  "in.q2": "Kók aynada ruqsat beriw túymesi joq",
  "in.a2": "Aldın <b data-u=\"More info\">More info</b> jazıwın basıń: túyme sonnan keyin shıǵadı. Sonda da shıqpasa, kompyuterińiz bunday fayllarǵa ruqsat bermeydi. Onda joqarıdan <b>Brauzer</b> usılın tańlań.",
  "in.q3": "qalamly túymesi kórinbey atır",
  "in.a3": "Word, Excel hám PowerPoint qosımshaların tolıq jabıń hám qayta ashıń. Járdem bermese, fayldı jáne bir márte iske túsiriń.",
  "in.q4": "Mende túymeler basqasha atalǵan",
  "in.a4": "Atlar Office versiyasına qarap azmaz ózgeshe boladı, ornı bolsa birdey. Joqarıdan basqa tildi tańlap kóriń.",
  "d.nav.use": "Qalay isletiledi",
  "d.a.menu": "Menyu",
  "d.a.app": "Qosımsha",
  "d.a.yes": "Bar",
  "d.a.os": "Platforma",
  "d.a.cmp": "Aldınǵı hám keyingi halatın salıstırıw",
  "d.a.pane": "qalamly járdemshisi",
  "d.a.pages": "Betler",
  "d.f.word": ": Maqala.docx",
  "d.f.excel": ": Qárejetler.xlsx",
  "d.f.ppt": ": Prezentaciya.pptx",
  "d.soon": "Jaqında",
  "d.h1": 'Aqıllı <mark style="--i:0">AI járdemshi</mark>',
  "d.alt.h1": 'Smart <mark style="--i:0">AI assistant</mark>',
  "d.sr": " Word, Excel hám PowerPoint",
  "d.alt.sr": " for Word, Excel and PowerPoint",
  "d.pre": "",
  "d.post": "ishinde",
  "d.alt.pre": "inside",
  "d.alt.post": "",
  "d.alt.lang": "en",
  "d.sub": '<mark style="--i:1">Tekstti awdaradı</mark>, qátelerdi dúzetedi, hújjet jazadı, kesteni esaplaydı hám prezentaciya dúzedi. Ne kerek ekenin ápiwayı sóz benen jazasız, qalamly onı <mark style="--i:2">fayldıń ózinde</mark> orınlaydı.',
  "d.short": 'Ápiwayı sóz benen jazasız, <mark style="--i:1">qalamly orınlaydı</mark>.',
  "d.alt.sub": 'It <mark style="--i:1">translates</mark>, fixes mistakes, writes documents, works out your tables and builds presentations. Say what you need in plain words, and qalamly does it <mark style="--i:2">right in your file</mark>.',
  "d.note": "Biypul baslań. Word, Excel hám PowerPoint ushın",
  "d.c.name": "Atı",
  "d.c.sum": "Summa",
  "d.c.1": "Dápter",
  "d.c.2": "Ruchka",
  "d.c.3": "Qaǵaz",
  "d.c.all": "Jámi",
  "d.s.t": "Tábiyattaǵı suwdıń aylanısı",
  "d.s.p": "Tábiyattanıw, 5-klass",
  "d.use.t": "Qalay isletiledi?",
  "d.use.p": 'Arnawlı úyreniw shárt emes: <mark style="--i:0">jazıwdı bilseńiz, jeterli</mark>.',
  "d.use.1t": "1. Túymeni basıń",
  "d.use.1p": "Word, Excel yamasa PowerPoint'tegi qalamly túymesi járdemshini ashadı.",
  "d.use.ask": "Qátelerdi dúzet",
  "d.use.2t": "2. Ápiwayı sóz benen jazıń",
  "d.use.2p": "Kásiplesińizge aytqanday jazasız, arnawlı buyrıqlar kerek emes.",
  "d.use.3t": "3. Nátiyje faylda tayar",
  "d.use.3p": "Kóshirip qoyıw shárt emes. Unamasa, artqa qaytarasız.",
  "d.can.t": "Ol neler isley aladı?",
  "d.can.p": "Qatardı tańlań, túsindirmesi joqarıda shıǵadı.",
  "d.can.task": "Wazıypa",
  "d.r1": "Awdarma",
  "d.r1.d": "Tekstti yamasa ketekshelerdi 7 til arasında awdaradı: ózbek, rus, ingliz, túrk, nemis, italyan, francuz.",
  "d.r2": "Kirill ↔ Latın",
  "d.r2.d": "Ózbek tekstin kirillden latınǵa hám latınnan kirillge ótkeredi. Hámiyshe biypul.",
  "d.r3": "Imla",
  "d.r3.d": "Qátelerdi tabadı hám dúzetip beredi.",
  "d.r4": "Formatlaw",
  "d.r4.d": "Hújjetti yamasa kesteni bir basqanda tártipke keltiredi. Hámiyshe biypul.",
  "d.r5": "Tayar úlgiler",
  "d.r5.d": "Xat, shártnama, kurs jumısı yamasa keste. Temasın aytasız, tayarlap beredi.",
  "d.r6": "Tekst jazıw",
  "d.r6.d": "Tekstti dawam etedi, qısqartadı yamasa rásmiy stilge ótkeredi.",
  "d.r7": "Formulalar",
  "d.r7.d": "Neni esaplaw kerek ekenin sóz benen aytasız, formulanı ózi qoyadı.",
  "d.r8": "Diagrammalar",
  "d.r8.d": "Kesteńizden diagramma sızıp beredi.",
  "d.n19": "19",
  "d.n8": "8",
  "d.no": "joq",
  "d.ppt": "PowerPoint: akademiyalıq prezentaciya",
  "d.ba.t": "Aldın hám keyin",
  "d.ba.p": "Sızıqtı jıljıtıń: bul — qalamly tártipke keltirgen sol hújjettiń ózi.",
  "d.ba.old": "<b>esabat</b><p>2026-jıl <u>yanvr</u> ayında satıw ósti.Jańa <u>filyl</u> ashıldı,klientler sanı <u>kóbeydı</u></p><p>dápter 600000 ruchka 900000 <u>qaǵas</u> 2250000</p><p>jámi esaplanbaǵan</p>",
  "d.ba.new": "<b>ESABAT</b><p>2026-jıl yanvar ayında satıw ósti. Jańa filial ashıldı, klientler sanı kóbeydi.</p><table><tr><td>Dápter</td><td>600 000</td></tr><tr><td>Ruchka</td><td>900 000</td></tr><tr><td>Qaǵaz</td><td>2 250 000</td></tr><tr><td>Jámi</td><td>3 750 000</td></tr></table>",
  "d.ba.a": "Aldın",
  "d.ba.b": "Keyin",
  "d.in.t": "Úsh qádemde ornatıń",
  "d.in.p": '<mark style="--i:0">Bir márte ornatasız</mark>, keyin qalamly Word, Excel hám PowerPoint ishinde turadı.',
  "d.st.t": "Bir basıp qosıń",
  "d.st.p": "qalamly Microsoft dúkanınan ornatıladı hám ózi jańalanadı.",
  "d.pr.t": "Biypul baslań",
  "d.pr.p": 'AI kóbirek kerek bolsa, jazılıw alasız. Kirill ↔ Latın hám formatlaw <mark style="--i:0">hámiyshe biypul</mark>.',
  "d.pr.w.always": "Kirill ↔ Latın hám formatlaw — sheksiz",
  "d.pr.x.always": "Kirill ↔ Latın, formatlaw hám shablonlar — sheksiz",
  "d.pr.p.always": "Kirill ↔ Latın — sheksiz",
  "d.pr.week": "AI birligi — hár hápte",
  "d.pr.daily": "belgi awdarma hám imla tekseriw — hár kúni",
  "d.pr.month": "AI birligi — hár ay",
  "d.pr.w.free": "yaǵnıy ≈<b data-pr-q=\"free:1\">5</b> awdarma yamasa ≈<b data-pr-q=\"free:2\">2</b> chat sorawı",
  "d.pr.x.free": "yaǵnıy ≈<b data-pr-q=\"free:1\">5</b> formula yamasa ≈<b data-pr-q=\"free:2\">2</b> keste ámeli",
  "d.pr.p.free": "yaǵnıy ≈<b data-pr-q=\"free:5\">1</b> 12 slaydlı prezentaciya",
  "d.pr.w.basic": "yaǵnıy ≈<b data-pr-q=\"basic:2\">32</b> chat sorawı yamasa ≈<b data-pr-q=\"basic:4\">16</b> tayın hújjet",
  "d.pr.x.basic": "yaǵnıy ≈<b data-pr-q=\"basic:1\">65</b> formula yamasa ≈<b data-pr-q=\"basic:2\">32</b> keste ámeli",
  "d.pr.p.basic": "yaǵnıy ≈<b data-pr-q=\"basic:5\">13</b> 12 slaydlı prezentaciya yamasa ≈<b data-pr-q=\"basic:2\">32</b> chat sorawı",
  "d.pr.w.standard": "yaǵnıy ≈<b data-pr-q=\"standard:2\">80</b> chat sorawı yamasa ≈<b data-pr-q=\"standard:4\">40</b> tayın hújjet",
  "d.pr.x.standard": "yaǵnıy ≈<b data-pr-q=\"standard:1\">160</b> formula yamasa ≈<b data-pr-q=\"standard:2\">80</b> keste ámeli",
  "d.pr.p.standard": "yaǵnıy ≈<b data-pr-q=\"standard:5\">32</b> 12 slaydlı prezentaciya yamasa ≈<b data-pr-q=\"standard:2\">80</b> chat sorawı",
  "d.pr.w.pro": "yaǵnıy ≈<b data-pr-q=\"pro:2\">177</b> chat sorawı yamasa ≈<b data-pr-q=\"pro:4\">88</b> tayın hújjet",
  "d.pr.x.pro": "yaǵnıy ≈<b data-pr-q=\"pro:1\">355</b> formula yamasa ≈<b data-pr-q=\"pro:2\">177</b> keste ámeli",
  "d.pr.p.pro": "yaǵnıy ≈<b data-pr-q=\"pro:5\">71</b> 12 slaydlı prezentaciya yamasa ≈<b data-pr-q=\"pro:2\">177</b> chat sorawı",
  "d.pr.note": "Word, Excel hám PowerPoint jazılıwı bólek tólenedi. Barlıq tarifte barlıq imkaniyatlar ashıq, ayırması tek muǵdarında. Jazılıwdı plagin ishinde alasız: <b>Hisob → Obunalar</b>.",
  "d.q1": "Office'tiń qaysı versiyalarında isleydi?",
  "d.a1": "Word hám Excel: 2016, 2019, 2021, 2024 hám Microsoft 365. PowerPoint: Microsoft 365, Office 2024 hám brauzer. Windows, Mac hám brauzerde isleydi. Telefon hám planshette házirshe islemeydi. Plaginniń interfeysi ózbek, rus hám ingliz tillerinde.",
  "d.q2": "Júklep alınatuǵın fayl qáwipsiz be?",
  "d.a2": 'Awa. Bul programma emes, kishkene fayl: ol Word, Excel hám PowerPoint\'ke qalamly túymesin qosadı. <mark style="--i:0">Administrator huqıqı kerek emes</mark>.',
  "d.q3": "Hújjetlerim basqalarǵa kórinbey me?",
  "d.a3": 'Yaq. Serverge tek siz tańlaǵan tekst, tek ámel orınlanǵanda jiberiledi. Hújjettiń ózi serverde saqlanbaydı. Tolıǵıraq: <a href="privacy.html">qupıyalıq siyasatı</a>.',
  "d.q4": "Nátiyjeni artqa qaytarsa bola ma?",
  "d.a4": "Awa. Word'ta <kbd>Ctrl</kbd> + <kbd>Z</kbd> (Mac'ta <kbd>⌘</kbd> + <kbd>Z</kbd>) basasız. Excel'de hár bir ámeldiń qasında «Bekor qilish» túymesi bar.",
  "d.q5": "Jazılıw ushın qalay tóleymen?",
  "d.a5": "Plagin ishinde: <b>Hisob → Obunalar</b>. Puldı kartaǵa ótkeresiz hám chekti jiberesiz. Tólem tekserilgennen keyin, ádette bir neshe saatta, jazılıw qosıladı.",
  "d.q6": "Puldı qaytarıp alsa bola ma?",
  "d.a6": 'Awa. Jazılıw baslanǵannan keyin <mark style="--i:0">3 kún ishinde</mark> sorasańız hám bir aylıq AI birlikleriniń 10 procentinen azın isletken bolsańız, pul tolıq qaytarıladı. Tolıǵıraq: <a href="terms.html">paydalanıw shártleri</a>.',
  "d.q.more": 'Basqa sorawıńız bar ma? <a href="https://t.me/omadbek_egamberdiyev" target="_blank" rel="noopener">Telegram arqalı jazıń</a>.',
  "d.end": "Jazıń.<br>Qalǵanın qalamly isleydi.",
  "d.hi": "Sálem! Tapsırma beriń, usı bettiń ózinde orınlayman.",
  "d.try": "Basıp kóriń:",
  "d.do.mark": "Áhmiyetlisin belgile",
  "d.do.mark2": "Belgilerdi alıp tasla",
  "d.do.en": "Bas qatardı inglizshege awdar",
  "d.do.en2": "Qaraqalpaqshasın qaytar",
  "d.do.short": "Tekstti qısqart",
  "d.do.short2": "Tolıq tekstti qaytar",
  "dl.win": "Windows ushın júklep alıw",
  "dl.mac": "Mac'qa ornatıw",
  "dl.other": "Word, Excel hám PowerPoint'ke ornatıw",
  "dl.phone": "Kompyuterge jiberiw",
  "hx.notePhone": "qalamly kompyuterdegi Word, Excel hám PowerPoint ishinde isleydi",
  "gt.started": "1-qádem orınlandı: fayl júklenip atır. Endi 2-qádemge ótiń.",
  "gt.w1.t": "Fayldı júklep alıń",
  "gt.w1.d": "Word, Excel hám PowerPoint ushın bir fayl. Brauzer sorasa, <b>Сохранить</b> (Keep) ti basıń.",
  "gt.w1.btn": "Fayldı júklep alıw",
  "gt.w2.t": "Fayldı eki márte basıń",
  "gt.w2.d": "Windows eskertse: <b>Подробнее</b> (More info) → <b>Выполнить в любом случае</b> (Run anyway). Aynada tayar ekeni haqqında jazıw shıǵadı.",
  "gt.w3.t": "Qosımshanı qayta ashıń",
  "gt.w3.d": "Olardı tolıq jawıp, qayta ashıń. <b>Главная</b> (Home) bóliminde <b>qalamly</b> túymesi turadı.",
  "gt.m1.t": "Fayldı júklep alıń",
  "gt.m1.d": "Hár bir qosımsha ushın fayl bólek. Keregin tańlań.",
  "gt.forWord": "Word ushın",
  "gt.forExcel": "Excel ushın",
  "gt.forPpt": "PowerPoint ushın",
  "gt.m2.t": "Fayldı papkaǵa salıń",
  "gt.m2.d": "Finder'de <b>⌘ ⇧ G</b> ni basıp, mánzildi qoyıń. Fayldı <b>wef</b> papkasına taslań. Papka bolmasa, jaratıń.",
  "gt.copy": "Mánzildi kóshiriw",
  "gt.m3.t": "Qosımshanı qayta ashıń",
  "gt.m3.d": "Menyuda <b>Вставка</b> (Insert) → <b>Надстройки</b> (Add-ins) → <b>Мои надстройки</b> (My Add-ins) ti ashıp, <b>qalamly</b> di tańlań.",
  "gt.b1.t": "Fayldı júklep alıń",
  "gt.b1.d": "Hár bir qosımsha ushın fayl bólek. Keregin tańlań.",
  "gt.b2.t": "Qosımshanı brauzerde ashıń",
  "gt.b2.d": "<b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>My Add-ins</b> ti basıń.",
  "gt.b3.t": "Fayldı tańlań",
  "gt.b3.d": "<b>Manage My Add-ins</b> → <b>Upload My Add-in</b> ti basıń, júklep alınǵan fayldı tańlań hám <b>Upload</b> ti basıń.",
  "gt.f1": "Administrator huqıqı kerek emes",
  "gt.f2": "Fayl ápiwayı tekst: onı Bloknot'ta ashıp kórse boladı",
  "gt.guide": "Tolıq hám video qollanba",
  "gt.help": "Telegram arqalı járdem",
  "gt.phone.t": "Ornatıwdı kompyuterde dawam etiń",
  "gi.ss.t": "Система Windows защитила ваш компьютер",
  "gi.ss.more": "Подробнее",
  "gi.ss.run": "Выполнить в любом случае",
  "gi.home": "Главная", "gi.file": "Файл", "gi.mfile": "Файл", "gi.ins": "Вставка",
  "skip": "Tiykarǵı bólimge ótiw",
  "nav.features": "Imkaniyatlar", "nav.install": "Ornatıw", "nav.faq": "Sorawlar", "nav.pricing": "Bahalar",
  "pr.free.t": "Biypul", "pr.sum": "sum", "pr.m3": "3 ay", "pr.y1": "1 jıl", "pr.basic.t": "Baslanǵısh", "pr.standard.t": "Standart", "pr.month": "sum / ay",
  "inst.web": "Brauzer",
  "ft.support": "Járdem orayı", "ft.channel": "Telegram kanalı", "ft.privacy": "Qupıyalıq siyasatı", "ft.terms": "Paydalanıw shártleri",
  "ft.rights": "© qalamly. Barlıq huqıqlar qorǵalǵan.",
  "ft.tm": "Microsoft, Word, Excel hám PowerPoint — Microsoft Corporation'nıń tovar belgileri. qalamly Microsoft penen baylanıslı emes.",
  "doc.back": "Bas bet",
  "pv.eyebrow": "Hújjet", "pv.title": "Qupıyalıq <em>siyasatı</em>", "tm.title": "Paydalanıw <em>shártleri</em>",
  "sp.eyebrow": "Járdem", "sp.title": "Járdem <em>orayı</em>",
  "pg.toc": "Mazmunı",
  "pg.ask.t": "Juwap tappadıńız ba?",
  "pg.ask.p": "Telegram'da jazıń, ádette 24 saat ishinde juwap beremiz.",
  "pg.ask.btn": "Telegram arqalı jazıw",
  "pg.copy": "Basıń, kóshirip alınadı",
  "pg.copied": "Kóshirildi",
  "pg.f.sp": "Járdem.docx",
  "pg.f.pv": "Qupıyalıq.docx",
  "pg.f.tm": "Shártler.docx",
  "pg.d.sp": "Ornatıw, video, mashqalalardı sheshiw",
  "pg.d.pv": "Qanday maǵlıwmat saqlanadı hám ne ushın",
  "pg.d.tm": "Jazılıw, tólem hám puldı qaytarıw",
  "hero.cta": "Word, Excel hám PowerPoint'ke qosıw",
  "beta.phone": "qalamly kompyuterdegi Word, Excel hám PowerPoint ishinde isleydi, telefonǵa ornatılmaydı. Siltemeni ózińizge jiberiń hám kompyuterde ashıń — ornatıw usı jerden dawam etedi.",
  "beta.toTg": "Telegram arqalı jiberiw",
  "beta.copy": "Siltemeni kóshiriw",
  "beta.copied": "Kóshirildi",
};

export const docs = {
  "support.html": `
    <h3>Plagindi ornatıw</h3>
    <p><a class="btn btn-brand" href="install.html">Video qollanbanı ashıw</a></p>
    <p>Házirshe qalamly kishkene fayl (manifest) arqalı ornatıladı: ol Word, Excel hám PowerPoint'ke qalamly túymesin qosadı. Baǵdarlama ornatılmaydı, administrator huqıqı kerek emes.</p>
    <ol>
      <li><b>Windows:</b> <a href="qalamly-windows.cmd" download><b>qalamly-windows.cmd</b></a> faylın júklep alıń hám eki márte basıń. Bir fayl Word, Excel hám PowerPoint'ke birden qosadı. Keyin ekewin de tolıq jabıp, qayta ashıń.</li>
      <li><b>Mac:</b> Word, Excel yamasa PowerPoint ushın manifestti júklep alıń, onı <code>~/Library/Containers/com.microsoft.Word/Data/Documents/wef</code> papkasına salıń (Excel ushın <code>com.microsoft.Excel</code>) hám Word, Excel yamasa PowerPoint'ti qayta ashıń.</li>
      <li><b>Brauzer:</b> manifestti júklep alıń, <b>office.com</b> saytında Word, Excel yamasa PowerPoint'ti ashıń hám fayldı júkleń: <b>Надстройки</b> (Add-ins) → <b>Мои надстройки</b> (My Add-ins) → <b>Загрузить надстройку</b> (Upload My Add-in).</li>
    </ol>
    <p>Hár bir qádem tolıq hám video menen tómende: <a href="#manifest-kaa">fayl arqalı qosıw</a>. Lentada payda bolǵan <b>qalamly</b> túymesi paneldi ashadı.</p>
    <p>Talaplar: Word yamasa Excel 2016, 2019, 2021, 2024, Microsoft 365 yamasa brauzerdegi Word / Excel, internet baylanısı. PowerPoint ushın: Microsoft 365, Office 2024 yamasa brauzerdegi PowerPoint. Mac-ta PowerPoint faylı ${WEF_PPT} papkasına salınadı.</p>
    <p class="small">Plagin Microsoft dúkanında járiyalanǵannan keyin onı Word, Excel hám PowerPoint'tegi <b>Надстройки</b> (Add-ins) izlewinen <code>qalamly</code> dep tabıwǵa da boladı.</p>

    <h3 id="manifest-kaa">Beta: manifest faylın qolda qosıw</h3>
    <p>Plagin Microsoft dúkanında járiyalanǵansha, onı manifest faylı arqalı qosıwǵa boladı. Word, Excel hám PowerPoint ushın fayllar bólek — keregin júklep alıń:</p>
    ${manifests("Word ushın manifest", "Excel ushın manifest", "PowerPoint ushın manifest")}
    <p><b>Brauzerdegi Word, Excel yamasa PowerPoint (eń ańsat usıl)</b></p>
    <ol>
      <li>${WORD_NEW} yamasa ${EXCEL_NEW} di ashıń (yamasa <b>office.com</b> → Word / Excel → jańa fayl).</li>
      <li><b>Главная</b> (Home) → <b>Надстройки</b> (Add-ins) → <b>Другие надстройки</b> (More Add-ins) → <b>Мои надстройки</b> (My Add-ins).</li>
      <li>Oń joqarıdaǵı <b>Manage My Add-ins ▾</b> → <b>Загрузить надстройку</b> (Upload My Add-in) → <b>Browse…</b> → usı qosımshanıń manifest faylın tańlań → <b>Загрузить</b> (Upload). «Your administrator has not installed…» degen sarı jazıw qáte emes, oǵan itibar bermeń.</li>
    </ol>
    <p><b>Mac</b></p>
    <ol>
      <li>Finder'de <b>Переход → Переход к папке…</b> (Go → Go to Folder…) ti tańlap, mánzildi kirgiziń. Word ushın: ${WEF_WORD}, Excel ushın: ${WEF_EXCEL} (<code>wef</code> papkası bolmasa, onı jaratıń).</li>
      <li>Usı qosımshanıń manifest faylın papkaǵa kóshiriń.</li>
      <li>Qosımshanı qayta ashıń: <b>Вставка</b> (Insert) → <b>Надстройки</b> (Add-ins) → <b>Мои надстройки</b> (My Add-ins) bóliminde <b>qalamly</b> payda boladı.</li>
    </ol>
    <p id="video-mac-kaa" style="margin-top:14px">Mac'ta qalay isleniwin videoda kórsettik — Word, Excel yamasa PowerPoint'ti tańlań hám <b>▶</b> ni basıń.</p>
    <div class="wg" data-wg="mac"></div>
    <p><b>Windows (eń ańsat usıl — bir fayl)</b></p>
    <ol>
      <li>${WIN_FILE} faylın júklep alıń. Brauzer fayl qáwipli bolıwı múmkin dep sorawı múmkin — <b>Сохранить</b> (Keep) ti basıń.</li>
      <li>Fayldı eki márte basıń. Windows eskertse: <b>Подробнее</b> (More info) → <b>Выполнить в любом случае</b> (Run anyway). Fayl barlıq manifestlerdi júklep aladı hám plagindi Word, Excel hám PowerPoint'ke tek sizdiń paydalanıwshıńız ushın qosadı — administrator huqıqı kerek emes.</li>
      <li>Word, Excel hám PowerPoint'ti tolıq jawıp, qayta ashıń: <b>Главная</b> (Home) → <b>qalamly</b>.</li>
    </ol>
    <p class="small">Óshiriw ushın: ${WIN_REMOVE} faylın júklep alıp, eki márte basıń. Bul — ne isleytuǵını jazılǵan ápiwayı tekst, onı Bloknot'ta ashıp kóriwińizge boladı.</p>
    <details>
      <summary>Qolda qosıw (fayl islemese)</summary>
      <ol>
        <li>Kompyuterde papka jaratıń (mısalı, <code>C:\\qalam</code>), manifestti (yamasa ekewin de) oǵan kóshirip, papkaǵa ulıwma ruqsat ashıń (Свойства → Доступ → Общий доступ).</li>
        <li>Word, Excel yamasa PowerPoint'de: <b>Файл → Параметры → Центр управления безопасностью → Параметры центра управления безопасностью → Доверенные каталоги надстроек</b> (Trusted Add-in Catalogs).</li>
        <li>Papkanıń tarmaqtaǵı mánzilin kirgiziń (mısalı, <code>\\\\KOMPYUTER\\qalam</code>), <b>Добавить каталог</b> (Add catalog) tı basıń hám <b>Показывать в меню</b> (Show in Menu) belgisin qoyıń.</li>
        <li>Qosımshanı qayta ashıń: <b>Вставка</b> → <b>Мои надстройки</b> → <b>Общая папка</b> (Shared Folder) → <b>qalamly</b> → <b>Добавить</b>.</li>
      </ol>
    <p id="video-kaa" style="margin-top:14px">Windows'taǵı Word, Excel hám PowerPoint'ke qolda qosıwdı basınan aqırına shekem videoda kórsettik — Word, Excel yamasa PowerPoint'ti tańlań hám <b>▶</b> ni basıń. Dizimdegi qálegen qádemdi basıp, sol jerden kóriwińizge boladı.</p>
    <div class="wg" data-wg></div>
    </details>

    <h3>Jazılıw hám tólem</h3>
    <p>Hár bir qosımshada háptesine belgili muǵdarda biypul AI soraw beriledi. Kóbirek kerek bolsa, jazılıw alıń. Word, Excel hám PowerPoint jazılıwları bólek: bir ayǵa, úsh ayǵa yamasa bir jılǵa alıwǵa boladı, múddet uzaǵıraq bolsa arzanıraq. Tólem karta menen plagin ishinde islenedi: <b>Hisob</b> → <b>Obunalar</b>; tólem tekserilgennen keyin (ádette bir neshe saatta) jazılıw qosıladı.</p>

    <h3>Mashqalalardı sheshiw</h3>
    <ul>
      <li><b>«Shared Folder» dizimi bos.</b> «Shared Folder» tek qolda qosıw usılı ushın — fayl arqalı qosılǵan plagin lentada (<b>Главная → qalamly</b>) yamasa <b>Мои надстройки → Developer Add-ins</b> ishinde shıǵadı.</li>
      <li><b>Panel bos yamasa ashılmay atır.</b> Internetti tekseriń, qosımshanı jawıp, qayta ashıń. Járdem bermese, Office keshin tazalań: Windows — ${WIN_CACHE}, Mac — ${MAC_CACHE} (Excel ushın <code>com.microsoft.Excel</code>) papkasın óshirip, qosımshanı qayta ashıń.</li>
      <li><b>Server menen baylanıs joq.</b> Biraz kútip, «Qayta urinish» túymesin basıń. Korporativ tarmaqta plagin mánzilin firewall bloklap atırǵan bolıwı múmkin.</li>
      <li><b>Háptelik limit tamamlandı.</b> Biypul AI sorawlar dúyshembi kúni (UTC boyınsha 00:00 de) jańalanadı. Kútkińiz kelmese, usı qosımshaǵa jazılıw alıń.</li>
      <li><b>Excel'degi ózgeristi qaytarıw.</b> Plaginniń Excel'degi ózgerisleri ${CTRL_Z} menen qaytarılmaydı — chattaǵı ámeldiń qasındaǵı <b>Bekor qilish</b> túymesin basıń.</li>
      <li><b>Álipbe almastırıw bir neshe háripti nadurıs jazdı.</b> Word'ta ${CTRL_Z} (Mac'ta ${CMD_Z}) menen, Excel'de <b>Bekor qilish</b> túymesi menen qaytarıń hám bizge mısalın jiberiń — qaǵıydalardı jaqsılaymız.</li>
    </ul>

    <h3>Biz benen baylanıs</h3>
    <p>Soraw, usınıs yamasa qáte haqqında jazıń — ádette 24 saat ishinde juwap beremiz.</p>
    ${tgButton("Telegram arqalı jazıw")}`,

  "privacy.html": `
    <p class="updated">Sońǵı jańalanıw: 2026-jıl 19-dekabr</p>
    <h3>1. Biz kimbiz</h3>
    <p>Bul siyasat Microsoft Word, Excel hám PowerPoint ushın «qalamly» plaginine (keyingi orınlarda — «plagin»), onıń serverine hám usı saytqa tiyisli. Sorawlarıńız bolsa, bizge ${TG} arqalı jazıń.</p>
    <h3>2. Qanday maǵlıwmatlardı jıynaymız</h3>
    <ul>
      <li><b>Akkaunt maǵlıwmatları:</b> atı, email yamasa telefon nomeri, paroldiń xeshi (paroldiń ózi saqlanbaydı). Google yamasa Telegram arqalı kirseńiz — sol akkaunttıń identifikatorı, atıńız hám profil súwretiniń siltemesi.</li>
      <li><b>Sessiya maǵlıwmatları:</b> kiriwdi saqlap turıwshı tokenniń xeshi, brauzer túri (User-Agent) hám IP mánzil — qáwipsizlik ushın.</li>
      <li><b>Paydalanıw esabı:</b> kúnlik AI sorawlar hám tokenler sanı — tarif limitleri ushın. Sorawlardıń teksti bul esapta saqlanbaydı.</li>
      <li><b>Qurılma hám qosımsha:</b> plagin jaratqan tosınnan alınǵan qurılma identifikatorı, qosımsha (Word yamasa Excel), Office platforması hám versiyası, operaciyalıq sistema, brauzer, waqıt zonası hám onnan anıqlanǵan mámleket — pullı jazılıwdı bir qurılmaǵa baylaw, qáwipsizlik hám nasazlıqlardı dúzetiw ushın.</li>
      <li><b>Tólemler:</b> tańlanǵan qosımsha hám tarif, summa, tólem usılı, sáne hám siz júklegen tólem chegi (súwret yamasa PDF). Chekte karta nomeriniń bir bólegi, atı hám tranzakciya nomeri bolıwı múmkin; ol tólemdi tekseriw hám chektiń qayta isletiliwiniń aldın alıw ushın kerek. Kartańızdıń maǵlıwmatların bólek soramaymız hám saqlamaymız.</li>
      <li><b>Járdem xızmeti:</b> járdem bóliminde jazǵan xabarlarıńız, qosqan súwretlerińiz (mısalı, skrinshot) hám xabar jiberilgen qosımsha, platforma hám versiya.</li>
    </ul>
    <h3>3. Hújjetińizdiń teksti</h3>
    <p>Plagin hújjetti serverge ózinshe jibermeydi. Tekst tek siz AI ámelin (chat, awdarma, tekst jazıw, úlgi) iske túsirgenińizde hám tek siz tańlaǵan bólegi (belgilengen tekst yamasa «pútkil hújjet» tańlansa — hújjet teksti) jiberiledi. Qosqan fayllarıńız da tek sol soraw ushın jiberiledi.</p>
    <p>Server bul tekstti juwap tayarlaw ushın AI xızmetine beredi hám <b>hújjet mazmunın, soraw hám juwap tekstin óz bazasında saqlamaydı</b> — tek AI Chat sáwbetleri hám qurallardıń nátiyjeleri akkauntıńızdıń «Tarix» bóliminde saqlanadı (5-bólim). Kirill ↔ Latın ótkeriw hám formatlaw tolıǵı menen kompyuterińizde orınlanadı, tekst hesh qayda jiberilmeydi.</p>
    <h3>4. Úshinshi tárep xızmetleri</h3>
    <ul>
      <li><b>Anthropic (Claude)</b> — AI juwapların tayarlaydı. Oǵan tek joqarıdaǵı soraw teksti jiberiledi; cheklerdi avtomat tekseriw qosılǵan bolsa — oqıw ushın tólem chegi de. API arqalı jiberilgen maǵlıwmatlar Anthropic'tiń kommerciyalıq shártlerine muwapıq isletiledi hám modellerdi oqıtıwda paydalanılmaydı.</li>
      <li><b>Google</b> hám <b>Telegram</b> — tek siz usı usıl menen kirgenińizde, akkauntıńızdı tastıyıqlaw ushın. Telegram arqalı kirgen bolsańız, bot sizge tólem, jazılıw hám járdem xabarların jiberedi. Bottan paydalansańız, Telegram identifikatorıńız, atıńız, paydalanıwshı atıńız hám tańlaǵan tilińiz saqlanadı; bot arqalı járdemge jazǵanlarıńız basqa járdem xabarları menen birge saqlanadı; bot jańalıqlar jiberiwi múmkin (almaw ushın bottı bloklań). Jańa tólemler hám xabarlar haqqında komandamızdıń Telegram chatına qısqa tekst (akkaunt, summa, tarif) keledi — chek súwretisiz.</li>
      <li><b>Microsoft</b> — plagin Microsoft Word, Excel hám PowerPoint ishinde isleydi; olardıń óz maǵlıwmatları Microsoft siyasatına boysınadı.</li>
      <li><b>Wikimedia Commons</b> — PowerPoint'te súwret izlengende, izlew sózleri bizdiń server arqalı Wikimedia Commons'qa jiberiledi. Sizdiń IP mánzilińiz hám hújjetińiz oǵan jiberilmeydi.</li>
    </ul>
    <p>Maǵlıwmatlarıńızdı satpaymız hám reklama ushın basqalarǵa bermeymiz.</p>
    <h3>5. Cookie hám jergilikli yad</h3>
    <p>Kiriwdi saqlap turıw ushın bir qáwipsiz (httpOnly) cookie isletiledi. Plagin hám sayt tańlanǵan tildi brauzer yadında saqlaydı. Plaginniń «Tarix» bólimi (AI Chat sáwbetleri hám qurallardıń nátiyjeleri) qurılmańızda saqlanadı hám barlıq qurılmalarıńızda kóriniwi ushın onıń nusqası (súwret hám PDF fayllarsız) akkauntıńızǵa baylanıp serverde de saqlanadı. Bul nusqanı tek siz kóresiz. Sinxronlawdı «Tarix» bóliminde qálegen waqıtta óshiriwge boladı — sonda serverdegi nusqa dárhal óshiriledi hám tarix tek qurılmada qaladı. Bólek sáwbetti yamasa jazıwdı óshirseńiz, ol serverden de óshedi. Saytta analitika hám reklama trekerleri joq. Server sayttan júklep alınǵan fayllar sanın qurılma túri boyınsha (mısalı, Windows yamasa Android) sanaydı; bunda IP mánzil saqlanbaydı.</p>
    <h3>6. Qansha waqıt saqlanadı</h3>
    <p>Akkaunt maǵlıwmatları akkaunt bar waqıtta saqlanadı. Sessiyalar múddeti pitkennen keyin (30 kún) óshiriledi. Kúnlik paydalanıw esabı tarif hám qáwipsizlik ushın saqlanadı. Sinxronlanǵan tarix siz onı óshirgenshe, sinxronlawdı toqtatqansha yamasa akkaunt óshirilgenshe saqlanadı. <b>Tólem chekleri 1 jıl saqlanadı</b>, keyin avtomat óshiriledi; tólem jazıwı (summa, sáne, tarif) akkaunt bar waqıtta qaladı. Járdem xabarları hám súwretleri akkaunt óshirilgenshe saqlanadı. Qurılma almastırıw jazıwları (IP mánzil menen) 90 kúnnen keyin óshiriledi.</p>
    <h3>7. Qáwipsizlik</h3>
    <p>Barlıq baylanıs HTTPS arqalı shifrlanadı. Paroller scrypt penen xeshlenedi, kiriw tokenleri turaqlı túrde almastırılıp turadı. AI xızmetiniń jasırın giltleri tek serverde saqlanadı.</p>
    <h3>8. Sizdiń huqıqlarıńız</h3>
    <p>Maǵlıwmatlarıńızdıń nusqasın alıw, olardı dúzetiw yamasa akkauntıńızdı tolıq óshiriw ushın bizge Telegram arqalı jazıń — ótinishińizdi 30 kún ishinde orınlaymız.</p>
    <h3>9. Ózgerisler</h3>
    <p>Siyasat ózgerse, jańa redakciyası usı bette járiyalanadı hám joqarıdaǵı sáne jańalanadı.</p>`,

  "terms.html": `
    <p class="updated">Sońǵı jańalanıw: 2026-jıl 21-dekabr</p>
    <h3>1. Kelisim</h3>
    <p>Bul shártler Microsoft Word, Excel hám PowerPoint ushın «qalamly» plaginine, onıń serverine hám qalamly.uz saytına (birgelikte — «xızmet») tiyisli. Xızmetten paydalanıp, siz usı shártlerdi hám <a href="privacy.html">qupıyalıq siyasatın</a> qabıl etesiz. Razı bolmasańız, xızmetten paydalanbań.</p>
    <h3>2. Xızmet</h3>
    <p>qalamly hújjetler menen islewge járdem beredi: awdarma, Kirill ↔ Latın, AI járdemshi hám chat, úlgiler, imlanı tekseriw, formatlaw hám basqalar. AI juwapları avtomat tayarlanadı hám qáte yamasa anıq emes bolıwı múmkin. Nátiyjeni isletiwden aldın tekseriw — sizdiń juwapkershiligińiz, ásirese yuridikalıq, medicinalıq, finanslıq hám rásmiy hújjetlerde.</p>
    <h3>3. Akkaunt</h3>
    <p>AI imkaniyatları ushın akkaunt kerek. Maǵlıwmatlardı durıs kirgiziń, parolińizdi basqalarǵa bermeń. Akkauntıńız arqalı orınlanǵan ámeller ushın siz juwapkersiz. Kimdir akkauntıńızdan paydalanıp atırǵanın sezseńiz, dárhal bizge xabar beriń.</p>
    <h3>4. Tarifler, jazılıw hám tólem</h3>
    <p>Hár bir akkaunt hár bir qosımshada háptesine belgili muǵdarda biypul AI soraw aladı; jazılıw islep turǵanda biypul sorawlar qosılmaydı. Barlıq paydalanıwshılar ushın ulıwma biypul limit tamamlansa, biypul AI waqıtsha toqtatılıwı múmkin. Sorawlar AI birlik penen ólshenedi: awır soraw kútilgennen kóp resurs talap etse, qosımsha birlik alınadı. Kóbirek kerek bolsa, jazılıw satıp alıwǵa boladı. Word hám Excel bólek satıladı; ámeldegi tarifler hám bahalar plaginde hám qalamly.uz saytında kórsetilgen.</p>
    <ul>
      <li>Tólem plaginde kórsetilgen kartaǵa (HUMO, UZCARD, VISA) pul ótkeriw hám chekti plaginge júklew arqalı islenedi. Jazılıw komandamız tólemdi tekserip, tastıyıqlaǵannan keyin baslanadı.</li>
      <li>Jazılıw bir ayǵa, úsh ayǵa yamasa bir jılǵa beriledi hám ózinen ózi uzaytılmaydı: dawam etiw ushın qayta tóleysiz. Jazılıw islep turǵanda tóleseńiz, tólengen múddet hám onıń AI birlikleri qosıladı.</li>
      <li>Jazılıw belgili muǵdarda AI birlik beredi; úsh aylıq hám jıllıq tólemde olardıń hámmesi birden beriledi. Jazılıw tamamlanǵanda isletilmegen birlikler de kúyedi.</li>
      <li>Pullı jazılıw bir waqıtta bir qurılmada isleydi. Jańa qurılmadan kirseńiz, eskisin óshiriw usınıladı; bunday almastırıwlar sanı sheklengen.</li>
      <li>Tólemdi tastıyıqlaw múmkin bolmasa (summa sáykes kelmese, chek aldın isletilgen bolsa h.t.b.), ol biykar etiledi hám jazılıw baslanbaydı.</li>
      <li>Tarifler, bahalar hám limitler ózgeriwi múmkin; ózgeris keyingi tólemnen baslap qollanıladı hám tólengen múddetke tásir etpeydi.</li>
    </ul>
    <p><b>Puldı qaytarıw.</b> Ótinish <a href="support.html">járdem beti</a> arqalı jiberiledi.</p>
    <ul>
      <li>Jazılıw baslanǵannan keyin 3 kún ishinde sorasańız hám usı tarifte bir ayǵa berilgen AI birlikleriniń 10 procentinen azı isletilgen bolsa, pul tolıq qaytarıladı.</li>
      <li>Bir tólem eki márte ótip ketse yamasa tólem tastıyıqlanıp, jazılıw qosılmasa, pul hámiyshe qaytarıladı.</li>
      <li>Basqa jaǵdaylarda, sonıń ishinde 3 kúnnen keyin yamasa bir aylıq birliklerdiń 10 procentinen kóbi isletilgennen keyin, nızamda basqasha belgilenbegen bolsa, tólengen múddettiń pulı qaytarılmaydı.</li>
      <li>Qaytarıw maqullansa, jazılıw dárhal toqtatıladı hám pul tólem islengen kartaǵa 5 jumıs kúni ishinde ótkeriledi.</li>
    </ul>
    <h3>5. Qadaǵan etilgen paydalanıw</h3>
    <ul>
      <li>nızamǵa qarsı, zıyanlı, kemsitiwshi yamasa basqalardıń huqıqların buzıwshı tekst jaratıw;</li>
      <li>limitlerdi aylanıp ótiw, xızmetke ǵalaba avtomat sorawlar jiberiw;</li>
      <li>serverge ruqsatsız kiriw, onıń jumısın buzıw yamasa biziń ruqsatımızsız qáwipsizligin tekserip kóriw;</li>
      <li>xızmetti qayta satıw yamasa onı basqa at penen usınıw.</li>
    </ul>
    <h3>6. Sizdiń kontentińiz</h3>
    <p>Hújjetlerińiz hám AI járdeminde jaratılǵan tekstler sizge tiyisli. Siz jibergen tekstti tek sorawıńızdı orınlaw ushın isletemiz; onıń qalay isletiletuǵını hám «Tarix» bóliminde ne saqlanatuǵını <a href="privacy.html">qupıyalıq siyasatında</a> jazılǵan. Jiberip atırǵan tekstińizge huqıqıńız bolıwı kerek.</p>
    <h3>7. Intellektual múlk</h3>
    <p>«qalamly» atı, logotipi, dizaynı hám programmalıq kodı bizge tiyisli. Microsoft, Word, Excel hám PowerPoint — Microsoft korporaciyasınıń tovar belgileri; qalamly Microsoft penen baylanıslı emes hám ol tárepinen maqullanbaǵan.</p>
    <h3>8. Úshinshi tárep xızmetleri</h3>
    <p>Plagin Microsoft Office ishinde isleydi hám AI juwapları ushın Anthropic (Claude) xızmetinen paydalanadı. Olardıń jumısı hám qoljetimliligi ushın biz juwap bermeymiz.</p>
    <h3>9. Kepillikler hám juwapkershilik</h3>
    <p>Xızmet «qanday bolsa, solay» usınıladı: biz onıń úzliksiz, qátesiz islewine yamasa belgili bir maqsetke sáykes keliwine kepillik bermeymiz. Nızam ruqsat bergen shegarada biz xızmetten paydalanıw nátiyjesinde kelip shıqqan qıya zıyan, maǵlıwmatlardıń joǵalıwı yamasa alınbay qalǵan payda ushın juwapker emespiz. Áhmiyetli hújjetlerdiń rezerv nusqasın saqlań — plagin ámellerin Word'ta ${CTRL_Z} menen, Excel'de bolsa plagindegi <b>Bekor qilish</b> túymesi menen qaytarıwǵa boladı.</p>
    <h3>10. Paydalanıwdı toqtatıw</h3>
    <p>Siz xızmetten paydalanıwdı qálegen waqıtta toqtatıwıńız hám akkauntıńızdı óshiriwdi sorawıńız múmkin. Usı shártler buzılsa, biz akkaunttı waqıtsha yamasa pútkilley bloklawımız múmkin.</p>
    <h3>11. Ózgerisler</h3>
    <p>Shártlerdi jańalawımız múmkin; jańa redakciyası usı bette sánesi menen járiyalanadı. Áhmiyetli ózgerisler haqqında plaginde yamasa Telegram kanalında aldınnan xabar beremiz. Ózgeristen keyin xızmetten paydalanıwdı dawam etseńiz, jańa shártlerdi qabıl etken bolasız.</p>
    <h3>12. Nızam hám baylanıs</h3>
    <p>Bul shártlerge Ózbekstan Respublikasınıń nızamshılıǵı qollanıladı. Sorawlar hám múrájatlar boyınsha ${TG} arqalı jazıń.</p>`,
};
