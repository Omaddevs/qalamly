/* Video guide on the support page: an animated walkthrough of adding qalamly to desktop Word or
   Excel on Windows through a shared folder (download → C:\qalam → share → Trusted Add-in Catalogs
   → Shared Folder → Add). Every scene is plain HTML on an 800×500 "screen" plus a list of steps
   the cursor plays; the timeline runs on requestAnimationFrame, so pause and seeking are exact.
   Mounts on each [data-wg] and takes its language from the nearest [lang]. */
(() => {
  "use strict";
  const NET = "\\\\DESKTOP-PC\\qalam";
  const STOP = Symbol("stop");

  const TX = {
    uz: {
      title: "Video qoʻllanma", sub: "Windows · umumiy papka orqali",
      play: "Boshlash", pause: "Pauza", fs: "Toʻliq ekran",
      ready: "✓ Tayyor!", copied: "✓ Nusxalandi",
      hello: "Salom! Men qalamly. Matn yozish, tarjima va tekshirishda yordam beraman.",
      chips: ["Xat yozish", "Lotinga oʻgʻirish", "Imloni tekshirish"], ask: "Savol yozing…",
      gh: ["Mahsulot", "Soni", "Narxi", "Jami"], goods: ["Daftar", "Ruchka", "Qalam", "Papka", "Kitob"],
      ptitle: "Yordam markazi — qalamly", betaH: "Beta: manifest faylini qoʻlda qoʻshish",
      betaP: "Word, Excel va PowerPoint uchun fayllar alohida — keraklisini yuklab oling:",
      btn: { word: "Word uchun manifest", excel: "Excel uchun manifest", ppt: "PowerPoint uchun manifest" },
      note: "Kompyuteringiz nomi boshqacha boʻladi — <b>Share</b> oynasida koʻrsatilgan manzilni ishlating. Word, Excel va PowerPoint uchun bitta papka yetadi: hamma manifestlarni unga qoʻying va katalogni har bir ilovada bir marta qoʻshing.",
      steps: [
        ["Manifestni yuklab olish", "Saytdagi <b>{btn}</b> tugmasini bosing — <code>{file}</code> fayli <b>Yuklanmalar</b> (Downloads) papkasiga tushadi."],
        ["C diskda papka ochish", "Fayl boshqaruvchisini oching (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Boʻsh joyda oʻng tugma → <b>New</b> → <b>Folder</b>, nomiga <code>qalam</code> deb yozing."],
        ["Manifestni papkaga koʻchirish", "<b>Downloads</b> dagi <code>{file}</code> faylida oʻng tugma → <b>Copy</b>. Keyin <code>C:\\qalam</code> papkasini ochib, oʻng tugma → <b>Paste</b>."],
        ["Papkani tarmoqda ulashish", "<code>qalam</code> papkasida oʻng tugma → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Chiqqan manzilni (<code>" + NET + "</code>) <b>copy</b> bilan nusxalang → <b>Done</b>."],
        ["{app} parametrlari", "{app}'ni oching: <b>File</b> (Fayl) → pastdagi <b>Options</b> (Parametrlar)."],
        ["Ishonch markazi", "Chapdagi roʻyxatdan <b>Trust Center</b> (Ishonch markazi) → <b>Trust Center Settings…</b> tugmasi."],
        ["Katalogni qoʻshish", "<b>Trusted Add-in Catalogs</b> → <b>Catalog Url</b> maydoniga manzilni qoʻying (<b>Ctrl + V</b>) → <b>Add catalog</b> → <b>Show in Menu</b> belgisini qoʻying → <b>OK</b>."],
        ["qalamly'ni qoʻshish", "{app}'ni toʻliq yopib, qayta oching: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Tayyor!", "Lentada <b>qalamly</b> tugmasi paydo boʻldi — uni bosing, panel ochiladi. Endi qalamly'dan foydalanishingiz mumkin."],
      ],
    },
    kaa: {
      title: "Video qollanba", sub: "Windows · ulıwma papka arqalı",
      play: "Baslaw", pause: "Pauza", fs: "Tolıq ekran",
      ready: "✓ Tayar!", copied: "✓ Kóshirildi",
      hello: "Sálem! Men qalamly. Tekst jazıw, awdarıw hám tekseriwde járdem beremen.",
      chips: ["Xat jazıw", "Latınǵa ótkeriw", "Imlanı tekseriw"], ask: "Soraw jazıń…",
      gh: ["Ónim", "Sanı", "Bahası", "Jámi"], goods: ["Dápter", "Ruchka", "Qálem", "Papka", "Kitap"],
      ptitle: "Járdem orayı — qalamly", betaH: "Beta: manifest faylın qolda qosıw",
      betaP: "Word, Excel hám PowerPoint ushın fayllar bólek — keregin júklep alıń:",
      btn: { word: "Word ushın manifest", excel: "Excel ushın manifest", ppt: "PowerPoint ushın manifest" },
      note: "Kompyuterińizdiń atı basqasha boladı — <b>Share</b> aynasında kórsetilgen mánzildi isletiń. Word, Excel hám PowerPoint ushın bir papka jeterli: barlıq manifestlerdi oǵan salıń hám katalogtı hár bir qosımshada bir márte qosıń.",
      steps: [
        ["Manifestti júklep alıw", "Sayttaǵı <b>{btn}</b> túymesin basıń — <code>{file}</code> faylı <b>Загрузки</b> (Downloads) papkasına túsedi."],
        ["C diskte papka ashıw", "Provodnikti ashıń (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Bos jerde oń túyme → <b>New</b> → <b>Folder</b>, atına <code>qalam</code> dep jazıń."],
        ["Manifestti papkaǵa kóshiriw", "<b>Downloads</b> papkasındaǵı <code>{file}</code> faylında oń túyme → <b>Copy</b>. Keyin <code>C:\\qalam</code> papkasın ashıp, oń túyme → <b>Paste</b>."],
        ["Papkaǵa ulıwma ruqsat ashıw", "<code>qalam</code> papkasında oń túyme → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Shıqqan mánzildi (<code>" + NET + "</code>) <b>copy</b> menen kóshiriń → <b>Done</b>."],
        ["{app} parametrleri", "{app} qosımshasın ashıń: <b>File</b> (Файл) → tómendegi <b>Options</b> (Параметры)."],
        ["Qáwipsizlik orayı", "Shep táreptegi dizimnen <b>Trust Center</b> → <b>Trust Center Settings…</b> túymesi."],
        ["Katalogtı qosıw", "<b>Trusted Add-in Catalogs</b> → <b>Catalog Url</b> maydanına mánzildi qoyıń (<b>Ctrl + V</b>) → <b>Add catalog</b> → <b>Show in Menu</b> belgisin qoyıń → <b>OK</b>."],
        ["qalamly'di qosıw", "{app} qosımshasın tolıq jawıp, qayta ashıń: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Tayar!", "Lentada <b>qalamly</b> túymesi payda boldı — onı basıń, panel ashıladı. Endi paydalanıwıńızǵa boladı."],
      ],
    },
    kk: {
      title: "Бейненұсқаулық", sub: "Windows · ортақ қалта арқылы",
      play: "Көру", pause: "Кідірту", fs: "Толық экран",
      ready: "✓ Дайын!", copied: "✓ Көшірілді",
      hello: "Сәлем! Мен qalamly. Мәтін жазуға, аударуға және тексеруге көмектесемін.",
      chips: ["Хат жазу", "Латынға ауыстыру", "Емлені тексеру"], ask: "Сұрақ жазыңыз…",
      gh: ["Тауар", "Саны", "Бағасы", "Барлығы"], goods: ["Дәптер", "Қалам", "Қарындаш", "Папка", "Кітап"],
      ptitle: "Көмек орталығы — qalamly", betaH: "Бета: манифест файлын қолмен қосу",
      betaP: "Word, Excel және PowerPoint файлдары бөлек — керегін жүктеп алыңыз:",
      btn: { word: "Word манифесі", excel: "Excel манифесі", ppt: "PowerPoint манифесі" },
      note: "Компьютеріңіздің аты басқаша болады — <b>Share</b> терезесінде көрсетілген жолды пайдаланыңыз. Word, Excel және PowerPoint-ке бір қалта жеткілікті: барлық манифестерді соған салып, каталогты әр қолданбада бір рет қосыңыз.",
      steps: [
        ["Манифесті жүктеп алу", "Сайттағы <b>{btn}</b> батырмасын басыңыз — <code>{file}</code> файлы <b>Загрузки</b> (Downloads) қалтасына түседі."],
        ["C дискісінде қалта жасау", "Проводникті ашыңыз (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Бос жерде тінтуірдің оң жағын басыңыз → <b>New</b> → <b>Folder</b>, атын <code>qalam</code> деп қойыңыз."],
        ["Манифесті қалтаға көшіру", "<b>Downloads</b> ішіндегі <code>{file}</code> файлын оң жақпен басыңыз → <b>Copy</b>. Содан кейін <code>C:\\qalam</code> қалтасын ашып, оң жақпен басыңыз → <b>Paste</b>."],
        ["Ортақ қолжетімділік ашу", "<code>qalam</code> қалтасын оң жақпен басыңыз → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Шыққан жолды (<code>" + NET + "</code>) <b>copy</b> арқылы көшіріңіз → <b>Done</b>."],
        ["{app} параметрлері", "{app} қолданбасын ашыңыз: <b>File</b> (Файл) → төмендегі <b>Options</b> (Параметры)."],
        ["Қауіпсіздікті басқару орталығы", "Сол жақтағы тізімнен <b>Trust Center</b> → <b>Trust Center Settings…</b> батырмасы."],
        ["Каталогты қосу", "<b>Trusted Add-in Catalogs</b> → <b>Catalog Url</b> өрісіне жолды қойыңыз (<b>Ctrl + V</b>) → <b>Add catalog</b> → <b>Show in Menu</b> белгісін қойыңыз → <b>OK</b>."],
        ["qalamly-ды қосу", "{app} қолданбасын толық жауып, қайта ашыңыз: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Дайын!", "Таспада <b>qalamly</b> батырмасы пайда болды — оны бассаңыз, панель ашылады. Енді жұмыс істей беруге болады."],
      ],
    },
    ky: {
      title: "Видео нускама", sub: "Windows · жалпы папка аркылуу",
      play: "Көрүү", pause: "Тыным", fs: "Толук экран",
      ready: "✓ Даяр!", copied: "✓ Көчүрүлдү",
      hello: "Салам! Мен qalamly. Текст жазууга, которууга жана текшерүүгө жардам берем.",
      chips: ["Кат жазуу", "Латынга өткөрүү", "Орфографияны текшерүү"], ask: "Суроо жазыңыз…",
      gh: ["Товар", "Саны", "Баасы", "Жалпы"], goods: ["Дептер", "Калем", "Карандаш", "Папка", "Китеп"],
      ptitle: "Жардам борбору — qalamly", betaH: "Бета: манифест файлын кол менен кошуу",
      betaP: "Word, Excel жана PowerPoint'тин файлдары өзүнчө — керектүүсүн жүктөп алыңыз:",
      btn: { word: "Word үчүн манифест", excel: "Excel үчүн манифест", ppt: "PowerPoint үчүн манифест" },
      note: "Компьютериңиздин аты башкача болот — <b>Share</b> терезесинде көрсөтүлгөн жолду колдонуңуз. Word, Excel жана PowerPoint үчүн бир папка жетиштүү: бардык манифесттерди ага салып, каталогду ар бир колдонмодо бир жолу кошуңуз.",
      steps: [
        ["Манифестти жүктөп алуу", "Сайттагы <b>{btn}</b> баскычын басыңыз — <code>{file}</code> файлы <b>Загрузки</b> (Downloads) папкасына түшөт."],
        ["C дискинде папка түзүү", "Проводникти ачыңыз (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Бош жерде чычкандын оң баскычын басыңыз → <b>New</b> → <b>Folder</b>, атын <code>qalam</code> деп коюңуз."],
        ["Манифестти папкага көчүрүү", "<b>Downloads</b> ичиндеги <code>{file}</code> файлын оң баскыч менен басыңыз → <b>Copy</b>. Андан кийин <code>C:\\qalam</code> папкасын ачып, оң баскычты басыңыз → <b>Paste</b>."],
        ["Папканы жалпыга ачуу", "<code>qalam</code> папкасын оң баскыч менен басыңыз → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Чыккан жолду (<code>" + NET + "</code>) <b>copy</b> менен көчүрүңүз → <b>Done</b>."],
        ["{app} параметрлери", "{app} колдонмосун ачыңыз: <b>File</b> (Файл) → ылдыйдагы <b>Options</b> (Параметры)."],
        ["Коопсуздукту башкаруу борбору", "Сол жактагы тизмеден <b>Trust Center</b> → <b>Trust Center Settings…</b> баскычы."],
        ["Каталогду кошуу", "<b>Trusted Add-in Catalogs</b> → <b>Catalog Url</b> талаасына жолду коюңуз (<b>Ctrl + V</b>) → <b>Add catalog</b> → <b>Show in Menu</b> белгисин коюңуз → <b>OK</b>."],
        ["qalamly'ни кошуу", "{app} колдонмосун толук жаап, кайра ачыңыз: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Даяр!", "Лентада <b>qalamly</b> баскычы пайда болду — аны бассаңыз, панель ачылат. Эми иштей берсеңиз болот."],
      ],
    },
    tg: {
      title: "Дастури видеоӣ", sub: "Windows · тавассути папкаи умумӣ",
      play: "Тамошо", pause: "Таваққуф", fs: "Экрани пурра",
      ready: "✓ Тайёр!", copied: "✓ Нусха шуд",
      hello: "Салом! Ман qalamly. Дар навиштан, тарҷума ва тафтиши матн ёрӣ медиҳам.",
      chips: ["Навиштани мактуб", "Ба лотинӣ", "Тафтиши имло"], ask: "Савол нависед…",
      gh: ["Мол", "Миқдор", "Нарх", "Ҳамагӣ"], goods: ["Дафтар", "Ручка", "Қалам", "Папка", "Китоб"],
      ptitle: "Маркази кӯмак — qalamly", betaH: "Бета: бо даст илова кардани файли манифест",
      betaP: "Файлҳои Word, Excel ва PowerPoint алоҳидаанд — кадомаш лозим бошад, боргирӣ кунед:",
      btn: { word: "Манифест барои Word", excel: "Манифест барои Excel", ppt: "Манифест барои PowerPoint" },
      note: "Номи компютери шумо дигар мешавад — суроғаеро истифода баред, ки дар тирезаи <b>Share</b> нишон дода шудааст. Барои Word, Excel ва PowerPoint як папка кифоя аст: ҳамаи манифестҳоро ба он гузоред ва каталогро дар ҳар барнома як бор илова кунед.",
      steps: [
        ["Боргирии манифест", "Дар сайт тугмаи <b>{btn}</b>-ро пахш кунед — файли <code>{file}</code> ба папкаи <b>Загрузки</b> (Downloads) меафтад."],
        ["Сохтани папка дар диски C", "Проводникро кушоед (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Дар ҷои холӣ тугмаи рости мушро пахш кунед → <b>New</b> → <b>Folder</b>, номашро <code>qalam</code> гузоред."],
        ["Нусхаи манифест ба папка", "Дар <b>Downloads</b> файли <code>{file}</code>-ро бо тугмаи рост пахш кунед → <b>Copy</b>. Баъд папкаи <code>C:\\qalam</code>-ро кушода, тугмаи ростро пахш кунед → <b>Paste</b>."],
        ["Кушодани дастрасии умумӣ", "Папкаи <code>qalam</code>-ро бо тугмаи рост пахш кунед → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Суроғаи баромадаро (<code>" + NET + "</code>) бо <b>copy</b> нусха кунед → <b>Done</b>."],
        ["Параметрҳои {app}", "{app}-ро кушоед: <b>File</b> (Файл) → дар поён <b>Options</b> (Параметры)."],
        ["Маркази идораи бехатарӣ", "Аз рӯйхати тарафи чап <b>Trust Center</b> → тугмаи <b>Trust Center Settings…</b>"],
        ["Илова кардани каталог", "<b>Trusted Add-in Catalogs</b> → ба майдони <b>Catalog Url</b> суроғаро гузоред (<b>Ctrl + V</b>) → <b>Add catalog</b> → дар <b>Show in Menu</b> қайд гузоред → <b>OK</b>."],
        ["Илова кардани qalamly", "{app}-ро пурра пӯшида, аз нав кушоед: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Тайёр!", "Дар лента тугмаи <b>qalamly</b> пайдо шуд — онро пахш кунед, панел кушода мешавад. Акнун кор кардан мумкин."],
      ],
    },
    ru: {
      title: "Видеоинструкция", sub: "Windows · через общую папку",
      play: "Смотреть", pause: "Пауза", fs: "Во весь экран",
      ready: "✓ Готово!", copied: "✓ Скопировано",
      hello: "Привет! Я qalamly. Помогу написать, перевести и проверить текст.",
      chips: ["Написать письмо", "В латиницу", "Проверить орфографию"], ask: "Задайте вопрос…",
      gh: ["Товар", "Кол-во", "Цена", "Сумма"], goods: ["Тетрадь", "Ручка", "Карандаш", "Папка", "Книга"],
      ptitle: "Центр помощи — qalamly", betaH: "Бета: добавление файла манифеста вручную",
      betaP: "Для Word, Excel и PowerPoint файлы разные — скачайте нужный:",
      btn: { word: "Манифест для Word", excel: "Манифест для Excel", ppt: "Манифест для PowerPoint" },
      note: "Имя вашего компьютера будет другим — используйте путь из окна <b>Share</b>. Для Word, Excel и PowerPoint хватит одной папки: положите в неё все манифесты и добавьте каталог в каждом приложении один раз.",
      steps: [
        ["Скачиваем манифест", "Нажмите на сайте <b>{btn}</b> — файл <code>{file}</code> попадёт в папку <b>Загрузки</b> (Downloads)."],
        ["Папка на диске C", "Откройте Проводник (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Правый клик по пустому месту → <b>New</b> → <b>Folder</b>, назовите её <code>qalam</code>."],
        ["Копируем манифест в папку", "В <b>Downloads</b> правый клик по <code>{file}</code> → <b>Copy</b>. Откройте <code>C:\\qalam</code>, правый клик → <b>Paste</b>."],
        ["Открываем общий доступ", "Правый клик по папке <code>qalam</code> → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Скопируйте путь (<code>" + NET + "</code>) ссылкой <b>copy</b> → <b>Done</b>."],
        ["Параметры {app}", "Откройте {app}: <b>File</b> (Файл) → внизу <b>Options</b> (Параметры)."],
        ["Центр управления безопасностью", "Слева <b>Trust Center</b> → кнопка <b>Trust Center Settings…</b>"],
        ["Добавляем каталог", "<b>Trusted Add-in Catalogs</b> → вставьте путь в поле <b>Catalog Url</b> (<b>Ctrl + V</b>) → <b>Add catalog</b> → отметьте <b>Show in Menu</b> → <b>OK</b>."],
        ["Добавляем qalamly", "Полностью закройте и снова откройте {app}: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Готово!", "На ленте появилась кнопка <b>qalamly</b> — нажмите её, и откроется панель. Можно работать."],
      ],
    },
    en: {
      title: "Video guide", sub: "Windows · through a shared folder",
      play: "Play", pause: "Pause", fs: "Full screen",
      ready: "✓ Done!", copied: "✓ Copied",
      hello: "Hi! I'm qalamly. I help you write, translate and check your text.",
      chips: ["Write a letter", "To Latin", "Check spelling"], ask: "Ask anything…",
      gh: ["Item", "Qty", "Price", "Total"], goods: ["Notebook", "Pen", "Pencil", "Folder", "Book"],
      ptitle: "Help center — qalamly", betaH: "Beta: adding the manifest file by hand",
      betaP: "Word, Excel and PowerPoint have separate files — download the one you need:",
      btn: { word: "Manifest for Word", excel: "Manifest for Excel", ppt: "Manifest for PowerPoint" },
      note: "Your computer's name will differ — use the path the <b>Share</b> window shows. One folder is enough for Word, Excel and PowerPoint: put all the manifests in it and add the catalog once in each app.",
      steps: [
        ["Download the manifest", "Click <b>{btn}</b> on the site — <code>{file}</code> lands in your <b>Downloads</b> folder."],
        ["A folder on drive C", "Open File Explorer (<b>Win + E</b>): <b>This PC</b> → <b>Local Disk (C:)</b>. Right-click an empty spot → <b>New</b> → <b>Folder</b> and name it <code>qalam</code>."],
        ["Copy the manifest in", "In <b>Downloads</b>, right-click <code>{file}</code> → <b>Copy</b>. Open <code>C:\\qalam</code>, right-click → <b>Paste</b>."],
        ["Share the folder", "Right-click the <code>qalam</code> folder → <b>Properties</b> → <b>Sharing</b> → <b>Share…</b> → <b>Share</b>. Copy the path (<code>" + NET + "</code>) with <b>copy</b> → <b>Done</b>."],
        ["{app} options", "Open {app}: <b>File</b> → <b>Options</b> at the bottom."],
        ["Trust Center", "On the left choose <b>Trust Center</b> → <b>Trust Center Settings…</b>"],
        ["Add the catalog", "<b>Trusted Add-in Catalogs</b> → paste the path into <b>Catalog Url</b> (<b>Ctrl + V</b>) → <b>Add catalog</b> → tick <b>Show in Menu</b> → <b>OK</b>."],
        ["Add qalamly", "Close {app} completely and open it again: <b>Home</b> → <b>Add-ins</b> → <b>More Add-ins</b> → <b>SHARED FOLDER</b> → <b>qalamly</b> → <b>Add</b>."],
        ["Done!", "The <b>qalamly</b> button is on the ribbon — click it and the pane opens. You're all set."],
      ],
    },
  };

  const MX = {
    uz: {
      sub: "Mac · wef papkasi orqali",
      note: "<code>wef</code> papkasi har bir ilova uchun alohida: Word uchun <code>com.microsoft.Word</code>, Excel uchun <code>com.microsoft.Excel</code>, PowerPoint uchun <code>com.microsoft.Powerpoint</code> ichida. <b>Library</b> papkasi Finder'da yashirin, shuning uchun unga <b>Go to Folder</b> orqali kiring.",
      steps: [
        ["Manifestni yuklab olish", "Saytdagi <b>{btn}</b> tugmasini bosing — <code>{file}</code> fayli <b>Downloads</b> (Yuklanmalar) papkasiga tushadi."],
        ["wef papkasini yaratish", "Finder'da <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) ni tanlang va <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code> ni kiriting. Boʻsh joyda oʻng tugma → <b>New Folder</b>, nomiga <code>wef</code> deb yozing va oching. (<code>wef</code> bor boʻlsa, shunchaki oching.)"],
        ["Manifestni wef'ga koʻchirish", "<b>Downloads</b> dagi <code>{file}</code> faylida oʻng tugma → <b>Copy</b>. <b>‹</b> bilan orqaga qayting va <code>wef</code> ichida oʻng tugma → <b>Paste Item</b>."],
        ["{app}'ni qayta ochish", "{app}'ni toʻliq yoping (<b>⌘Q</b>) va Dock'dan qayta oching."],
        ["qalamly'ni ochish", "<b>Insert</b> (Qoʻshish) → <b>My Add-ins ▾</b> → <b>Developer Add-ins</b> ostidagi <b>qalamly</b> ni bosing."],
        ["Tayyor!", "qalamly paneli ochildi — endi undan foydalanishingiz mumkin."],
      ],
    },
    kaa: {
      sub: "Mac · wef papkası arqalı",
      note: "<code>wef</code> papkası hár bir qosımsha ushın bólek: Word ushın <code>com.microsoft.Word</code>, Excel ushın <code>com.microsoft.Excel</code>, PowerPoint ushın <code>com.microsoft.Powerpoint</code> ishinde. <b>Library</b> papkası Finder'de jasırın, sonlıqtan oǵan <b>Go to Folder</b> arqalı kiriń.",
      steps: [
        ["Manifestti júklep alıw", "Sayttaǵı <b>{btn}</b> túymesin basıń — <code>{file}</code> faylı <b>Downloads</b> (Загрузки) papkasına túsedi."],
        ["wef papkasın jaratıw", "Finder'de <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) ti tańlap, <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code> mánzilin kirgiziń. Bos jerde oń túyme → <b>New Folder</b>, atına <code>wef</code> dep jazıń hám ashıń. (<code>wef</code> bar bolsa, onı ashıwıńız jeterli.)"],
        ["Manifestti wef'ke kóshiriw", "<b>Downloads</b> papkasındaǵı <code>{file}</code> faylında oń túyme → <b>Copy</b>. <b>‹</b> menen artqa qaytıń hám <code>wef</code> ishinde oń túyme → <b>Paste Item</b>."],
        ["{app}: qayta ashıw", "{app} qosımshasın tolıq jawıń (<b>⌘Q</b>) hám Dock'tan qayta ashıń."],
        ["qalamly'di ashıw", "<b>Insert</b> (Вставка) → <b>My Add-ins ▾</b> → <b>Developer Add-ins</b> bólimindegi <b>qalamly</b> di basıń."],
        ["Tayar!", "qalamly paneli ashıldı — endi paydalanıwıńızǵa boladı."],
      ],
    },
    kk: {
      sub: "Mac · wef қалтасы арқылы",
      note: "<code>wef</code> қалтасы әр қолданба үшін бөлек: Word үшін <code>com.microsoft.Word</code>, Excel үшін <code>com.microsoft.Excel</code>, PowerPoint үшін <code>com.microsoft.Powerpoint</code> ішінде. <b>Library</b> қалтасы Finder-де жасырын, сондықтан оған <b>Go to Folder</b> арқылы кіріңіз.",
      steps: [
        ["Манифесті жүктеп алу", "Сайттағы <b>{btn}</b> батырмасын басыңыз — <code>{file}</code> файлы <b>Downloads</b> (Загрузки) қалтасына түседі."],
        ["wef қалтасын жасау", "Finder-де <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) таңдап, <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code> жолын енгізіңіз. Бос жерде тінтуірдің оң жағын басыңыз → <b>New Folder</b>, атын <code>wef</code> деп қойып, ашыңыз. (<code>wef</code> бар болса, жай ғана ашыңыз.)"],
        ["Манифесті wef-ке көшіру", "<b>Downloads</b> ішіндегі <code>{file}</code> файлын оң жақпен басыңыз → <b>Copy</b>. <b>‹</b> арқылы артқа қайтып, <code>wef</code> ішінде оң жақпен басыңыз → <b>Paste Item</b>."],
        ["{app}: қайта ашу", "{app} қолданбасын толық жауып (<b>⌘Q</b>), Dock-тан қайта ашыңыз."],
        ["qalamly-ды ашу", "<b>Insert</b> (Вставка) → <b>My Add-ins ▾</b> → <b>Developer Add-ins</b> бөліміндегі <b>qalamly</b> жазуын басыңыз."],
        ["Дайын!", "qalamly панелі ашылды — енді жұмыс істей беруге болады."],
      ],
    },
    ky: {
      sub: "Mac · wef папкасы аркылуу",
      note: "<code>wef</code> папкасы ар бир колдонмо үчүн өзүнчө: Word үчүн <code>com.microsoft.Word</code>, Excel үчүн <code>com.microsoft.Excel</code>, PowerPoint үчүн <code>com.microsoft.Powerpoint</code> ичинде. <b>Library</b> папкасы Finder'де жашырылган, ошондуктан ага <b>Go to Folder</b> аркылуу кириңиз.",
      steps: [
        ["Манифестти жүктөп алуу", "Сайттагы <b>{btn}</b> баскычын басыңыз — <code>{file}</code> файлы <b>Downloads</b> (Загрузки) папкасына түшөт."],
        ["wef папкасын түзүү", "Finder'де <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) тандап, <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code> жолун киргизиңиз. Бош жерде чычкандын оң баскычын басыңыз → <b>New Folder</b>, атын <code>wef</code> деп коюп, ачыңыз. (<code>wef</code> бар болсо, жөн гана ачыңыз.)"],
        ["Манифестти wef'ке көчүрүү", "<b>Downloads</b> ичиндеги <code>{file}</code> файлын оң баскыч менен басыңыз → <b>Copy</b>. <b>‹</b> менен артка кайтып, <code>wef</code> ичинде оң баскычты басыңыз → <b>Paste Item</b>."],
        ["{app}: кайра ачуу", "{app} колдонмосун толук жаап (<b>⌘Q</b>), Dock'тон кайра ачыңыз."],
        ["qalamly'ни ачуу", "<b>Insert</b> (Вставка) → <b>My Add-ins ▾</b> → <b>Developer Add-ins</b> бөлүмүндөгү <b>qalamly</b> жазуусун басыңыз."],
        ["Даяр!", "qalamly панели ачылды — эми иштей берсеңиз болот."],
      ],
    },
    tg: {
      sub: "Mac · тавассути папкаи wef",
      note: "Папкаи <code>wef</code> барои ҳар барнома алоҳида аст: барои Word дар дохили <code>com.microsoft.Word</code>, барои Excel дар дохили <code>com.microsoft.Excel</code>, барои PowerPoint дар дохили <code>com.microsoft.Powerpoint</code>. Папкаи <b>Library</b> дар Finder пинҳон аст, бинобар ин ба он бо <b>Go to Folder</b> дароед.",
      steps: [
        ["Боргирии манифест", "Дар сайт тугмаи <b>{btn}</b>-ро пахш кунед — файли <code>{file}</code> ба папкаи <b>Downloads</b> (Загрузки) меафтад."],
        ["Сохтани папкаи wef", "Дар Finder <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>)-ро интихоб карда, <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code>-ро ворид кунед. Дар ҷои холӣ тугмаи рости мушро пахш кунед → <b>New Folder</b>, номашро <code>wef</code> гузошта, кушоед. (Агар <code>wef</code> бошад, танҳо онро кушоед.)"],
        ["Нусхаи манифест ба wef", "Дар <b>Downloads</b> файли <code>{file}</code>-ро бо тугмаи рост пахш кунед → <b>Copy</b>. Бо <b>‹</b> ба қафо баргашта, дар дохили <code>wef</code> тугмаи ростро пахш кунед → <b>Paste Item</b>."],
        ["Аз нав кушодани {app}", "{app}-ро пурра пӯшед (<b>⌘Q</b>) ва аз Dock аз нав кушоед."],
        ["Кушодани qalamly", "<b>Insert</b> (Вставка) → <b>My Add-ins ▾</b> → дар қисми <b>Developer Add-ins</b> <b>qalamly</b>-ро пахш кунед."],
        ["Тайёр!", "Панели qalamly кушода шуд — акнун кор кардан мумкин."],
      ],
    },
    ru: {
      sub: "Mac · через папку wef",
      note: "Папка <code>wef</code> у каждого приложения своя: для Word — в <code>com.microsoft.Word</code>, для Excel — в <code>com.microsoft.Excel</code>, для PowerPoint — в <code>com.microsoft.Powerpoint</code>. Папка <b>Library</b> в Finder скрыта, поэтому заходите в неё через <b>Go to Folder</b>.",
      steps: [
        ["Скачиваем манифест", "Нажмите на сайте <b>{btn}</b> — файл <code>{file}</code> попадёт в папку <b>Загрузки</b> (Downloads)."],
        ["Создаём папку wef", "В Finder выберите <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) и введите <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code>. Правый клик по пустому месту → <b>New Folder</b>, назовите её <code>wef</code> и откройте. (Если <code>wef</code> уже есть — просто откройте её.)"],
        ["Копируем манифест в wef", "В <b>Downloads</b> правый клик по <code>{file}</code> → <b>Copy</b>. Вернитесь назад кнопкой <b>‹</b> и в <code>wef</code> правый клик → <b>Paste Item</b>."],
        ["Перезапускаем {app}", "Полностью закройте {app} (<b>⌘Q</b>) и снова откройте его из Dock."],
        ["Открываем qalamly", "<b>Insert</b> (Вставка) → <b>My Add-ins ▾</b> → в разделе <b>Developer Add-ins</b> нажмите <b>qalamly</b>."],
        ["Готово!", "Панель qalamly открыта — можно работать."],
      ],
    },
    en: {
      sub: "Mac · through the wef folder",
      note: "Each app has its own <code>wef</code> folder: inside <code>com.microsoft.Word</code> for Word, <code>com.microsoft.Excel</code> for Excel and <code>com.microsoft.Powerpoint</code> for PowerPoint. The <b>Library</b> folder is hidden in Finder, so get there with <b>Go to Folder</b>.",
      steps: [
        ["Download the manifest", "Click <b>{btn}</b> on the site — <code>{file}</code> lands in your <b>Downloads</b> folder."],
        ["Create the wef folder", "In Finder choose <b>Go → Go to Folder…</b> (<b>⇧⌘G</b>) and enter <code>~/Library/Containers/com.microsoft.{app}/Data/Documents</code>. Right-click an empty spot → <b>New Folder</b>, name it <code>wef</code> and open it. (If <code>wef</code> is already there, just open it.)"],
        ["Copy the manifest into wef", "In <b>Downloads</b>, right-click <code>{file}</code> → <b>Copy</b>. Go back with <b>‹</b> and right-click inside <code>wef</code> → <b>Paste Item</b>."],
        ["Restart {app}", "Quit {app} completely (<b>⌘Q</b>) and open it again from the Dock."],
        ["Open qalamly", "<b>Insert</b> → <b>My Add-ins ▾</b> → click <b>qalamly</b> under <b>Developer Add-ins</b>."],
        ["Done!", "The qalamly pane is open — you're all set."],
      ],
    },
  };

  /* ─── screen pieces ─── */
  // The three apps: name, manifest file, taskbar icon, and the folder name of its Mac container.
  const APPS = {
    word: { A: "Word", file: "qalamly.xml", ic: "iw", L: "W", box: "Word", doc: "Document1" },
    excel: { A: "Excel", file: "qalamly-excel.xml", ic: "ix", L: "X", box: "Excel", doc: "Book1" },
    ppt: { A: "PowerPoint", file: "qalamly-powerpoint.xml", ic: "ip", L: "P", box: "Powerpoint", doc: "Presentation1" },
  };
  const appOf = (a) => APPS[a] || APPS.word;
  const appIcon = (c, cls = "") => `<i class="ic iapp ${appOf(c.app).ic}${cls}">${appOf(c.app).L}</i>`;
  const betaBtns = (c, L) => ["word", "excel", "ppt"].map((a) => `<span class="b-btn" data-k="${c.app === a ? "dl" : `d-${a}`}">${ICON_DOWN}${L.btn[a]}</span>`).join("");
  const ICON_DOWN = '<svg viewBox="0 0 24 24" width="15" height="15"><use href="#i-down"/></svg>';
  const NIB = '<svg viewBox="-8 -8 216 366"><use href="#nib"/></svg>';

  const desk = (c, inner, run = []) => `<div class="s-desk"></div>${inner}
    <div class="s-task"><span><i class="ic win"></i></span><span><i class="ic srch"></i></span>
      <span data-k="tb-exp" class="${run.includes("exp") ? "run" : ""}"><i class="ic fo"></i></span>
      <span data-k="tb-edge" class="${run.includes("edge") ? "run act" : ""}"><i class="ic edge"></i></span>
      <span data-k="tb-app" class="${run.includes("app") ? "run" : ""}">${appIcon(c)}</span>
      <div class="s-clock">14:32<br>18.12.2026</div></div>`;

  const menu = (k, items) => `<div class="cm pop" data-k="${k}">${items.map((it) => it === "-" ? "<hr>"
    : `<div class="mi"${it[1] ? ` data-k="${it[1]}"` : ""}>${it[0]}${it[2] ? "<b>›</b>" : ""}</div>`).join("")}</div>`;
  const BG_MENU = menu("cm-bg", [["View", 0, 1], ["Sort by", 0, 1], ["Group by", 0, 1], "-", ["Refresh"], ["Paste", "cm-paste"], ["Undo Rename"], "-", ["New", "cm-new", 1], "-", ["Properties"]]);
  const NEW_MENU = menu("cm-sub", [["Folder", "cm-folder"], ["Shortcut"], "-", ["Text Document"], ["Compressed (zipped) Folder"]]);
  const FILE_MENU = menu("cm-file", [["Open"], ["Open with", 0, 1], "-", ["Cut"], ["Copy", "cm-copy"], ["Rename"], ["Delete"], "-", ["Properties"]]);
  const FOLD_MENU = menu("cm-fold", [["Open"], ["Open in new window"], ["Pin to Quick access"], "-", ["Cut"], ["Copy"], ["Rename"], ["Delete"], "-", ["Properties", "cm-prop"]]);

  const item = (k, icon, name, cls = "") => `<div class="it ${cls}"${k ? ` data-k="${k}"` : ""}><i class="fi ${icon}"></i><span>${name}</span></div>`;
  const view = (k, on, inner) => `<div class="vw pop${on ? " on" : ""}" data-k="${k}">${inner}</div>`;
  const C_FOLDERS = ["PerfLogs", "Program Files", "Program Files (x86)", "Users", "Windows"].map((n) => item("", "fo", n)).join("");
  const crumb = (...p) => p.map((x) => `<span>›</span><span>${x}</span>`).join("");

  function explorer({ on = true, title, addr, side, views }) {
    const s = (k, label, icon, cls = "") => `<div data-k="${k}" class="${cls}${side === k ? " act" : ""}"><i class="ic ${icon}"></i>${label}</div>`;
    return `<div class="w-win pop${on ? " on" : ""}" data-k="ex" style="left:70px;top:22px;width:660px;height:412px">
      <div class="w-bar"><i class="ic fo" style="transform:scale(.75)"></i><span data-k="ttl">${title}</span><span class="ctl"><i>—</i><i>▢</i><i>✕</i></span></div>
      <div class="ex-cmd"><b>+ New ▾</b><i></i><span>Cut</span><span>Copy</span><span>Paste</span><span>Rename</span><span>Share</span><i></i><span>Sort ▾</span><span>View ▾</span></div>
      <div class="ex-addr"><span>←  →  ↑</span><div class="addr" data-k="addr">${addr}</div><div class="srch">Search</div></div>
      <div class="ex-main"><div class="ex-side">${s("sd-home", "Home", "fo")}${s("sd-dl", "Downloads", "fo")}${s("sd-doc", "Documents", "fo")}${s("sd-pic", "Pictures", "fo")}
        <div style="height:8px"></div>${s("sd-pc", "This PC", "dr", "")}${s("sd-c", "Local Disk (C:)", "dr", "sub")}${s("sd-net", "Network", "edge")}</div>
        <div class="ex-view">${views}</div></div>
      <div class="ex-status" data-k="status">&nbsp;</div></div>`;
  }

  function officeBody(c) {
    const word = c.app === "word";
    const grid = () => {
      let h = '<span class="hd"></span>' + "ABCDEFGH".split("").map((l) => `<span class="hd">${l}</span>`).join("");
      for (let r = 1; r <= 18; r++) {
        h += `<span class="hd">${r}</span>`;
        for (let col = 0; col < 8; col++) {
          let v = "";
          if (r === 1 && col < 4) v = `<b>${c.L.gh[col]}</b>`;
          else if (r > 1 && r < 7 && col < 4) {
            const qn = [120, 80, 150, 40, 25][r - 2], pr = [4500, 3000, 2000, 7000, 35000][r - 2];
            v = [c.L.goods[r - 2], qn, pr.toLocaleString("ru-RU"), (qn * pr).toLocaleString("ru-RU")][col];
          }
          h += `<span>${v}</span>`;
        }
      }
      return `<div class="ap-grid">${h}</div>`;
    };
    const doc = `<div class="ap-doc"><div class="ap-page"><i class="h"></i>${'<i></i>'.repeat(4)}<i style="width:70%"></i><br>${'<i></i>'.repeat(5)}<i style="width:40%"></i></div></div>`;
    const deck = `<div class="ap-deck"><div class="ap-thumbs"><i class="on"></i><i></i><i></i></div><div class="ap-slide"><i class="h"></i><i></i><i></i><i style="width:55%"></i></div></div>`;
    return `${word ? doc : c.app === "ppt" ? deck : grid()}
        <div class="ap-pane pop" data-k="pane"><div class="pn-h">${NIB}qalamly<span style="margin-left:auto;font-weight:400;color:#999">✕</span></div>
          <div class="pn-b"><div class="pn-msg" data-k="pmsg">${c.L.hello}</div><div class="pn-chips">${c.L.chips.map((x) => `<span>${x}</span>`).join("")}</div></div><div class="pn-in">${c.L.ask}</div></div>`;
  }

  // What differs on each app's ribbon: tabs after Insert, the third and fourth groups.
  const RIB = {
    word: { tabs: ["Design", "Layout", "References"], mac: ["Design", "Layout", "References", "Mailings"], web: ["Layout", "References"], para: "Paragraph", sty: ["Normal", "No Spac…", "<b>Heading</b>"], styL: "Styles" },
    excel: { tabs: ["Page Layout", "Formulas", "Data"], mac: ["Page Layout", "Formulas", "Data"], web: ["Formulas", "Data"], para: "Alignment", sty: ["General", "%", "Cond. Fmt"], styL: "Styles" },
    ppt: { tabs: ["Design", "Transitions", "Animations", "Slide Show"], mac: ["Design", "Transitions", "Animations", "Slide Show"], web: ["Design", "Slide Show"], para: "Paragraph", sty: ["Layout", "Reset", "Section"], styL: "Slides" },
  };
  const rib = (c) => RIB[c.app] || RIB.word;
  const spans = (xs) => xs.map((x) => `<span>${x}</span>`).join("");

  function office(c, { on = true, q = false, bs = false } = {}) {
    const R = rib(c);
    return `<div class="w-win ap ${c.app} pop${on ? " on" : ""}" data-k="app" style="left:14px;top:10px;width:772px;height:446px">
      <div class="ap-title"><span>AutoSave ○ Off</span><span style="margin-left:auto">${appOf(c.app).doc} — ${c.A}</span><span class="ctl"><i>—</i><i>▢</i><i data-k="xclose">✕</i></span></div>
      <div class="ap-tabs"><span class="file" data-k="file">File</span><span class="on">Home</span><span>Insert</span>${spans(R.tabs)}<span>Review</span><span>View</span><span>Help</span></div>
      <div class="ap-rib">
        <div class="rgp"><div class="rr"><span class="rbig"><i class="sq paste"></i>Paste</span></div><span>Clipboard</span></div>
        <div class="rgp"><div class="rr" style="flex-direction:column;align-items:flex-start;gap:5px"><span><span class="inp" style="width:84px;height:20px">Aptos</span> <span class="inp" style="width:30px;height:20px">11</span></span><span><b>B</b>  <i>I</i>  <u>U</u>   A</span></div><span>Font</span></div>
        <div class="rgp"><div class="rr" style="font-size:15px;letter-spacing:3px">≡≡≡≡</div><span>${R.para}</span></div>
        <div class="rgp"><div class="rr sty">${spans(R.sty)}</div><span>${R.styL}</span></div>
        <div class="rgp" style="border:0"><div class="rr"><span class="rbig" data-k="addins"><i class="sq add"></i>Add-ins</span><span class="rbig ql pop${q ? " on" : ""}" data-k="qbtn"><i class="sq">${NIB}</i>qalamly</span></div><span>Add-ins</span></div>
      </div>
      <div class="ap-body">${officeBody(c)}</div>
      <div class="bs pop${bs ? " on" : ""}" data-k="bs"><div class="bs-l"><span>←</span><span>Home</span><span>New</span><span>Open</span><span>Info</span><span>Save</span><span>Save As</span><span>Print</span><span>Share</span><span>Export</span><span>Close</span><span class="sp">Account</span><span>Feedback</span><span data-k="opt">Options</span></div>
        <div class="bs-r"><h3>Good afternoon</h3><div class="tpl"><span></span><span></span><span></span><span></span></div></div></div>
    </div>`;
  }

  const optionsDlg = (c, tc) => `<div class="dlg pop on" data-k="od" style="left:110px;top:30px;width:580px;height:404px">
    <div class="w-bar">${c.A} Options<span class="ctl"><i>?</i><i>✕</i></span></div>
    <div style="flex:1;display:flex;min-height:0"><div class="opt-l"><div class="${tc ? "" : "sel"}">General</div><div>Display</div><div>Proofing</div><div>Save</div><div>Language</div><div>Accessibility</div><div>Advanced</div><hr><div>Customize Ribbon</div><div>Quick Access Toolbar</div><hr><div>Add-ins</div><div data-k="tc" class="${tc ? "sel" : ""}">Trust Center</div></div>
      <div class="opt-r"><div class="pop${tc ? "" : " on"}" data-k="o-gen"><h4>General options for working with ${c.A}.</h4><p><b>User Interface options</b></p><p><span class="chk on"></span>Show Mini Toolbar on selection</p><p><span class="chk on"></span>Enable Live Preview</p><p><b>Personalize your copy of Microsoft Office</b></p><p>User name: <span class="inp" style="width:200px">User</span></p></div>
        <div class="pop${tc ? " on" : ""}" data-k="o-tc"><h4>Help keep your documents safe and your computer secure and healthy.</h4><p><b>Security &amp; more</b></p><p>Visit Office.com to learn more about protecting your privacy and security.</p><p><b>Microsoft ${c.A} Trust Center</b></p><p>The Trust Center contains security and privacy settings. These settings help keep your computer secure.</p><div style="text-align:right;margin-top:6px"><span class="bt" data-k="tcs">Trust Center Settings...</span></div></div></div></div>
    <div class="dlg-foot"><span class="bt pri" data-k="ook">OK</span><span class="bt">Cancel</span></div></div>`;

  /* ─── scenes: [html, steps] ───
     steps: go k | dbl k | rc k (move + click), m k [dx dy], on/off k, one k cls (only one among siblings),
     cl k cls [false], txt k html, t k text (typed), key label [ok], menu k, sub k parentK, w ms */
  function scenes(c) {
    const L = c.L;
    return [
      [desk(c, `<div class="w-win pop on" style="left:40px;top:18px;width:720px;height:420px">
          <div class="b-tabs"><div class="b-tab"><img src="/assets/favicon.png" alt="">${L.ptitle}</div></div>
          <div class="b-tool"><span>←</span><span>→</span><span>↻</span><div class="b-url">qalamly.uz/support.html#manifest</div><span class="b-dlbtn" data-k="dlb">${ICON_DOWN}</span><span>⋯</span></div>
          <div class="b-page"><div class="b-card"><h4>${L.betaH}</h4><p>${L.betaP}</p>
            ${betaBtns(c, L)}</div></div>
          <div class="b-fly pop" data-k="fly"><h5>Downloads</h5><div class="b-dl"><i class="fi xm"></i><div><b>${c.file}</b><small>3.1 KB · Done</small><a>Open file</a></div></div></div></div>`, ["edge"]),
        [["w", 500], ["go", "dl"], ["w", 300], ["on", "dlb"], ["on", "fly"], ["w", 600], ["m", "fly"], ["w", 1200]]],

      [desk(c, explorer({ on: false, title: "Home", addr: crumb("Home"), side: "sd-home",
          views: view("v-home", true, item("", "fo", "Desktop") + item("", "fo", "Downloads") + item("", "fo", "Documents") + item("", "fo", "Pictures") + item("", "fo", "Music"))
            + view("v-pc", false, `<div class="drv" data-k="d-c"><i class="fi dr"></i><div><b>Local Disk (C:)</b><em></em><small>118 GB free of 237 GB</small></div></div><div class="drv"><i class="fi dr"></i><div><b>DVD Drive (D:)</b><small>&nbsp;</small></div></div>`)
            + view("v-c", false, C_FOLDERS + `<div class="it pop" data-k="it-nf"><i class="fi fo"></i><span class="ren selt" data-k="nf">New folder</span></div>`) }) + BG_MENU + NEW_MENU),
        [["w", 400], ["key", "Win + E"], ["on", "ex"], ["cl", "tb-exp", "run"], ["w", 500],
          ["go", "sd-pc"], ["one", "sd-pc", "act"], ["off", "v-home"], ["on", "v-pc"], ["txt", "addr", crumb("This PC")], ["txt", "ttl", "This PC"], ["w", 400],
          ["dbl", "d-c"], ["off", "v-pc"], ["on", "v-c"], ["txt", "addr", crumb("This PC", "Local Disk (C:)")], ["txt", "ttl", "Local Disk (C:)"], ["one", "sd-c", "act"], ["w", 500],
          ["rc", "v-c", 90, 40], ["menu", "cm-bg"], ["w", 300], ["m", "cm-new"], ["sub", "cm-sub", "cm-new"], ["w", 250], ["go", "cm-folder"], ["off", "cm-sub"], ["off", "cm-bg"],
          ["on", "it-nf"], ["w", 600], ["cl", "nf", "selt", false], ["t", "nf", "qalam"], ["key", "Enter"], ["txt", "nf", "qalam"], ["cl", "nf", "ren", false], ["one", "it-nf", "sel"], ["w", 700]]],

      [desk(c, explorer({ title: "Downloads", addr: crumb("Downloads"), side: "sd-dl",
          views: view("v-dl", true, item("f-xml", "xm", c.file))
            + view("v-c", false, C_FOLDERS + item("f-qalam", "fo", "qalam"))
            + view("v-q", false, `<div class="vw-empty pop on" data-k="q-empty">This folder is empty.</div><div class="it pop" data-k="q-file"><i class="fi xm"></i><span>${c.file}</span></div>`) }) + FILE_MENU + BG_MENU, ["exp"]),
        [["w", 400], ["rc", "f-xml"], ["one", "f-xml", "sel"], ["menu", "cm-file"], ["w", 300], ["go", "cm-copy"], ["off", "cm-file"], ["w", 300],
          ["go", "sd-c"], ["one", "sd-c", "act"], ["off", "v-dl"], ["on", "v-c"], ["txt", "addr", crumb("This PC", "Local Disk (C:)")], ["txt", "ttl", "Local Disk (C:)"], ["w", 400],
          ["dbl", "f-qalam"], ["off", "v-c"], ["on", "v-q"], ["txt", "addr", crumb("This PC", "Local Disk (C:)", "qalam")], ["txt", "ttl", "qalam"], ["w", 400],
          ["rc", "v-q", 40, 60], ["menu", "cm-bg"], ["w", 300], ["go", "cm-paste"], ["off", "cm-bg"], ["off", "q-empty"], ["on", "q-file"], ["one", "q-file", "sel"], ["w", 900]]],

      [desk(c, explorer({ title: "Local Disk (C:)", addr: crumb("This PC", "Local Disk (C:)"), side: "sd-c",
          views: view("v-c", true, C_FOLDERS + item("f-qalam", "fo", "qalam")) }) + FOLD_MENU
        + `<div class="dlg pop" data-k="pr" style="left:250px;top:40px;width:340px;height:410px">
            <div class="w-bar"><i class="ic fo" style="transform:scale(.75)"></i>qalam Properties<span class="ctl"><i>✕</i></span></div>
            <div class="dlg-body"><div class="dtabs"><span class="on">General</span><span data-k="ts">Sharing</span><span>Security</span><span>Previous Versions</span></div>
              <div class="tabp"><div class="pop on" data-k="pg"><div class="kv"><i class="ic fo" style="width:30px;height:24px"></i><span class="inp">qalam</span><span>Type:</span><span>File folder</span><span>Location:</span><span>C:\\</span><span>Size:</span><span>3.10 KB</span><span>Contains:</span><span>1 Files, 0 Folders</span><span>Created:</span><span>18 December 2026, 14:30</span></div></div>
                <div class="pop" data-k="ps"><div class="grp"><h6>Network File and Folder Sharing</h6><div style="display:flex;gap:10px;align-items:center"><i class="ic fo" style="width:28px;height:22px"></i><div><b>qalam</b><br><span data-k="ss">Not Shared</span></div></div>
                  <p style="margin:12px 0 4px">Network Path:</p><div data-k="np" style="display:inline-block">Not Shared</div><div style="margin-top:12px"><span class="bt" data-k="shr">Share...</span></div></div>
                  <div class="grp"><h6>Advanced Sharing</h6><p style="margin:0 0 8px">Set custom permissions, create multiple shares, and set other advanced sharing options.</p><span class="bt">Advanced Sharing...</span></div></div></div></div>
            <div class="dlg-foot"><span class="bt pri" data-k="pok">OK</span><span class="bt">Cancel</span><span class="bt">Apply</span></div></div>
          <div class="dlg pop" data-k="nad" style="left:190px;top:34px;width:430px;height:400px">
            <div class="w-bar">←  Network access<span class="ctl"><i>✕</i></span></div>
            <div class="dlg-body" style="background:#fff;padding:16px 22px">
              <div class="pop on" data-k="n1"><h4 style="margin:0 0 6px;font-size:14px;font-weight:400;color:#1a3e8c">Choose people to share with</h4><p style="margin:0">Type a name and then click Add, or click the arrow to find someone.</p>
                <div style="display:flex;gap:8px;margin:12px 0"><span class="inp" style="flex:1"></span><span class="bt">Add</span></div>
                <table class="tbl"><tr><th>Name</th><th>Permission Level</th></tr><tr><td>User</td><td>Owner ▾</td></tr><tr><td></td><td></td></tr></table></div>
              <div class="pop" data-k="n2"><h4 style="margin:0 0 6px;font-size:14px;font-weight:400;color:#1a3e8c">Your folder is shared.</h4><p style="margin:0">You can <u style="color:#0067c0">e-mail</u> someone links to these shared items, or <u style="color:#0067c0" data-k="ncopy">copy</u> and paste the links into another app.</p>
                <div class="grp" style="margin-top:16px;background:#fff"><b>Individual Items</b><div style="display:flex;gap:10px;margin-top:8px;align-items:center"><i class="ic fo" style="width:28px;height:22px"></i><div>qalam<br><span class="hl">${NET}</span></div></div></div></div></div>
            <div class="dlg-foot"><span class="bt pop on" data-k="nshare">Share</span><span class="bt pop on">Cancel</span><span class="bt pop" data-k="ndone">Done</span></div></div>`, ["exp"]),
        [["w", 400], ["rc", "f-qalam"], ["one", "f-qalam", "sel"], ["menu", "cm-fold"], ["w", 300], ["go", "cm-prop"], ["off", "cm-fold"], ["on", "pr"], ["w", 700],
          ["go", "ts"], ["one", "ts", "on"], ["off", "pg"], ["on", "ps"], ["w", 700], ["go", "shr"], ["on", "nad"], ["w", 800],
          ["go", "nshare"], ["off", "n1"], ["on", "n2"], ["off", "nshare"], ["on", "ndone"], ["w", 1200], ["go", "ncopy"], ["key", L.copied, "ok"],
          ["go", "ndone"], ["off", "nad"], ["txt", "np", NET], ["cl", "np", "hl"], ["txt", "ss", "Shared"], ["w", 1400], ["go", "pok"], ["off", "pr"], ["w", 400]]],

      [desk(c, office(c, { on: false })),
        [["w", 400], ["go", "tb-app"], ["cl", "tb-app", "run"], ["on", "app"], ["w", 900], ["go", "file"], ["on", "bs"], ["w", 700], ["go", "opt"], ["w", 300]]],

      [desk(c, office(c, { bs: true }) + optionsDlg(c, false), ["app"]),
        [["w", 500], ["go", "tc"], ["one", "tc", "sel"], ["off", "o-gen"], ["on", "o-tc"], ["w", 900], ["go", "tcs"], ["w", 300]]],

      [desk(c, office(c, { bs: true }) + optionsDlg(c, true) + `<div class="dlg pop on" data-k="tcd" style="left:140px;top:52px;width:580px;height:390px">
          <div class="w-bar">Trust Center<span class="ctl"><i>?</i><i>✕</i></span></div>
          <div style="flex:1;display:flex;min-height:0"><div class="opt-l" style="width:170px"><div>Trusted Publishers</div><div>Trusted Locations</div><div>Trusted Documents</div><div data-k="tac">Trusted Add-in Catalogs</div><div>Add-ins</div><div>ActiveX Settings</div><div>Macro Settings</div><div>Protected View</div><div class="sel">Message Bar</div><div>File Block Settings</div><div>Privacy Options</div></div>
            <div class="opt-r"><div class="pop on" data-k="t-mb"><h4>Message Bar Settings for all Office Applications</h4><p><b>Showing the Message Bar</b></p><p><span class="chk on"></span>Show the Message Bar in all applications when active content has been blocked</p></div>
              <div class="pop" data-k="t-cat"><h4>Trusted Web Add-in Catalogs</h4><p><span class="chk"></span>Don't allow any web add-ins to start.</p><p><span class="chk"></span>Don't allow web add-ins from the Office Store to start.</p><p style="margin-top:12px"><b>Trusted Catalogs Table</b></p>
                <div style="display:flex;gap:6px;align-items:center;margin-bottom:8px">Catalog Url: <span class="inp" data-k="url" style="flex:1"></span><span class="bt" data-k="addc">Add catalog</span></div>
                <table class="tbl"><tr><th>Trusted Catalog Address</th><th style="width:90px">Show in Menu</th></tr><tr class="pop" data-k="row"><td>${NET}</td><td style="text-align:center"><span class="chk" data-k="sim"></span></td></tr><tr><td></td><td></td></tr><tr><td></td><td></td></tr></table></div></div></div>
          <div class="dlg-foot"><span class="bt pri" data-k="tok">OK</span><span class="bt">Cancel</span></div></div>
        <div class="dlg pop" data-k="mb" style="left:240px;top:180px;width:330px;height:136px"><div class="w-bar">Microsoft ${c.A}</div><div class="dlg-body" style="background:#fff;display:flex;gap:10px"><b style="display:grid;place-items:center;flex:none;width:24px;height:24px;border-radius:50%;background:#0067c0;color:#fff">i</b><span>The catalog settings will take effect next time you start Microsoft Office.</span></div><div class="dlg-foot"><span class="bt pri" data-k="mbok">OK</span></div></div>`, ["app"]),
        [["w", 500], ["go", "tac"], ["one", "tac", "sel"], ["off", "t-mb"], ["on", "t-cat"], ["w", 700], ["go", "url"], ["cl", "url", "foc"], ["key", "Ctrl + V"], ["txt", "url", NET], ["w", 500],
          ["go", "addc"], ["on", "row"], ["w", 600], ["go", "sim"], ["cl", "sim", "on"], ["w", 700], ["go", "tok"], ["on", "mb"], ["w", 1300], ["go", "mbok"], ["off", "mb"], ["off", "tcd"], ["w", 300],
          ["go", "ook"], ["off", "od"], ["off", "bs"], ["w", 500]]],

      [desk(c, office(c) + menu("afly", [["<b>Add-ins</b>"], "-", ["Translator"], ["Wikipedia"], "-", ["More Add-ins", "more"]])
        + `<div class="dlg ap ${c.app} pop" data-k="oad" style="left:130px;top:40px;width:540px;height:390px">
            <div class="w-bar">Office Add-ins<span class="ctl"><i>✕</i></span></div>
            <div class="oa-tabs"><span class="on">MY ADD-INS</span><span>ADMIN MANAGED</span><span data-k="sft">SHARED FOLDER</span><span style="margin-left:auto;font-weight:400;color:#0067c0">Refresh</span></div>
            <div class="oa-body"><div class="pop on" data-k="oa-my"><p style="margin:0;color:#666">Add-ins you add will appear here.</p></div><div class="pop" data-k="oa-sf"><div class="oa-card" data-k="card"><span class="lg">${NIB}</span><b>qalamly</b><small>qalamly</small></div></div></div>
            <div class="dlg-foot" style="background:#fff;border-top:1px solid #eee"><span class="bt blue" data-k="oadd">Add</span><span class="bt">Cancel</span></div></div>`, ["app"]),
        [["w", 400], ["go", "xclose"], ["off", "app"], ["cl", "tb-app", "run", false], ["w", 800], ["go", "tb-app"], ["cl", "tb-app", "run"], ["on", "app"], ["w", 900],
          ["go", "addins"], ["menu", "afly"], ["w", 400], ["go", "more"], ["off", "afly"], ["on", "oad"], ["w", 700],
          ["go", "sft"], ["one", "sft", "on"], ["off", "oa-my"], ["on", "oa-sf"], ["w", 600], ["go", "card"], ["cl", "card", "sel"], ["w", 400], ["go", "oadd"], ["off", "oad"], ["on", "qbtn"], ["w", 1400]]],

      [desk(c, office(c, { q: true }), ["app"]),
        [["w", 400], ["go", "qbtn"], ["on", "pane"], ["w", 500], ["m", "pmsg"], ["w", 300], ["key", L.ready, "ok"], ["w", 2200]]],
    ].map(([html, steps]) => ({ html, steps: expand(steps) }));
  }

  function expand(steps) {
    const out = [];
    for (const s of steps) {
      if (s[0] === "go" || s[0] === "dbl" || s[0] === "rc") out.push(["m", s[1], s[2], s[3]], [{ go: "c", dbl: "d", rc: "r" }[s[0]]]);
      else out.push(s);
    }
    return out;
  }
  /* ─── macOS ─── */
  const APPLE = '<svg viewBox="0 0 14 17" width="11" height="13"><path d="M11.6 9c0-2 1.7-3 1.8-3-1-1.4-2.5-1.6-3-1.6-1.3-.1-2.5.8-3.1.8s-1.6-.7-2.7-.7C3.2 4.5 1.9 5.3 1.2 6.6c-1.5 2.6-.4 6.4 1 8.5.7 1 1.5 2.1 2.6 2 1-.04 1.4-.7 2.7-.7s1.6.7 2.7.6c1.1 0 1.8-1 2.5-2 .8-1.1 1.1-2.2 1.1-2.3 0 0-2.2-.8-2.2-3.3zM9.6 3c.6-.7 1-1.7.9-2.7-.8 0-1.9.6-2.5 1.3-.5.6-1 1.6-.9 2.6.9.1 1.9-.5 2.5-1.2z" fill="currentColor"/></svg>';
  const FINDER_MENUS = "File Edit View Go Window Help", OFFICE_MENUS = "File Edit View Insert Format Tools Window Help";

  const menuSpans = (menus) => menus.split(" ").map((m) => `<span${m === "Go" ? ' data-k="mb-go"' : ""}>${m}</span>`).join("");
  const mdesk = (c, inner, { app = "Finder", menus = FINDER_MENUS, run = [] } = {}) => `<div class="m-desk"></div>
    <div class="m-bar"><span class="m-apple">${APPLE}</span><b data-k="mb-app">${app}</b><span class="m-menus" data-k="mb-menus">${menuSpans(menus)}</span><span class="m-clock">Fri 18 Dec  14:32</span></div>
    ${inner}
    <div class="m-dock"><span data-k="d-finder" class="${run.includes("finder") ? "run" : ""}"><i class="m-ic finder"></i></span><span data-k="d-safari" class="${run.includes("safari") ? "run" : ""}"><i class="m-ic safari"></i></span>
      <span data-k="d-app" class="${run.includes("app") ? "run" : ""}">${appIcon(c, " m-ic")}</span><span><i class="m-ic set"></i></span></div>`;

  const lights = '<span class="m-lights"><i></i><i></i><i></i></span>';

  function finder({ on = true, title, path, side, views }) {
    const s = (k, label) => `<div data-k="${k}" class="${side === k ? "act" : ""}"><i class="m-si"></i>${label}</div>`;
    return `<div class="m-win pop${on ? " on" : ""}" data-k="fw" style="left:70px;top:40px;width:660px;height:380px">
      <div class="m-tb">${lights}<span class="m-nav"><b data-k="f-back">‹</b><b>›</b></span><span class="m-title" data-k="ttl">${title}</span><span class="m-tools">☰ ▾   ⇪   ⌕</span></div>
      <div class="ex-main"><div class="m-side"><small>Favourites</small>${s("sd-rec", "Recents")}${s("sd-apps", "Applications")}${s("sd-desk", "Desktop")}${s("sd-docs", "Documents")}${s("sd-dl", "Downloads")}<small>Locations</small>${s("sd-hd", "Macintosh HD")}</div>
        <div class="ex-view">${views}</div></div>
      <div class="m-path" data-k="addr">${path}</div></div>`;
  }

  function macOffice(c, { on = true, ins = false } = {}) {
    const R = rib(c);
    const big = (label, bg, k) => `<span class="rbig"${k ? ` data-k="${k}"` : ""}><i class="sq" style="background:${bg}"></i>${label}</span>`;
    return `<div class="m-win ap ${c.app} pop${on ? " on" : ""}" data-k="app" style="left:20px;top:32px;width:760px;height:402px">
      <div class="m-atb">${lights}<span>⌂  ↶  ↷</span><span class="m-title">${appOf(c.app).doc}</span><span class="m-srch">⌕ Search</span></div>
      <div class="m-tabs"><span data-k="t-home" class="${ins ? "" : "on"}">Home</span><span data-k="t-ins" class="${ins ? "on" : ""}">Insert</span><span>Draw</span>${spans(R.mac)}<span>Review</span><span>View</span></div>
      <div class="ap-rib">
        <div class="m-rv pop${ins ? "" : " on"}" data-k="rib-home">
          <div class="rgp"><div class="rr"><span class="rbig"><i class="sq paste"></i>Paste</span></div><span>&nbsp;</span></div>
          <div class="rgp"><div class="rr" style="flex-direction:column;align-items:flex-start;gap:5px"><span><span class="inp" style="width:84px;height:20px">Aptos</span> <span class="inp" style="width:30px;height:20px">12</span></span><span><b>B</b>  <i>I</i>  <u>U</u>   A</span></div><span>&nbsp;</span></div>
          <div class="rgp"><div class="rr" style="font-size:15px;letter-spacing:3px">≡≡≡≡</div><span>&nbsp;</span></div>
          <div class="rgp" style="border:0"><div class="rr sty">${spans(R.sty)}</div><span>&nbsp;</span></div></div>
        <div class="m-rv pop${ins ? " on" : ""}" data-k="rib-ins">
          <div class="rgp"><div class="rr">${c.app === "word" ? big("Pages", "linear-gradient(#e9eef5,#b8c6d9)") : c.app === "ppt" ? big("New Slide", "linear-gradient(#fbe3da,#e98a6d)") : big("PivotTable", "linear-gradient(#e6f2ea,#a9d1b6)")}${big("Table", "repeating-linear-gradient(0deg,#2b7cd3 0 2px,#fff 2px 8px)")}</div><span>&nbsp;</span></div>
          <div class="rgp"><div class="rr">${big("Pictures", "linear-gradient(#7fc6ff,#3b8a4e)")}${big("Shapes", "radial-gradient(circle at 35% 40%,#f5b400 0 30%,transparent 31%),linear-gradient(#e94c3d,#e94c3d) 60% 70%/45% 45% no-repeat")}${big("Chart", "linear-gradient(90deg,#2b7cd3 0 25%,transparent 25% 37%,#21a366 37% 62%,transparent 62% 75%,#f5b400 75%) bottom/100% 70% no-repeat")}</div><span>&nbsp;</span></div>
          <div class="rgp" style="border:0"><div class="rr">${big("Get Add-ins", "conic-gradient(#e94c3d 0 25%,#f5b400 0 50%,#2e9e4f 0 75%,#2b7cd3 0)")}<span class="rbig" data-k="myadd"><i class="sq" style="background:linear-gradient(#8a8f98,#5b6068)"></i>My Add-ins ▾</span></div><span>&nbsp;</span></div></div>
      </div>
      <div class="ap-body">${officeBody(c)}</div></div>`;
  }

  function macScenes(c) {
    const L = c.L, A = c.A;
    const PATH = `~/Library/Containers/com.microsoft.${appOf(c.app).box}/Data/Documents`;
    const crumbs = (...x) => ["Macintosh HD", "Users", "user", ...x].join("  ›  ");
    const DOCS = crumbs("Library", "Containers", `Microsoft ${A}`, "Data", "Documents"), WEF = DOCS + "  ›  wef";
    const BG = menu("cm-fbg", [["New Folder", "cm-newf"], "-", ["Get Info"], ["Paste Item", "cm-paste"], "-", ["Use Stacks"], ["Sort By", 0, 1], ["Show View Options"]]);
    const FILE = menu("cm-ffile", [["Open"], ["Open With", 0, 1], "-", ["Move to Bin"], "-", ["Get Info"], ["Rename"], ["Duplicate"], ["Quick Look"], "-", [`Copy “${c.file}”`, "cm-copy"], ["Share…"]]);
    const GO = menu("cm-go", [["Back"], ["Forward"], ["Enclosing Folder"], "-", ["Recents"], ["Documents"], ["Desktop"], ["Downloads"], ["Home"], ["Applications"], ["Utilities"], "-", ["Go to Folder…<small>⇧⌘G</small>", "go-to"], ["Connect to Server…"]]);
    const GTF = `<div class="m-gtf pop" data-k="gtf"><div class="m-gtf-in"><i class="ic fo" style="transform:scale(.8)"></i><span data-k="gtf-t"></span></div>
      <div class="m-gtf-sug pop" data-k="gtf-sug"><i class="ic fo" style="transform:scale(.7)"></i>Documents<small>${PATH}</small></div></div>`;
    const recents = view("v-rec", true, item("", "xm", c.file) + item("", "fo", "Projects") + item("", "fo", "Invoices"));
    return [
      [mdesk(c, `<div class="m-win pop on" style="left:40px;top:34px;width:720px;height:396px">
          <div class="m-tb">${lights}<span class="m-nav"><b>‹</b><b>›</b></span><div class="b-url" style="justify-content:center">qalamly.uz</div><span class="b-dlbtn" data-k="dlb">${ICON_DOWN}</span></div>
          <div class="b-page"><div class="b-card"><h4>${L.betaH}</h4><p>${L.betaP}</p>
            ${betaBtns(c, L)}</div></div>
          <div class="b-fly pop" data-k="fly" style="top:44px"><h5>Downloads</h5><div class="b-dl"><i class="fi xm"></i><div><b>${c.file}</b><small>3.1 KB</small></div></div></div></div>`, { app: "Safari", menus: "File Edit View History Bookmarks Window Help", run: ["finder", "safari"] }),
        [["w", 500], ["go", "dl"], ["w", 300], ["on", "dlb"], ["on", "fly"], ["w", 600], ["m", "fly"], ["w", 1200]]],

      [mdesk(c, finder({ on: false, title: "Recents", path: crumbs(), side: "sd-rec",
          views: recents + view("v-docs", false, `<div class="it pop" data-k="it-nf"><i class="fi fo"></i><span class="ren selt" data-k="nf">untitled folder</span></div>`) + view("v-wef", false, "") }) + GO + GTF + BG, { run: ["finder"] }),
        [["w", 400], ["go", "d-finder"], ["on", "fw"], ["w", 500], ["go", "mb-go"], ["drop", "cm-go", "mb-go"], ["w", 300], ["go", "go-to"], ["off", "cm-go"], ["on", "gtf"], ["w", 300],
          ["t", "gtf-t", PATH, 45], ["on", "gtf-sug"], ["w", 400], ["key", "↩"], ["off", "gtf"], ["off", "v-rec"], ["on", "v-docs"], ["txt", "ttl", "Documents"], ["txt", "addr", DOCS], ["cl", "sd-rec", "act", false], ["w", 500],
          ["rc", "v-docs", 60, 30], ["menu", "cm-fbg"], ["w", 300], ["go", "cm-newf"], ["off", "cm-fbg"], ["on", "it-nf"], ["w", 500], ["cl", "nf", "selt", false], ["t", "nf", "wef"], ["key", "↩"], ["txt", "nf", "wef"], ["cl", "nf", "ren", false], ["one", "it-nf", "sel"], ["w", 400],
          ["dbl", "it-nf"], ["off", "v-docs"], ["on", "v-wef"], ["txt", "ttl", "wef"], ["txt", "addr", WEF], ["w", 700]]],

      [mdesk(c, finder({ title: "wef", path: WEF, side: "",
          views: view("v-wef", true, `<div class="it pop" data-k="q-file"><i class="fi xm"></i><span>${c.file}</span></div>`) + view("v-dl", false, item("f-xml", "xm", c.file) + item("", "fo", "Screenshots")) }) + FILE + BG, { run: ["finder"] }),
        [["w", 400], ["go", "sd-dl"], ["one", "sd-dl", "act"], ["off", "v-wef"], ["on", "v-dl"], ["txt", "ttl", "Downloads"], ["txt", "addr", crumbs("Downloads")], ["w", 400],
          ["rc", "f-xml"], ["one", "f-xml", "sel"], ["menu", "cm-ffile"], ["w", 300], ["go", "cm-copy"], ["off", "cm-ffile"], ["w", 300],
          ["go", "f-back"], ["cl", "sd-dl", "act", false], ["off", "v-dl"], ["on", "v-wef"], ["txt", "ttl", "wef"], ["txt", "addr", WEF], ["w", 400],
          ["rc", "v-wef", 40, 30], ["menu", "cm-fbg"], ["w", 300], ["go", "cm-paste"], ["off", "cm-fbg"], ["on", "q-file"], ["one", "q-file", "sel"], ["w", 900]]],

      [mdesk(c, macOffice(c), { app: A, menus: OFFICE_MENUS, run: ["finder", "app"] }),
        [["w", 600], ["key", "⌘ + Q"], ["off", "app"], ["cl", "d-app", "run", false], ["txt", "mb-app", "Finder"], ["txt", "mb-menus", menuSpans(FINDER_MENUS)], ["w", 800], ["go", "d-app"], ["cl", "d-app", "run"], ["txt", "mb-app", A], ["txt", "mb-menus", menuSpans(OFFICE_MENUS)], ["on", "app"], ["w", 1000]]],

      [mdesk(c, macOffice(c) + menu("cm-my", [["<small>Developer Add-ins</small>"], [`<span style="display:flex;gap:8px;align-items:center"><i class="m-dq">${NIB}</i>qalamly</span>`, "dq"], "-", ["See My Add-ins…"]]), { app: A, menus: OFFICE_MENUS, run: ["finder", "app"] }),
        [["w", 400], ["go", "t-ins"], ["one", "t-ins", "on"], ["off", "rib-home"], ["on", "rib-ins"], ["w", 600], ["go", "myadd"], ["menu", "cm-my"], ["w", 500], ["go", "dq"], ["off", "cm-my"], ["w", 300]]],

      [mdesk(c, macOffice(c, { ins: true }), { app: A, menus: OFFICE_MENUS, run: ["finder", "app"] }),
        [["w", 300], ["on", "pane"], ["w", 600], ["m", "pmsg"], ["w", 300], ["key", L.ready, "ok"], ["w", 2200]]],
    ].map(([html, steps]) => ({ html, steps: expand(steps) }));
  }

  const PAD_IN = 350, PAD_OUT = 1100;
  const dur = (s) => ({ m: 650, c: 300, r: 300, d: 450, key: 950, w: s[1] || 0, t: 300 + (s[3] || 110) * (s[2] || "").length }[s[0]] || 0);

  /* ─── player ─── */
  /* `ext` (install.js) brings its own scenes and captions and picks the app, the system and the language
     of the simulated screen: { app(), mac(), ui(), scenes(c), steps(), loc(el), onStep(i), onEnd() }. */
  function mount(root, ext) {
    const lang = (root.closest("[lang]") || document.documentElement).getAttribute("lang") || "uz";
    const os = root.dataset.wg === "mac" ? "mac" : "win";
    let L = Object.assign({}, TX[lang] || TX.uz, os === "mac" ? (MX[lang] || MX.uz) : {});
    const PLAY = '<svg viewBox="0 0 24 24"><path d="M7 4.5v15l12.5-7.5z" fill="currentColor"/></svg>';
    const PAUSE = '<svg viewBox="0 0 24 24"><path d="M7 4h3.5v16H7zM13.5 4H17v16h-3.5z" fill="currentColor"/></svg>';
    const REPLAY = '<svg viewBox="0 0 24 24"><path d="M4 12a8 8 0 1 0 2.4-5.7M4 4v4.5h4.5" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
    const FS = '<svg viewBox="0 0 24 24"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/></svg>';

    root.innerHTML = `<div class="wg-head"><div class="wg-title"><i></i>${L.title}<span style="color:#8d929b;font-weight:500">· ${L.sub}</span></div>
        <div class="wg-seg" role="tablist"><button type="button" data-app="word" class="on">Word</button><button type="button" data-app="excel">Excel</button><button type="button" data-app="ppt">PowerPoint</button></div></div>
      <div class="wg-frame" tabindex="0" role="img"><div class="wg-screen"></div><button type="button" class="wg-big" aria-label="${L.play}"><span>${PLAY}</span></button></div>
      <div class="wg-ctrl"><button type="button" class="wg-pp" aria-label="${L.play}">${PLAY}</button><div class="wg-bar"></div><span class="wg-time">0:00</span><button type="button" class="wg-fs" aria-label="${L.fs}" title="${L.fs}">${FS}</button></div>
      <div class="wg-cap" aria-live="polite"><b></b><span></span></div>
      <ol class="wg-ch"></ol><p class="wg-note">${L.note}</p>`;
    const $ = (s) => root.querySelector(s);
    const frame = $(".wg-frame"), screen = $(".wg-screen"), big = $(".wg-big"), pp = $(".wg-pp"), bar = $(".wg-bar"), time = $(".wg-time"), chs = $(".wg-ch");
    screen.classList.toggle("macos", os === "mac");
    if (ext) root.classList.add("ext");
    const loc = (el) => ext && ext.loc(el);
    let scale = 1, app = "word", list = [], durs = [], total = 0;
    let si = 0, inT = 0, playing = false, started = false, ended = false, token = 0;
    let cx = 400, cy = 250, cur, keyBox;

    // On a narrow frame the whole 800px screen is too small to read, so the "camera" zooms in
    // and follows the cursor, as screencasts do; wide frames show the whole screen.
    let base = 1, zoom = 1, camX = 400, camY = 250;
    const fit = () => {
      base = frame.clientWidth / 800 || 1;
      zoom = frame.clientWidth < 620 ? Math.min(2, Math.max(1, 0.68 / base)) : 1;
      scale = base * zoom;
      camera(true);
    };
    function camera(snap) {
      const hw = 400 / zoom, hh = 250 / zoom;
      const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
      const tx = clamp(cx + 20, hw, 800 - hw), ty = clamp(cy + 10, hh, 500 - hh);
      if (snap) { camX = tx; camY = ty; } else { camX += (tx - camX) * 0.09; camY += (ty - camY) * 0.09; }
      screen.style.transform = zoom === 1 ? `scale(${scale})` : `scale(${scale}) translate(${(hw - camX).toFixed(2)}px,${(hh - camY).toFixed(2)}px)`;
    }
    new ResizeObserver(fit).observe(frame);
    fit();

    const fmt = (ms) => { const s = Math.round(ms / 1000); return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, "0")}`; };
    // A Mac container's folder is spelled its own way (com.microsoft.Powerpoint).
    const fill = (s) => s.replace(/com\.microsoft\.\{app\}/g, `com.microsoft.${appOf(app).box}`).replace(/\{app\}/g, appOf(app).A).replace(/\{file\}/g, appOf(app).file).replace(/\{btn\}/g, L.btn[app]);

    function build() {
      if (ext) {
        app = ext.app();
        L = Object.assign({}, L, TX[ext.ui()] || TX.en, { steps: ext.steps() });
        screen.classList.toggle("macos", ext.mac());
      }
      const c = { app, A: appOf(app).A, file: appOf(app).file, L };
      list = ext ? ext.scenes(c) : os === "mac" ? macScenes(c) : scenes(c);
      durs = list.map((s) => PAD_IN + PAD_OUT + s.steps.reduce((a, x) => a + dur(x), 0));
      total = durs.reduce((a, b) => a + b, 0);
      bar.innerHTML = durs.map((d) => `<span style="flex:${d}"><i></i></span>`).join("");
      chs.innerHTML = L.steps.map((s, i) => `<li><button type="button" data-i="${i}"><span><b>${fill(s[0])}.</b> ${fill(s[1])}</span></button></li>`).join("");
    }

    function render(i) {
      screen.innerHTML = list[i].html + '<div class="wg-key"></div><svg class="wg-cur" viewBox="0 0 20 26"><path d="M2 2v19l5-4.5 3.4 7.3 3-1.4-3.3-7.1H17z" fill="#fff" stroke="#000" stroke-width="1.3" stroke-linejoin="round"/></svg>';
      loc(screen);
      cur = screen.querySelector(".wg-cur"); keyBox = screen.querySelector(".wg-key");
      place();
      $(".wg-cap b").textContent = `${i + 1}/${list.length}`;
      $(".wg-cap span").innerHTML = fill(L.steps[i][1]);
      chs.querySelectorAll("li").forEach((li, j) => { li.classList.toggle("on", j === i); li.classList.toggle("done", j < i); });
      if (ext) ext.onStep(i, started);
    }
    const place = () => { cur.style.transform = `translate(${cx - 2}px,${cy - 2}px)`; };

    function paint() {
      if (zoom !== 1) camera(false);
      const segs = bar.children;
      for (let j = 0; j < segs.length; j++) segs[j].firstChild.style.width = (j < si ? 100 : j > si ? 0 : Math.min(100, inT / durs[j] * 100)) + "%";
      let before = 0; for (let j = 0; j < si; j++) before += durs[j];
      time.textContent = `${fmt(Math.min(total, before + inT))} / ${fmt(total)}`;
    }

    function setPlaying(v) {
      playing = v;
      root.classList.toggle("playing", v);
      pp.innerHTML = v ? PAUSE : PLAY; pp.setAttribute("aria-label", v ? L.pause : L.play);
      big.classList.remove("replay"); big.firstChild.innerHTML = PLAY;
    }

    // Wait `ms` of playing time, calling f(progress) each frame; rejects with STOP when superseded.
    function span(ms, f) {
      const my = token;
      return new Promise((res, rej) => {
        let t = 0, last = performance.now();
        const tick = (now) => {
          if (my !== token) return rej(STOP);
          const dt = Math.min(now - last, 50); last = now;
          if (playing && !root.offsetParent && !document.fullscreenElement && !root.classList.contains("max")) setPlaying(false); // its language tab was hidden
          if (playing) { const d = Math.min(dt, ms - t); t += d; inT += d; }
          if (f) f(ms ? Math.min(1, t / ms) : 1);
          paint();
          if (t >= ms) res(); else requestAnimationFrame(tick);
        };
        requestAnimationFrame(tick);
      });
    }

    const q = (k) => screen.querySelector(`[data-k="${k}"]`);
    const ease = (p) => (p < 0.5 ? 4 * p * p * p : 1 - Math.pow(-2 * p + 2, 3) / 2);
    let target = null;
    function ring(right) {
      const r = document.createElement("div");
      r.className = "wg-ring" + (right ? " r" : "");
      r.style.left = cx + "px"; r.style.top = cy + "px";
      screen.appendChild(r); setTimeout(() => r.remove(), 500);
      if (target) { const t = target; t.classList.add("k-act"); setTimeout(() => t.classList.remove("k-act"), 160); }
    }

    async function step(s) {
      const [o, a, b, c2] = s, el = a ? q(a) : null;
      switch (o) {
        case "m": {
          const r = el.getBoundingClientRect(), sr = screen.getBoundingClientRect();
          const tx = (r.left + r.width / 2 - sr.left) / scale + (b || 0), ty = (r.top + r.height / 2 - sr.top) / scale + (c2 || 0);
          const x0 = cx, y0 = cy;
          screen.querySelectorAll(".hov").forEach((h) => h.classList.remove("hov"));
          await span(dur(s), (p) => { const e = ease(p); cx = x0 + (tx - x0) * e; cy = y0 + (ty - y0) * e; place(); });
          target = el;
          if (el.matches(".mi, .rbig, .bs-l span, .m-bar span")) el.classList.add("hov");
          break;
        }
        case "c": case "r": ring(o === "r"); await span(dur(s)); break;
        case "d": ring(); await span(150); ring(); await span(300); break;
        case "on": el.classList.add("on"); break;
        case "off": el.classList.remove("on"); break;
        case "cl": el.classList.toggle(b, c2 !== false); break;
        case "one": for (const x of el.parentElement.children) x.classList.toggle(b, x === el); break;
        case "txt": el.innerHTML = b; loc(el); break;
        case "t": {
          el.innerHTML = '<span class="caret"></span>';
          await span(300);
          for (let n = 1; n <= b.length; n++) { el.innerHTML = b.slice(0, n) + '<span class="caret"></span>'; await span(c2 || 110); }
          break;
        }
        case "key": {
          keyBox.innerHTML = a.split(" + ").map((k) => `<kbd class="${b ? "ok" : ""}">${k}</kbd>`).join("");
          await span(dur(s));
          keyBox.innerHTML = "";
          break;
        }
        case "menu": {
          el.classList.add("on");
          const w = el.offsetWidth, h = el.offsetHeight;
          el.style.left = (cx + w + 4 > 798 ? cx - w : cx + 2) + "px";
          el.style.top = (cy + h + 2 > 462 ? Math.max(4, cy - h) : cy + 2) + "px";
          break;
        }
        case "drop": { // a menu-bar menu: hangs from its title
          const r = q(b).getBoundingClientRect(), sr = screen.getBoundingClientRect();
          el.classList.add("on");
          el.style.left = Math.max(4, (r.left - sr.left) / scale - 6) + "px"; el.style.top = "22px";
          break;
        }
        case "sub": {
          const p = q(b), m = p.closest(".cm");
          el.classList.add("on");
          el.style.left = (m.offsetLeft + m.offsetWidth - 4) + "px";
          el.style.top = Math.min(462 - el.offsetHeight, m.offsetTop + p.offsetTop - 5) + "px";
          break;
        }
        case "w": await span(a); break;
      }
    }

    async function runFrom(i) {
      token++;
      const my = token;
      started = true; ended = false; fit(); setPlaying(true);
      try {
        for (si = i; si < list.length; si++) {
          inT = 0; render(si);
          await span(PAD_IN);
          for (const s of list[si].steps) await step(s);
          await span(PAD_OUT);
        }
        if (my !== token) return;
        si = list.length - 1; inT = durs[si]; ended = true;
        setPlaying(false); paint();
        big.classList.add("replay"); big.firstChild.innerHTML = REPLAY;
        chs.querySelectorAll("li").forEach((li) => { li.classList.remove("on"); li.classList.add("done"); });
        if (ext) ext.onEnd();
      } catch (e) { if (e !== STOP) throw e; }
    }

    function toggle() {
      if (!started || ended) runFrom(0);
      else setPlaying(!playing);
    }
    function reset() { token++; started = false; ended = false; si = 0; inT = 0; cx = 400; cy = 250; setPlaying(false); build(); render(0); camera(true); paint(); }

    big.addEventListener("click", (e) => { e.stopPropagation(); toggle(); });
    frame.addEventListener("click", toggle);
    pp.addEventListener("click", toggle);
    frame.addEventListener("keydown", (e) => { if (e.key === " " || e.key === "k") { e.preventDefault(); toggle(); } });
    bar.addEventListener("click", (e) => {
      const r = bar.getBoundingClientRect(); let t = (e.clientX - r.left) / r.width * total, j = 0;
      while (j < durs.length - 1 && t > durs[j]) t -= durs[j++];
      runFrom(j);
    });
    chs.addEventListener("click", (e) => { const b = e.target.closest("button[data-i]"); if (b) { runFrom(+b.dataset.i); frame.scrollIntoView({ block: "nearest", behavior: "smooth" }); } });
    root.querySelectorAll(".wg-seg button").forEach((b) => b.addEventListener("click", () => {
      if (b.dataset.app === app) return;
      root.querySelectorAll(".wg-seg button").forEach((x) => x.classList.toggle("on", x === b));
      const was = started; app = b.dataset.app; reset();
      if (was) runFrom(0);
    }));
    // Full screen: the real API where it exists (not on iPhone), else a fixed overlay.
    const setMax = (v) => { root.classList.toggle("max", v); document.documentElement.classList.toggle("wg-lock", v && !document.fullscreenElement); requestAnimationFrame(fit); };
    $(".wg-fs").addEventListener("click", () => {
      if (document.fullscreenElement) return void document.exitFullscreen();
      if (root.classList.contains("max")) return setMax(false);
      const req = root.requestFullscreen || root.webkitRequestFullscreen;
      const p = req ? req.call(root) : null;
      if (p && p.then) p.then(() => setMax(true), () => setMax(true)); else setMax(true);
      if (!started) runFrom(0);
    });
    document.addEventListener("fullscreenchange", () => { if (!document.fullscreenElement && root.classList.contains("max")) setMax(false); });
    document.addEventListener("keydown", (e) => { if (e.key === "Escape" && root.classList.contains("max")) setMax(false); });

    reset();
    return { play: runFrom, reset };
  }

  window.qalamGuide = { mount, expand, desk, menu, view, item, explorer, crumb, office, officeBody, macScenes, NIB, ICON_DOWN, APPS, appOf, rib, spans };
  const init = () => document.querySelectorAll("[data-wg]").forEach((el) => mount(el));
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
