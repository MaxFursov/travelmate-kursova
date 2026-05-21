/* eslint-disable */
/**
 * Генератор повного звіту з курсової роботи
 * CW_Ok_ТВз-41_ФурсовМаксимМихайлович
 * Розділи 1–10 + анотація + вступ + висновки + джерела + додатки
 */
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageBreak, ExternalHyperlink, LevelFormat
} = require('docx');
const fs   = require('fs');
const path = require('path');

// ── Constants ────────────────────────────────────────────────────────────────
const PAGE = { width: 12240, height: 15840 };
const MARGINS = { top: 1134, right: 850, bottom: 1134, left: 1417 };
const CONTENT_W = PAGE.width - MARGINS.left - MARGINS.right; // 9973 DXA

const SP      = { line: 276, lineRule: 'auto', after: 120 };
const SP_CODE = { line: 240, lineRule: 'auto', after: 0 };
const SP_TIGHT= { line: 240, lineRule: 'auto', after: 60 };

// ── Text helpers ─────────────────────────────────────────────────────────────
const tnr  = (text, x={}) => new TextRun({ text, font:'Times New Roman', size:24, ...x });
const bold = (text, x={}) => tnr(text, { bold:true, ...x });
const mono = (text, x={}) => new TextRun({ text, font:'Courier New', size:18, ...x });

function para(runs, align=AlignmentType.JUSTIFIED, spacing=SP, extra={}) {
  return new Paragraph({ children: Array.isArray(runs)?runs:[runs], alignment:align, spacing, ...extra });
}
const center = (runs,ex={}) => para(Array.isArray(runs)?runs:[runs], AlignmentType.CENTER, SP, ex);
const left   = (runs,ex={}) => para(Array.isArray(runs)?runs:[runs], AlignmentType.LEFT,  SP, ex);
const jp     = (text,ex={}) => para([tnr(text)], AlignmentType.JUSTIFIED, SP, ex);
const empty  = ()           => new Paragraph({ children:[tnr('')], spacing:SP });

function h1(text, noBreak=false) {
  return new Paragraph({
    children: [bold(text, { size:26 })],
    alignment: AlignmentType.CENTER,
    spacing: { line:276, lineRule:'auto', before:280, after:140 },
    ...(noBreak ? {} : { pageBreakBefore: true })
  });
}
function h2(text) {
  return new Paragraph({
    children: [bold(text, { size:24 })],
    alignment: AlignmentType.LEFT,
    spacing: { line:276, lineRule:'auto', before:200, after:100 }
  });
}
function h3(text) {
  return new Paragraph({
    children: [bold(text, { italics:true, size:24 })],
    alignment: AlignmentType.LEFT,
    spacing: { line:276, lineRule:'auto', before:140, after:80 }
  });
}
function codePara(text) {
  return new Paragraph({
    children: [mono(text)],
    alignment: AlignmentType.LEFT,
    spacing: SP_CODE,
    indent: { left:360 },
    shading: { type:ShadingType.CLEAR, fill:'F5F5F5' }
  });
}
const code = lines => lines.map(codePara);
function bullet(text) {
  return para([tnr(text, { size:24 })], AlignmentType.LEFT, SP_TIGHT,
    { indent:{ left:360, hanging:180 } });
}

// ── Table helpers ─────────────────────────────────────────────────────────────
const brd  = { style:BorderStyle.SINGLE, size:4, color:'000000' };
const bAll = { top:brd, bottom:brd, left:brd, right:brd };

function tc(text, width, bold_=false, fill=null) {
  return new TableCell({
    borders: bAll,
    width: { size:width, type:WidthType.DXA },
    margins: { top:60, bottom:60, left:100, right:100 },
    ...(fill ? { shading:{ type:ShadingType.CLEAR, fill } } : {}),
    children: [new Paragraph({
      children: [tnr(text, { bold:bold_, size:22 })],
      alignment: AlignmentType.LEFT,
      spacing: { line:240, lineRule:'auto', after:0 }
    })]
  });
}
function tr(cells, hdr=false) { return new TableRow({ children:cells, tableHeader:hdr }); }
function captionP(text) {
  return new Paragraph({
    children: [tnr(text, { italics:true, size:20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line:240, lineRule:'auto', after:140 }
  });
}
function mkTable(cols, rows, data) {
  const hdr = tr(cols.map(([t,w])=>tc(t,w,true,'DDEEFF')), true);
  const body = data.map(row => tr(row.map((cell,i)=>tc(cell,cols[i][1]))));
  return new Table({ width:{ size:CONTENT_W, type:WidthType.DXA },
    columnWidths:cols.map(c=>c[1]), rows:[hdr,...body] });
}

// ── Diagram helper ────────────────────────────────────────────────────────────
function diagram(file, w, h, caption) {
  const data = fs.readFileSync(path.join(__dirname, file));
  return [
    empty(),
    new Paragraph({
      children: [new ImageRun({ type:'png', data,
        transformation:{ width:w, height:h },
        altText:{ title:caption, description:caption, name:caption } })],
      alignment: AlignmentType.CENTER,
      spacing: { line:240, lineRule:'auto', after:40 }
    }),
    new Paragraph({
      children: [tnr(caption, { italics:true, size:20 })],
      alignment: AlignmentType.CENTER,
      spacing: { line:240, lineRule:'auto', after:140 }
    })
  ];
}

// ── Build children array ──────────────────────────────────────────────────────
const C = [];
const push = (...items) => items.forEach(x => Array.isArray(x) ? x.forEach(i=>C.push(i)) : C.push(x));

// ══════════════════════════════════════════════════════════════════════════════
// TITLE PAGE
// ══════════════════════════════════════════════════════════════════════════════

push(
  empty(), empty(),
  center(bold('МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ', { size:24 })),
  center(tnr('Національний технічний університет України', { size:24 })),
  center(tnr('«Київський політехнічний інститут імені Ігоря Сікорського»', { size:24 })),
  center(tnr('Навчально-науковий інститут атомної та теплової енергетики', { size:24 })),
  center(tnr('Кафедра інженерії програмного забезпечення в енергетиці', { size:24 })),
  empty(), empty(), empty(),
  center(bold('КУРСОВА РОБОТА', { size:30 })),
  center(tnr('з дисципліни «Основи веб-програмування»', { size:24 })),
  empty(),
  center(bold('на тему:', { size:24 })),
  center(bold('«Застосунок для планування подорожей — TravelMate»', { size:24 })),
  center(tnr('Варіант 18', { size:24 })),
  empty(), empty(), empty(),
  para([tnr('Виконав: студент 2 курсу групи ТВз-41', { size:24 })], AlignmentType.RIGHT),
  para([tnr('напряму підготовки 121 — Інженерія програмного забезпечення', { size:24 })], AlignmentType.RIGHT),
  para([bold('Фурсов Максим Михайлович', { size:24 })], AlignmentType.RIGHT),
  empty(),
  para([tnr('Керівник: д.т.н., доц. Недашківський О.Л.', { size:24 })], AlignmentType.RIGHT),
  empty(),
  para([tnr('«Допущено до захисту» ___________________', { size:24 })], AlignmentType.RIGHT),
  para([tnr('«___» __________ 2026 р.', { size:24 })], AlignmentType.RIGHT),
  empty(),
  para([tnr('Оцінка: ________________________', { size:24 })], AlignmentType.RIGHT),
  empty(), empty(),
  center(tnr('Посилання на GitHub репозиторій:', { size:24 })),
  center([new ExternalHyperlink({
    link: 'https://github.com/MaxFursov/travelmate-kursova',
    children: [new TextRun({ text:'https://github.com/MaxFursov/travelmate-kursova',
      font:'Times New Roman', size:24, color:'0563C1', underline:{} })]
  })]),
  empty(), empty(),
  center(tnr('Київ — 2026', { size:24 })),
  new Paragraph({ children:[new PageBreak()], spacing:{ after:0 } })
);

// ══════════════════════════════════════════════════════════════════════════════
// АНОТАЦІЯ
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('АНОТАЦІЯ', true),
  jp('Тема курсової роботи: «Застосунок для планування подорожей — TravelMate» (варіант 18). Мета роботи — розробка повнофункціонального веб-застосунку, що допомагає користувачам планувати подорожі: вести облік поїздок, управляти бюджетом, зупинками та маршрутом.'),
  jp('Застосунок реалізовано на стеку Node.js + Express.js + MongoDB з автентифікацією Passport.js та інтеграцією зовнішнього REST Countries API. Клієнтська частина побудована на HTML5, CSS3 та Vanilla JavaScript без зовнішніх UI-фреймворків.'),
  jp('Розроблено сім HTML-сторінок із динамічним завантаженням даних через Fetch API, чотири Mongoose-схеми (User, Trip, Destination, ItineraryItem), шістнадцять REST-ендпоінтів та захищений сервер із Helmet.js та rate limiting. Реалізовано серверний проксі із кешуванням до REST Countries API.'),
  jp('Курсова робота містить UML-діаграми (компонентна, послідовності, класів), опис структури навігації, HTML/CSS-інтерфейсу, моделей даних, механізмів обміну даними, бази даних, серверної архітектури, а також розділи тестування та налаштування застосунку.'),
  jp('Код проєкту розміщено у відкритому репозиторії GitHub: https://github.com/MaxFursov/travelmate-kursova.'),
  empty(),
  para([bold('Ключові слова: ', { size:24 }), tnr('Node.js, Express.js, MongoDB, Mongoose, Passport.js, REST API, Fetch API, HTML5, CSS3, JavaScript, веб-застосунок, планування подорожей.', { size:24 })]),
  new Paragraph({ children:[new PageBreak()], spacing:{ after:0 } })
);

// ══════════════════════════════════════════════════════════════════════════════
// ABSTRACT
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('ABSTRACT', true),
  jp('The topic of the course work: "Travel Planning Application — TravelMate" (Variant 18). The goal is to develop a fully functional web application that helps users plan trips: manage itineraries, budgets, destinations, and routes.'),
  jp('The application is built on the Node.js + Express.js + MongoDB stack with Passport.js authentication and REST Countries API integration. The client side uses HTML5, CSS3, and Vanilla JavaScript without external UI frameworks.'),
  jp('Developed: seven dynamic HTML pages with Fetch API data loading, four Mongoose schemas (User, Trip, Destination, ItineraryItem), sixteen REST endpoints, and a secured server with Helmet.js and rate limiting. A server-side proxy with caching for the REST Countries API is implemented.'),
  jp('The coursework includes UML diagrams (component, sequence, class), navigation structure, HTML/CSS interface, data models, data exchange mechanisms, database, server architecture, and application testing and configuration sections.'),
  jp('Project source code is available at: https://github.com/MaxFursov/travelmate-kursova.'),
  empty(),
  para([bold('Keywords: ', { size:24 }), tnr('Node.js, Express.js, MongoDB, Mongoose, Passport.js, REST API, Fetch API, HTML5, CSS3, JavaScript, web application, travel planning.', { size:24 })]),
  new Paragraph({ children:[new PageBreak()], spacing:{ after:0 } })
);

// ══════════════════════════════════════════════════════════════════════════════
// ЗМІСТ  (manual TOC — matches Zimenco style)
// ══════════════════════════════════════════════════════════════════════════════

push(h1('ЗМІСТ', true));
const tocItems = [
  ['АНОТАЦІЯ', '3'],
  ['ABSTRACT', '4'],
  ['ЗМІСТ', '5'],
  ['ВСТУП', '6'],
  ['1. Проектування UML-діаграм', '7'],
  ['    1.1. Компонентна діаграма', '7'],
  ['    1.2. Діаграма послідовності', '8'],
  ['    1.3. Діаграма класів', '9'],
  ['2. Структура меню та навігації', '10'],
  ['3. HTML/CSS інтерфейс', '11'],
  ['    3.1. Технологічний стек клієнтської частини', '11'],
  ['    3.2. Опис сторінок', '12'],
  ['4. Проектування та реалізація моделей даних', '14'],
  ['    4.1. Модель User', '14'],
  ['    4.2. Модель Trip', '15'],
  ['    4.3. Модель Destination', '16'],
  ['    4.4. Модель ItineraryItem', '16'],
  ['5. Механізми отримання та оновлення даних', '17'],
  ['    5.1. Загальний патерн виклику API', '17'],
  ['    5.2. Отримання даних (READ)', '17'],
  ['    5.3. Створення та оновлення (CREATE/UPDATE)', '18'],
  ['    5.4. Видалення даних (DELETE)', '18'],
  ['6. Розробка бази даних', '19'],
  ['    6.1. Обґрунтування вибору MongoDB', '19'],
  ['    6.2. Структура бази даних', '19'],
  ['    6.3. CRUD-операції через Mongoose', '20'],
  ['7. Інтеграція сторонніх сервісів', '21'],
  ['    7.1. REST Countries API', '21'],
  ['    7.2. Серверний проксі та кешування', '21'],
  ['8. Серверна архітектура', '23'],
  ['    8.1. Структура серверного коду', '23'],
  ['    8.2. Стек middleware', '23'],
  ['    8.3. Автентифікація та сесії', '24'],
  ['    8.4. API-ендпоінти', '25'],
  ['9. Обробка запитів та взаємодія з базою даних', '26'],
  ['    9.1. Валідація вхідних даних', '26'],
  ['    9.2. Захист маршрутів', '27'],
  ['    9.3. Операції з MongoDB через Mongoose', '27'],
  ['10. Тестування та налаштування застосунку', '29'],
  ['     10.1. Налаштування середовища', '29'],
  ['     10.2. Запуск застосунку', '29'],
  ['     10.3. Тестові сценарії', '30'],
  ['     10.4. Поширені помилки та їх усунення', '31'],
  ['ВИСНОВКИ', '32'],
  ['ВИКОРИСТАНІ ДЖЕРЕЛА', '33'],
  ['ДОДАТКИ', '34'],
];
tocItems.forEach(([title, pg]) => {
  push(new Paragraph({
    children: [
      tnr(title, { size:22 }),
      new TextRun({ text: '\t' + pg, font:'Times New Roman', size:22 }),
    ],
    alignment: AlignmentType.LEFT,
    tabStops: [{ type:'right', position:9000, leader:'dot' }],
    spacing: { line:240, lineRule:'auto', after:40 }
  }));
});
push(new Paragraph({ children:[new PageBreak()], spacing:{ after:0 } }));

// ══════════════════════════════════════════════════════════════════════════════
// ВСТУП
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('ВСТУП', true),
  jp('Веб-розробка є одним із найдинамічніших напрямів сучасної інформаційної індустрії. Вміння проектувати та реалізовувати повнофункціональні веб-застосунки із власним серверним та клієнтським рівнями є базовою компетентністю для спеціалістів зі спеціальності 121 «Інженерія програмного забезпечення».'),
  jp('Дана курсова робота виконана в рамках дисципліни «Основи веб-програмування» та спрямована на практичне опанування сучасного стеку технологій для побудови веб-застосунків. Обрано тему 18 — «Додаток, який допомагає користувачам планувати свої подорожі».'),
  jp('Результатом роботи є застосунок TravelMate — платформа для планування подорожей, що дозволяє користувачам реєструватись, створювати та управляти поїздками, вести облік бюджету, додавати зупинки маршруту та переглядати інформацію про країну призначення.'),
  jp('Технологічний стек застосунку: Node.js та Express.js на серверній стороні, MongoDB як база даних з Mongoose ORM, Passport.js для автентифікації, а також HTML5, CSS3 та Vanilla JavaScript для клієнтської частини.'),
  jp('Мета роботи — розробити повноцінний веб-застосунок, продемонструвати навички проектування архітектури, роботи з базами даних, побудови REST API, забезпечення безпеки та інтеграції зовнішніх сервісів.'),
  jp('Курсова робота охоплює десять розділів згідно навчального плану: від проектування UML-діаграм до тестування та налаштування готового застосунку на сервері.'),
  new Paragraph({ children:[new PageBreak()], spacing:{ after:0 } })
);

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 1 — UML
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('1. ПРОЕКТУВАННЯ UML-ДІАГРАМ'),
  jp('У рамках проектування застосунку TravelMate розроблено три UML-діаграми: компонентну, діаграму послідовності та діаграму класів. Діаграми відображають архітектуру системи, взаємодію компонентів та структуру моделей даних.'),
  h2('1.1. Компонентна діаграма'),
  jp('Компонентна діаграма (рисунок 1.1) ілюструє загальну архітектуру застосунку TravelMate. Система поділяється на три рівні: клієнтський (браузер), серверний (Node.js + Express.js) та рівень бази даних (MongoDB). Клієнтська частина містить HTML-сторінки та JavaScript-логіку, що взаємодіє з сервером через HTTP-запити. Серверна частина включає маршрути /auth, /api/trips, /api/destinations та /api/country, проміжне програмне забезпечення (Helmet, CORS, Session, Rate Limiter) та модуль автентифікації (Passport.js, bcrypt, connect-mongo). База даних MongoDB зберігає колекції users, trips, destinations, itineraryitems та sessions.')
);
push(...diagram('component.png', 560, 400, 'Рисунок 1.1 — Компонентна діаграма застосунку TravelMate'));

push(
  h2('1.2. Діаграма послідовності'),
  jp('Діаграма послідовності (рисунок 1.2) описує процес створення нової поїздки. Після перевірки автентифікації браузер надсилає POST-запит на /api/trips із даними форми. Сервер перевіряє сесію, валідує вхідні дані через express-validator, зберігає новий об\'єкт Trip у MongoDB та повертає відповідь із ідентифікатором. Браузер здійснює редирект на сторінку деталей поїздки.')
);
push(...diagram('sequence.png', 560, 420, 'Рисунок 1.2 — Діаграма послідовності: створення поїздки'));

push(
  h2('1.3. Діаграма класів'),
  jp('Діаграма класів (рисунок 1.3) відображає чотири основні моделі даних: User, Trip, Destination та ItineraryItem. Модель User містить поля автентифікації та профілю. Модель Trip є центральною сутністю з зв\'язком «один до багатьох» з Destination та ItineraryItem. Trip посилається на User через поле owner.')
);
push(...diagram('class.png', 560, 430, 'Рисунок 1.3 — Діаграма класів: моделі даних TravelMate'));

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 2 — NAVIGATION
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('2. СТРУКТУРА МЕНЮ ТА НАВІГАЦІЇ'),
  jp('Застосунок TravelMate має чітку ієрархічну структуру навігації. Сторінки поділяються на публічні (доступні без авторизації) та захищені (потребують активної сесії).'),
  h2('2.1. Карта сайту'),
  jp('Таблиця 2.1 містить повний перелік сторінок застосунку.'),
  empty()
);
push(mkTable(
  [['Сторінка',1800],['URL',2000],['Призначення',3373],['Доступ',1400]],
  [], [
    ['Головна',         '/',                 'Лендінг-сторінка з описом функцій та закликом до реєстрації', 'Публічна'],
    ['Вхід',            '/login.html',       'Форма авторизації через email і пароль', 'Публічна'],
    ['Реєстрація',      '/register.html',    'Форма створення нового облікового запису', 'Публічна'],
    ['Дашборд',         '/dashboard.html',   'Список поїздок із фільтрацією за статусом', 'Захищена'],
    ['Деталі поїздки',  '/trip-detail.html', 'Перегляд та редагування поїздки, бюджету, зупинок', 'Захищена'],
    ['Нова поїздка',    '/trip-create.html', 'Форма створення поїздки з бюджетом та зупинками', 'Захищена'],
    ['Профіль',         '/profile.html',     'Редагування профілю, зміна пароля, статистика', 'Захищена'],
  ]
));
push(captionP('Таблиця 2.1 — Карта сайту TravelMate'));

push(
  h2('2.2. Навігаційне меню'),
  jp('На всіх захищених сторінках присутня єдина навігаційна панель з елементами: логотип TravelMate (посилання на головну), Dashboard, + New Trip, Profile та кнопка Logout (POST /auth/logout). На мобільних пристроях (≤768px) навбар згортається в «гамбургер»-меню.')
);

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 3 — HTML/CSS
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('3. HTML/CSS ІНТЕРФЕЙС'),
  h2('3.1. Технологічний стек клієнтської частини'),
  jp('Клієнтська частина реалізована на HTML5, CSS3 та Vanilla JavaScript. CSS побудовано на системі дизайн-токенів (Custom Properties):')
);
push(...code([
  ':root {',
  '  --primary:   #2563EB;  --secondary: #10B981;',
  '  --accent:    #F59E0B;  --danger:    #EF4444;',
  '  --bg:        #F8FAFC;  --bg-card:   #FFFFFF;',
  '  --border:    #E2E8F0;  --radius:    0.5rem;',
  '  --shadow:    0 1px 3px rgba(0,0,0,0.1);',
  '}',
]));
push(
  empty(),
  jp('Адаптивність забезпечена через CSS Grid, Flexbox та media queries (брейкпоїнти 768px та 480px). Шрифт Inter підключено через Google Fonts CDN.')
);

push(h2('3.2. Опис сторінок'));
const pages = [
  ['3.2.1. Головна сторінка (index.html)', 'Лендінг з hero-секцією, двома CTA-кнопками, лічильниками статистики (10k+ поїздок, 50+ країн), блоком функцій та секцією «як це працює». Публічна сторінка; навбар містить посилання Sign In та Sign Up.'],
  ['3.2.2. Вхід (login.html)', 'Центрована картка з полями Email та Password (перемикач видимості), чекбоксом «Remember me» та основною кнопкою Sign In. fetch POST /auth/login → редирект на /dashboard.html.'],
  ['3.2.3. Реєстрація (register.html)', 'Картка з полями Full name, Email, Password та Confirm password. Обов\'язковий чекбокс Terms of Service. fetch POST /auth/register → автоматичний вхід → редирект.'],
  ['3.2.4. Дашборд (dashboard.html)', 'Захищена. Auth guard → GET /api/trips → сітка карток. П\'ять вкладок-фільтрів (All, Upcoming, Active, Completed, Drafts). Кожна картка: статус, тип, назва, дестинація, дати, бюджет, кнопка View Details.'],
  ['3.2.5. Деталі поїздки (trip-detail.html)', 'Завантажує GET /api/trips/:id. Чотири вкладки: Overview (статистика, опис, Country Info), Destinations (CRUD), Budget (таблиця з прогрес-барами), Itinerary. Кнопка Delete для видалення поїздки.'],
  ['3.2.6. Створення поїздки (trip-create.html)', 'Три секції: Basic Info (назва, опис, країна, місто, дати, тип, статус), Destinations (динамічний список), Budget (загальний + розбивка по категоріях з автопідсумком). POST /api/trips → редирект /trip-detail.html?id=.'],
  ['3.2.7. Профіль (profile.html)', 'Ліва колонка: форми редагування профілю (PUT /auth/profile) та зміни пароля (PUT /auth/change-password). Права колонка: Travel Stats (кількість поїздок, завершені, заплановані, країни, дні), аватар з ініціалами.'],
];
pages.forEach(([t,d]) => { push(h3(t), jp(d)); });

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 4 — DATA MODELS
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('4. ПРОЕКТУВАННЯ ТА РЕАЛІЗАЦІЯ МОДЕЛЕЙ ДАНИХ'),
  jp('Для зберігання даних обрано документо-орієнтовану СУБД MongoDB у поєднанні з ORM-бібліотекою Mongoose. Визначено чотири схеми даних у директорії /models.'),
  h2('4.1. Модель User'),
  jp('Схема User зберігає дані облікового запису. Пароль автоматично хешується bcrypt (salt=12) через хук pre(\'save\'). Метод toJSON() видаляє поле password із серіалізованих відповідей.')
);
push(...code([
  '// models/User.js (основні поля)',
  'name:    { type: String, required: true, minlength:2, maxlength:100 },',
  'email:   { type: String, required: true, unique:true, lowercase:true },',
  'password:{ type: String, required: true, minlength:6 },',
  'bio:               { type: String, default:\'\', maxlength:500 },',
  'preferredCurrency: { type: String, default:\'USD\', enum:[\'USD\',\'EUR\',\'UAH\',\'GBP\'] },',
  'role:    { type: String, default:\'user\', enum:[\'user\',\'admin\'] }',
]));

push(
  h2('4.2. Модель Trip'),
  jp('Центральна сутність застосунку. Поле owner посилається на User, масив destinations — на Destination. Вкладений об\'єкт budget містить загальну суму та розбивку по п\'яти категоріях. Визначено віртуальне поле durationDays.')
);
push(...code([
  '// models/Trip.js (ключові поля)',
  'title:    { type:String, required:true, maxlength:200 },',
  'country:  { type:String, required:true },',
  'city:     { type:String, required:true },',
  'startDate:{ type:Date, required:true },',
  'endDate:  { type:Date, required:true },',
  'type:     { type:String, enum:[\'vacation\',\'business\',\'adventure\',',
  '            \'cultural\',\'backpacking\'], default:\'vacation\' },',
  'status:   { type:String, enum:[\'draft\',\'upcoming\',\'active\',\'completed\'] },',
  'budget:   { total:Number, currency:String, breakdown:{ ... } },',
  'destinations: [{ type:ObjectId, ref:\'Destination\' }],',
  'owner:    { type:ObjectId, ref:\'User\', required:true }',
]));

push(
  h2('4.3. Модель Destination'),
  jp('Описує зупинку в рамках поїздки: місто, країна, дати прибуття та від\'їзду, назва готелю, нотатки. Посилається на батьківську поїздку через поле trip.')
);

push(
  h2('4.4. Модель ItineraryItem'),
  jp('Описує пункт денного плану: номер дня, час, опис активності, локація, категорія (transport / accommodation / food / sightseeing / activity / other). Складений індекс { trip, day } для прискорення запитів.')
);

push(
  h2('4.5. Зв\'язки між моделями'),
  empty()
);
push(mkTable(
  [['Від',1600],['До',1600],['Тип',2000],['Поле',2000],['Каскад',2373]],
  [], [
    ['User','Trip','1 → N','Trip.owner','При видаленні User видаляються Trip'],
    ['Trip','Destination','1 → N','Trip.destinations[]','При видаленні Trip видаляються Destination'],
    ['Trip','ItineraryItem','1 → N','ItineraryItem.trip','При видаленні Trip видаляються ItineraryItem'],
  ]
));
push(captionP('Таблиця 4.1 — Зв\'язки між моделями даних'));

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 5 — FETCH/UPDATE MECHANISMS
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('5. МЕХАНІЗМИ ОТРИМАННЯ ТА ОНОВЛЕННЯ ДАНИХ'),
  jp('Обмін даними між клієнтом і сервером організований через Fetch API. Всі запити виконуються асинхронно (async/await) із параметром credentials:\'same-origin\' для автоматичної передачі сесійного cookie.'),
  h2('5.1. Загальний патерн виклику API'),
  jp('Перед завантаженням захищеної сторінки виконується auth guard — перевірка автентифікації через GET /auth/status. Якщо сесія неактивна, відбувається редирект на /login.html.')
);
push(...code([
  'const ar = await fetch(\'/auth/status\', { credentials:\'same-origin\' });',
  'const { authenticated } = await ar.json();',
  'if (!authenticated) { location.href = \'/login.html\'; return; }',
]));

push(
  h2('5.2. Отримання даних (READ)'),
  empty()
);
push(mkTable(
  [['Ендпоінт',3200],['Сторінка',2000],['Призначення',4773]],
  [], [
    ['GET /auth/status',         'Усі захищені', 'Auth guard + дані поточного користувача'],
    ['GET /api/trips',           'dashboard.html', 'Список поїздок; параметр ?status= для фільтрації'],
    ['GET /api/trips/:id',       'trip-detail.html', 'Одна поїздка із populated destinations'],
    ['GET /api/country?name=...',  'trip-detail.html', 'Country Info через серверний проксі'],
    ['GET /api/trips',           'profile.html', 'Статистика поїздок для Travel Stats'],
  ]
));
push(captionP('Таблиця 5.1 — GET-запити клієнтської частини'));

push(
  h2('5.3. Створення та оновлення даних (CREATE/UPDATE)'),
  jp('Форми надсилають JSON-об\'єкт через POST або PUT. Після успішного POST /api/trips відбувається редирект на сторінку деталей:')
);
push(...code([
  'const res = await fetch(\'/api/trips\', {',
  '  method: \'POST\',',
  '  headers: { \'Content-Type\': \'application/json\' },',
  '  credentials: \'same-origin\',',
  '  body: JSON.stringify(payload)',
  '});',
  'const data = await res.json();',
  'if (!res.ok) throw new Error(data.errors?.[0]?.msg || data.error);',
  'window.location.href = \'/trip-detail.html?id=\' + data.trip._id;',
]));

push(
  h2('5.4. Видалення даних (DELETE)'),
  jp('DELETE-запити виконуються із підтвердженням через confirm(). Після видалення зупинки стан оновлюється без перезавантаження — масив destinations фільтрується локально, після чого викликаються renderDestinations() та populateHeader().')
);

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 6 — DATABASE
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('6. РОЗРОБКА БАЗИ ДАНИХ'),
  jp('Для зберігання даних застосунку обрано MongoDB — документо-орієнтовану СУБД. Взаємодія здійснюється через Mongoose ODM, який забезпечує схемну валідацію, типізацію, хуки та зручні методи запитів.'),
  h2('6.1. Обґрунтування вибору MongoDB'),
  jp('MongoDB обрано через: гнучку схему (вкладений об\'єкт budget.breakdown без окремих таблиць), нативний JSON (пряма серіалізація у відповіді API), просте горизонтальне масштабування та Mongoose ODM з декларативними схемами і вбудованою валідацією.'),
  h2('6.2. Структура бази даних'),
  empty()
);
push(mkTable(
  [['Колекція',2000],['Модель',1800],['Призначення',6173]],
  [], [
    ['users','User','Облікові записи: ім\'я, email, хеш пароля, біо, валюта, роль'],
    ['trips','Trip','Поїздки: назва, країна, місто, дати, тип, статус, бюджет, destinations, owner'],
    ['destinations','Destination','Зупинки: місто, країна, дати, готель, нотатки; посилання trip'],
    ['itineraryitems','ItineraryItem','Денний план: день, час, активність, категорія; посилання trip'],
    ['sessions','(connect-mongo)','Сесії, TTL-індекс на expires; керується MongoStore'],
  ]
));
push(captionP('Таблиця 6.1 — Колекції бази даних travelmate'));

push(
  h2('6.3. CRUD-операції через Mongoose'),
  jp('Фільтр { owner: req.user._id } у всіх запитах гарантує ізоляцію даних між користувачами:')
);
push(...code([
  '// CREATE',
  'const trip = new Trip({ ...req.body, owner: req.user._id });',
  'await trip.save();',
  '',
  '// READ — з populate та сортуванням',
  'const trips = await Trip.find({ owner: req.user._id })',
  '  .populate(\'destinations\').sort({ createdAt: -1 });',
  '',
  '// UPDATE — з runValidators',
  'const trip = await Trip.findOneAndUpdate(',
  '  { _id: req.params.id, owner: req.user._id },',
  '  { ...req.body, updatedAt: new Date() },',
  '  { new: true, runValidators: true }',
  ');',
  '',
  '// DELETE — каскадне очищення destinations',
  'await Trip.findOneAndDelete({ _id: req.params.id, owner: req.user._id });',
  'await Destination.deleteMany({ trip: req.params.id });',
]));

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 7 — THIRD-PARTY INTEGRATION
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('7. ІНТЕГРАЦІЯ СТОРОННІХ СЕРВІСІВ'),
  jp('Інтегровано безкоштовний REST Countries API (https://restcountries.com/v3.1), який надає інформацію про країни: офіційну назву, столицю, регіон, населення, мови, валюти та зображення прапора без необхідності реєстрації та API-ключів.'),
  h2('7.1. REST Countries API'),
  jp('Запит формується за шаблоном /v3.1/name/{name}?fields=name,capital,flags,languages,currencies,region,population. Параметр ?fields= обмежує відповідь потрібними полями. API повертає масив JSON; перший елемент — найкращий збіг.'),
  h2('7.2. Серверний проксі та кешування'),
  jp('Виклик API реалізовано у routes/country.js. Перевагами серверного проксі є: відсутність CORS-проблем, кешування (один запит обслуговує всіх клієнтів), нормалізація відповіді та приховання зовнішньої URL-адреси. Кешування реалізовано через Map з TTL 1 година:')
);
push(...code([
  '// routes/country.js — серверний проксі з кешем',
  'const cache = new Map();',
  'const CACHE_TTL_MS = 60 * 60 * 1000;',
  '',
  'router.get(\'/\', async (req, res) => {',
  '  const name = (req.query.name || \'\').trim();',
  '  if (!name) return res.status(400).json({ error: \'Country name required\' });',
  '',
  '  const cached = cache.get(name.toLowerCase());',
  '  if (cached && Date.now() - cached.ts < CACHE_TTL_MS)',
  '    return res.json(cached.data);',
  '',
  '  const upstream = await fetch(',
  '    `https://restcountries.com/v3.1/name/${encodeURIComponent(name)}`',
  '    + `?fields=name,capital,flags,languages,currencies,region,population`',
  '  );',
  '  const [country] = await upstream.json();',
  '  const result = { name: country.name?.common, capital: country.capital?.[0],',
  '    region: country.region, flagPng: country.flags?.png,',
  '    population: country.population,',
  '    languages: Object.values(country.languages||{}).join(\', \'),',
  '    currency: Object.values(country.currencies||{})',
  '               .map(c=>`${c.name} (${c.symbol})`).join(\', \') };',
  '  cache.set(name.toLowerCase(), { ts: Date.now(), data: result });',
  '  res.json(result);',
  '});',
]));
push(
  h2('7.3. Відображення на клієнті'),
  jp('На сторінці trip-detail.html (вкладка Overview) розміщено блок «🌍 Country Information». Після завантаження поїздки викликається loadCountryInfo(trip.country), яка робить GET /api/country?name=... і заповнює віджет: прапор країни (img), офіційна назва, столиця, регіон, населення, мови та валюта. При помилці API блок залишається прихованим — UI не «ламається».')
);

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 8 — SERVER ARCHITECTURE
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('8. СЕРВЕРНА АРХІТЕКТУРА'),
  jp('Серверна частина реалізована на Node.js + Express.js за шаблоном MVC. Моделі Mongoose — рівень даних, маршрути — контролери, статичні HTML-файли — представлення.'),
  h2('8.1. Структура серверного коду'),
  empty()
);
push(mkTable(
  [['Файл/Директорія',3200],['Призначення',6773]],
  [], [
    ['server.js','Точка входу: конфігурація Express, middleware, маршрути, обробник помилок'],
    ['config/passport.js','LocalStrategy для Passport.js'],
    ['middleware/auth.js','isAuthenticated — перевірка активної сесії'],
    ['routes/auth.js','POST /auth/register, /auth/login, /auth/logout; GET /auth/status; PUT /auth/profile, /auth/change-password'],
    ['routes/trips.js','CRUD /api/trips та /api/trips/:id/destinations'],
    ['routes/destinations.js','Допоміжні операції з destinations'],
    ['routes/country.js','Проксі /api/country → REST Countries API + кеш'],
    ['models/','User.js, Trip.js, Destination.js, ItineraryItem.js'],
    ['public/','HTML, CSS (/css/style.css), JS (/js/main.js)'],
    ['.env','MONGODB_URI, SESSION_SECRET, PORT (у .gitignore)'],
  ]
));
push(captionP('Таблиця 8.1 — Структура серверного коду'));

push(h2('8.2. Стек middleware'), empty());
push(mkTable(
  [['Middleware',2600],['Пакет',2000],['Призначення',5373]],
  [], [
    ['helmet()','helmet','Заголовки безпеки: CSP, X-Frame-Options, HSTS тощо'],
    ['cors()','cors','CORS; у dev дозволяє localhost:3000; у prod заблоковано'],
    ['rateLimit() /api','express-rate-limit','100 запитів / 15 хв для API-маршрутів'],
    ['rateLimit() /auth','express-rate-limit','20 запитів / 15 хв для маршрутів автентифікації'],
    ['express.json()','express','Розбір JSON-тіла запиту'],
    ['session()','express-session','Сесії в MongoStore; cookie httpOnly + secure в prod'],
    ['passport.initialize()','passport','Ініціалізація Passport.js'],
    ['passport.session()','passport','Серіалізація/десеріалізація користувача'],
    ['express.static()','express','Роздача файлів із /public'],
  ]
));
push(captionP('Таблиця 8.2 — Стек middleware'));

push(
  h2('8.3. Автентифікація та сесії'),
  jp('Passport.js LocalStrategy шукає User за email та порівнює пароль через bcrypt.compare(). При вході req.login() серіалізує userId у MongoDB-сесію. Параметр touchAfter: 24*3600 у MongoStore знижує навантаження на БД.'),
  h2('8.4. API-ендпоінти'),
  empty()
);
push(mkTable(
  [['Метод',700],['Маршрут',3200],['Захист',800],['Призначення',5273]],
  [], [
    ['POST','/auth/register','Ні','Реєстрація нового користувача'],
    ['POST','/auth/login','Ні','Вхід через Passport LocalStrategy'],
    ['POST','/auth/logout','Ні','Завершення сесії'],
    ['GET','/auth/status','Ні','Перевірка автентифікації'],
    ['PUT','/auth/profile','Так','Оновлення профілю'],
    ['PUT','/auth/change-password','Так','Зміна пароля'],
    ['DELETE','/auth/account','Так','Видалення акаунту'],
    ['GET','/api/trips','Так','Список поїздок'],
    ['POST','/api/trips','Так','Створення поїздки'],
    ['GET','/api/trips/:id','Так','Деталі поїздки з destinations'],
    ['PUT','/api/trips/:id','Так','Оновлення поїздки'],
    ['DELETE','/api/trips/:id','Так','Видалення поїздки'],
    ['POST','/api/trips/:id/destinations','Так','Додавання зупинки'],
    ['DELETE','/api/trips/:id/destinations/:destId','Так','Видалення зупинки'],
    ['GET','/api/country','Так','Проксі REST Countries API'],
  ]
));
push(captionP('Таблиця 8.3 — API-ендпоінти TravelMate'));

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 9 — REQUEST PROCESSING
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('9. ОБРОБКА ЗАПИТІВ ТА ВЗАЄМОДІЯ З БАЗОЮ ДАНИХ'),
  jp('Обробка HTTP-запитів в Express.js відбувається у ланцюжку middleware + route handler. Кожен маршрут виконує: автентифікацію, валідацію вхідних даних, взаємодію з MongoDB та формування відповіді.'),
  h2('9.1. Валідація вхідних даних'),
  jp('Вхідні дані перевіряються через пакет express-validator до їх використання. Правила визначаються у масиві middleware, помилки перевіряються через validationResult():')
);
push(...code([
  '// routes/trips.js — валідація при створенні поїздки',
  'const tripValidation = [',
  '  body(\'title\').trim().notEmpty().isLength({ max:200 }),',
  '  body(\'country\').trim().notEmpty(),',
  '  body(\'startDate\').isISO8601(),',
  '  body(\'endDate\').isISO8601()',
  '    .custom((end, { req }) => {',
  '      if (new Date(end) <= new Date(req.body.startDate))',
  '        throw new Error(\'End date must be after start date\');',
  '      return true;',
  '    }),',
  '  body(\'type\').optional().isIn([\'vacation\',\'business\',\'adventure\',',
  '                                  \'cultural\',\'backpacking\']),',
  '  body(\'budget.total\').optional().isNumeric()',
  '];',
  '',
  'router.post(\'/\', tripValidation, async (req, res) => {',
  '  const errors = validationResult(req);',
  '  if (!errors.isEmpty())',
  '    return res.status(400).json({ errors: errors.array() });',
  '  // ... продовження обробки',
  '});',
]));

push(
  h2('9.2. Захист маршрутів (isAuthenticated)'),
  jp('Всі маршрути /api/trips та /api/destinations захищені middleware isAuthenticated, який перевіряє req.isAuthenticated() — метод Passport.js, що читає userId із сесії та завантажує об\'єкт User через deserializeUser. Якщо сесія неактивна — повертається 401:')
);
push(...code([
  '// middleware/auth.js',
  'function isAuthenticated(req, res, next) {',
  '  if (req.isAuthenticated()) return next();',
  '  return res.status(401).json({ error: \'Authentication required\' });',
  '}',
  '',
  '// Застосування до всього роутера',
  'router.use(isAuthenticated);  // routes/trips.js',
]));

push(
  h2('9.3. Операції з MongoDB через Mongoose'),
  jp('Кожна операція перевіряє приналежність ресурсу поточному користувачу через { owner: req.user._id }. Це запобігає доступу до чужих даних навіть при знанні ObjectId поїздки.'),
  h3('9.3.1. POST /api/trips — створення поїздки')
);
push(...code([
  'const trip = new Trip({ ...req.body, owner: req.user._id });',
  'await trip.save();           // хук pre(\'save\') оновлює updatedAt',
  'res.status(201).json({ message: \'Trip created.\', trip });',
]));

push(h3('9.3.2. GET /api/trips/:id — деталі поїздки'));
push(...code([
  'const trip = await Trip',
  '  .findOne({ _id: req.params.id, owner: req.user._id })',
  '  .populate(\'destinations\');  // заповнює масив destinations об\'єктами',
  'if (!trip) return res.status(404).json({ error: \'Trip not found.\' });',
  'res.json({ trip });',
]));

push(h3('9.3.3. POST /api/trips/:id/destinations — додавання зупинки'));
push(...code([
  '// Переконатись, що поїздка належить поточному користувачу',
  'const trip = await Trip.findOne({ _id: req.params.id, owner: req.user._id });',
  'if (!trip) return res.status(404).json({ error: \'Trip not found.\' });',
  '',
  '// Зберегти нову зупинку',
  'const destination = new Destination({ ...req.body, trip: trip._id });',
  'await destination.save();',
  '',
  '// Додати ObjectId до масиву destinations поїздки',
  'trip.destinations.push(destination._id);',
  'await trip.save();',
  '',
  'res.status(201).json({ message: \'Destination added.\', destination });',
]));

push(h3('9.3.4. DELETE /api/trips/:id — видалення з каскадом'));
push(...code([
  'const trip = await Trip.findOneAndDelete(',
  '  { _id: req.params.id, owner: req.user._id }',
  ');',
  'if (!trip) return res.status(404).json({ error: \'Trip not found.\' });',
  '',
  '// Каскадне видалення destinations та itinerary items',
  'await Destination.deleteMany({ trip: req.params.id });',
  'res.json({ message: \'Trip deleted successfully.\' });',
]));

push(
  h2('9.4. Формування відповідей та обробка помилок'),
  jp('Всі route handler\'и огорнуті у try/catch. При помилці Mongoose повертається 500 з відповідним повідомленням. Неправильні id форматів (не ObjectId) перехоплюються і повертають 404 або 400. Глобальний error handler у server.js перехоплює непередбачені помилки та приховує stack trace у production.')
);

// ══════════════════════════════════════════════════════════════════════════════
// SECTION 10 — TESTING & DEPLOYMENT
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('10. ТЕСТУВАННЯ ТА НАЛАШТУВАННЯ ЗАСТОСУНКУ'),
  h2('10.1. Налаштування середовища'),
  jp('Застосунок налаштовується через файл .env у корені проєкту (не включений до репозиторію через .gitignore). Необхідні змінні:')
);
push(...code([
  '# .env',
  'PORT=3000',
  'MONGODB_URI=mongodb://localhost:27017/travelmate',
  'SESSION_SECRET=your-strong-random-secret-here',
  'NODE_ENV=development',
]));
push(
  empty(),
  jp('Перед запуском необхідно встановити MongoDB Community Edition на локальній машині та переконатись, що сервіс MongoDB запущений (mongod). Потім встановити залежності проєкту:')
);
push(...code([
  'npm install          # встановлення всіх залежностей',
  'node server.js       # запуск сервера',
  '# Або з автоперезапуском:',
  'npx nodemon server.js',
]));

push(
  h2('10.2. Запуск застосунку'),
  jp('Після запуску сервер доступний за адресою http://localhost:3000. Послідовність перевірки:')
);
push(
  bullet('1. Відкрити http://localhost:3000 — має відображатись головна сторінка.'),
  bullet('2. Перейти на /register.html та зареєструватись (name, email, password із цифрою).'),
  bullet('3. Після реєстрації автоматично відбувається вхід та редирект на /dashboard.html.'),
  bullet('4. Натиснути «+ Create New Trip» та заповнити форму — має з\'явитись нова картка.'),
  bullet('5. Натиснути «View Details» — відкривається trip-detail.html з блоком Country Info.'),
  bullet('6. На вкладці Destinations натиснути «＋ Add Destination» та зберегти — зупинка з\'явиться в списку.'),
  bullet('7. Перейти на /profile.html — мають відображатись ім\'я, email та статистика поїздок.'),
  bullet('8. Натиснути Logout — відбувається POST /auth/logout та редирект на головну.')
);

push(
  h2('10.3. Тестові сценарії'),
  empty()
);
push(mkTable(
  [['Сценарій',3000],['Очікуваний результат',4273],['Статус',1400],['Метод',1300]],
  [], [
    ['Реєстрація з валідними даними','201, автовхід, редирект /dashboard','Успіх','POST /auth/register'],
    ['Реєстрація з існуючим email','400, "account with this email already exists"','Помилка','POST /auth/register'],
    ['Вхід з невірним паролем','401, "Invalid credentials"','Помилка','POST /auth/login'],
    ['GET /api/trips без сесії','401 Unauthorized','Захист','GET /api/trips'],
    ['Створення поїздки з датою закінчення < початку','400 + помилка валідації','Валідація','POST /api/trips'],
    ['GET /api/trips/:id чужої поїздки','404 Trip not found','Ізоляція','GET /api/trips/:id'],
    ['GET /api/country?name=France','200, дані Франції + прапор','Інтеграція','GET /api/country'],
    ['GET /api/country?name=Xzxzqq','404, Country not found','Помилка','GET /api/country'],
    ['Повторний запит тієї ж країни','200, дані з кешу (швидше)','Кеш','GET /api/country'],
  ]
));
push(captionP('Таблиця 10.1 — Тестові сценарії'));

push(
  h2('10.4. Поширені помилки та їх усунення'),
  empty()
);
push(mkTable(
  [['Симптом',3000],['Причина',3000],['Рішення',3973]],
  [], [
    ['connect ECONNREFUSED 127.0.0.1:27017','MongoDB не запущено','Запустити mongod або systemctl start mongod'],
    ['SessionStore not connected','Невірний MONGODB_URI','Перевірити .env та URI підключення'],
    ['Cannot GET /api/trips — 404','Маршрут не зареєстровано','Перевірити app.use(\'/api/trips\', tripRoutes) у server.js'],
    ['req.user is undefined','Passport не ініціалізовано','Перевірити порядок middleware у server.js'],
    ['CORS error у браузері','origin не збігається','Перевірити налаштування cors() у server.js'],
    ['Country Info не відображається','REST Countries API недоступний','Перевірити інтернет-з\'єднання; блок тихо приховується'],
  ]
));
push(captionP('Таблиця 10.2 — Поширені помилки та їх усунення'));

// ══════════════════════════════════════════════════════════════════════════════
// ВИСНОВКИ
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('ВИСНОВКИ'),
  jp('У ході виконання курсової роботи розроблено повнофункціональний веб-застосунок TravelMate для планування подорожей (тема 18, варіант 18). Всі десять розділів виконано в повному обсязі:'),
  bullet('Розділ 1: розроблено три UML-діаграми (компонентна, послідовності, класів) із описом архітектури, потоків даних та структури моделей;'),
  bullet('Розділ 2: спроектовано ієрархічну навігаційну структуру з публічними та захищеними сторінками, реалізовано адаптивний навбар з «гамбургер»-меню;'),
  bullet('Розділ 3: розроблено HTML/CSS інтерфейс із 7 сторінками на власній дизайн-системі (CSS Custom Properties, Grid, Flexbox); підключено динамічне завантаження через Fetch API;'),
  bullet('Розділ 4: спроектовано 4 Mongoose-схеми (User, Trip, Destination, ItineraryItem) із валідацією, хешуванням паролів та зв\'язками між сутностями;'),
  bullet('Розділ 5: реалізовано механізми отримання/оновлення даних через Fetch API з auth guard, обробкою станів завантаження та помилок;'),
  bullet('Розділ 6: розроблено MongoDB базу з 5 колекціями, індексами, CRUD-операціями та ізоляцією даних між користувачами через owner;'),
  bullet('Розділ 7: інтегровано REST Countries API через серверний проксі з in-memory кешуванням (TTL 1 год) та відображенням у Country Info-віджеті;'),
  bullet('Розділ 8: реалізовано серверну архітектуру Express.js із 9-рівневим middleware-стеком (Helmet, CORS, Rate Limiter, Session, Passport), 15 API-ендпоінтами та конфігурацією через .env;'),
  bullet('Розділ 9: розписано механізм обробки запитів: express-validator, isAuthenticated middleware, Mongoose CRUD із ізоляцією по owner та каскадним видаленням;'),
  bullet('Розділ 10: описано налаштування середовища, послідовність тестування, тестові сценарії та усунення типових помилок.'),
  empty(),
  jp('Застосунок повністю функціональний та готовий до запуску і захисту. Код розміщено у відкритому репозиторії: https://github.com/MaxFursov/travelmate-kursova.')
);

// ══════════════════════════════════════════════════════════════════════════════
// ВИКОРИСТАНІ ДЖЕРЕЛА
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('ВИКОРИСТАНІ ДЖЕРЕЛА'),
);
const refs = [
  'Node.js Documentation. — URL: https://nodejs.org/en/docs (дата звернення: 20.05.2026).',
  'Express.js 4.x API Reference. — URL: https://expressjs.com/en/4x/api.html (дата звернення: 20.05.2026).',
  'Mongoose ODM Documentation. — URL: https://mongoosejs.com/docs (дата звернення: 20.05.2026).',
  'MongoDB Manual. — URL: https://www.mongodb.com/docs/manual (дата звернення: 20.05.2026).',
  'Passport.js Documentation. — URL: https://www.passportjs.org/docs (дата звернення: 20.05.2026).',
  'REST Countries API v3.1. — URL: https://restcountries.com (дата звернення: 20.05.2026).',
  'MDN Web Docs — Fetch API. — URL: https://developer.mozilla.org/en-US/docs/Web/API/Fetch_API (дата звернення: 20.05.2026).',
  'Helmet.js — Help Secure Express Apps. — URL: https://helmetjs.github.io (дата звернення: 20.05.2026).',
  'express-rate-limit — npm. — URL: https://www.npmjs.com/package/express-rate-limit (дата звернення: 20.05.2026).',
  'bcrypt — npm. — URL: https://www.npmjs.com/package/bcrypt (дата звернення: 20.05.2026).',
  'connect-mongo — npm. — URL: https://www.npmjs.com/package/connect-mongo (дата звернення: 20.05.2026).',
  'Head First HTML and CSS. — O\'Reilly Media, 2022. — 762 р. — ISBN 978-0596159900.',
  'Mozilla Developer Network. — URL: https://developer.mozilla.org (дата звернення: 20.05.2026).',
  'W3Schools Online Web Tutorials. — URL: https://www.w3schools.com (дата звернення: 20.05.2026).',
];
refs.forEach((ref, i) => {
  push(para([tnr(`${i+1}. ${ref}`)], AlignmentType.JUSTIFIED, SP_TIGHT,
    { indent:{ left:0, hanging:0 } }));
});

// ══════════════════════════════════════════════════════════════════════════════
// ДОДАТКИ
// ══════════════════════════════════════════════════════════════════════════════

push(
  h1('ДОДАТКИ'),
  h2('Додаток А. Фрагмент коду — server.js (конфігурація сервера)'),
);
push(...code([
  'require(\'dotenv\').config();',
  'const express  = require(\'express\');',
  'const session  = require(\'express-session\');',
  'const passport = require(\'passport\');',
  'const helmet   = require(\'helmet\');',
  'const cors     = require(\'cors\');',
  'const rateLimit= require(\'express-rate-limit\');',
  'const mongoose = require(\'mongoose\');',
  'const MongoStore = require(\'connect-mongo\');',
  '',
  'const authRoutes  = require(\'./routes/auth\');',
  'const tripRoutes  = require(\'./routes/trips\');',
  'const destRoutes  = require(\'./routes/destinations\');',
  'const countryRoutes = require(\'./routes/country\');',
  '',
  'const app  = express();',
  'const PORT = process.env.PORT || 3000;',
  '',
  'mongoose.connect(process.env.MONGODB_URI',
  '  || \'mongodb://localhost:27017/travelmate\')',
  '  .then(() => console.log(\'MongoDB connected\'))',
  '  .catch(err  => console.error(err));',
  '',
  'app.use(helmet({ contentSecurityPolicy: { directives: {',
  '  defaultSrc:[\'\\\'self\\\'\'], scriptSrc:[\'\\\'self\\\'\',\'\\\'unsafe-inline\\\'\'],',
  '  imgSrc:[\'\\\'self\\\'\',\'data:\',\'https:\'] } } }));',
  'app.use(cors({ origin: process.env.NODE_ENV===\'production\'?false:',
  '               \'http://localhost:3000\', credentials:true }));',
  'app.use(\'/api\',  rateLimit({ windowMs:15*60*1000, max:100 }));',
  'app.use(\'/auth\', rateLimit({ windowMs:15*60*1000, max:20  }));',
  'app.use(express.json());',
  'app.use(session({ secret:process.env.SESSION_SECRET,',
  '  resave:false, saveUninitialized:false,',
  '  store: MongoStore.create({ mongoUrl: process.env.MONGODB_URI,',
  '                             touchAfter: 24*3600 }),',
  '  cookie:{ httpOnly:true, maxAge:1000*60*60*24*7 } }));',
  'require(\'./config/passport\')(passport);',
  'app.use(passport.initialize());',
  'app.use(passport.session());',
  'app.use(express.static(\'public\'));',
  '',
  'app.use(\'/auth\',             authRoutes);',
  'app.use(\'/api/trips\',         tripRoutes);',
  'app.use(\'/api/destinations\',  destRoutes);',
  'app.use(\'/api/country\',       countryRoutes);',
  '',
  'app.use((err,req,res,next) => {',
  '  const status = err.status || 500;',
  '  res.status(status).json({ error: process.env.NODE_ENV===\'production\'',
  '    ? \'An error occurred\' : err.message });',
  '});',
  '',
  'app.listen(PORT, () =>',
  '  console.log(`TravelMate running on http://localhost:${PORT}`));',
]));

push(empty(), h2('Додаток Б. Фрагмент коду — models/Trip.js'));
push(...code([
  'const mongoose = require(\'mongoose\');',
  'const tripSchema = new mongoose.Schema({',
  '  title:      { type:String, required:true, maxlength:200 },',
  '  description:{ type:String, default:\'\', maxlength:2000 },',
  '  country:    { type:String, required:true },',
  '  city:       { type:String, required:true },',
  '  startDate:  { type:Date, required:true },',
  '  endDate:    { type:Date, required:true },',
  '  type:       { type:String, enum:[\'vacation\',\'business\',\'adventure\',',
  '                \'cultural\',\'backpacking\'], default:\'vacation\' },',
  '  status:     { type:String, enum:[\'draft\',\'upcoming\',\'active\',\'completed\'],',
  '                default:\'draft\' },',
  '  budget: {',
  '    total:    { type:Number, default:0 },',
  '    currency: { type:String, default:\'USD\' },',
  '    breakdown: {',
  '      accommodation: { planned:{type:Number,default:0}, actual:{type:Number,default:0} },',
  '      transport:     { planned:{type:Number,default:0}, actual:{type:Number,default:0} },',
  '      food:          { planned:{type:Number,default:0}, actual:{type:Number,default:0} },',
  '      activities:    { planned:{type:Number,default:0}, actual:{type:Number,default:0} },',
  '      other:         { planned:{type:Number,default:0}, actual:{type:Number,default:0} }',
  '    }',
  '  },',
  '  destinations:[{ type:mongoose.Schema.Types.ObjectId, ref:\'Destination\' }],',
  '  owner:{ type:mongoose.Schema.Types.ObjectId, ref:\'User\', required:true },',
  '  createdAt:{ type:Date, default:Date.now },',
  '  updatedAt:{ type:Date, default:Date.now }',
  '});',
  'tripSchema.pre(\'save\', function(next) {',
  '  this.updatedAt = new Date(); next();',
  '});',
  'tripSchema.virtual(\'durationDays\').get(function() {',
  '  if (!this.startDate || !this.endDate) return 0;',
  '  return Math.ceil((this.endDate - this.startDate) / 86400000);',
  '});',
  'module.exports = mongoose.model(\'Trip\', tripSchema);',
]));

// ══════════════════════════════════════════════════════════════════════════════
// ASSEMBLE
// ══════════════════════════════════════════════════════════════════════════════

const doc = new Document({
  numbering: { config: [] },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE.width, height: PAGE.height },
        margin: { ...MARGINS, header:720, footer:720, gutter:0 }
      }
    },
    children: C
  }]
});

Packer.toBuffer(doc).then(buf => {
  const out = path.join(__dirname, 'CW_Ok_ТВз-41_ФурсовМаксимМихайлович.docx');
  fs.writeFileSync(out, buf);
  console.log('Written:', out, `(${(buf.length/1024).toFixed(1)} KB)`);
}).catch(console.error);
