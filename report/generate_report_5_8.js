/* eslint-disable */
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageBreak, ExternalHyperlink, LevelFormat, HeadingLevel
} = require('docx');
const fs = require('fs');
const path = require('path');

// ── Styling helpers ──────────────────────────────────────────────────────────

const SPACING      = { line: 276, lineRule: 'auto', after: 60 };
const SPACING_CODE = { line: 240, lineRule: 'auto', after: 0 };

const tnr  = (text, extra = {}) => new TextRun({ text, font: 'Times New Roman', size: 24, ...extra });
const mono = (text, extra = {}) => new TextRun({ text, font: 'Courier New',     size: 18, ...extra });

function p(runs, align = AlignmentType.JUSTIFIED, spacing = SPACING, extra = {}) {
  return new Paragraph({
    children: Array.isArray(runs) ? runs : [runs],
    alignment: align, spacing, ...extra
  });
}
function centeredP(runs, extra = {}) {
  return p(Array.isArray(runs) ? runs : [runs], AlignmentType.CENTER, SPACING, extra);
}
function h1(text) {
  return new Paragraph({
    children: [tnr(text, { bold: true, size: 26 })],
    alignment: AlignmentType.LEFT,
    spacing: { line: 276, lineRule: 'auto', before: 240, after: 120 },
    pageBreakBefore: true
  });
}
function h2(text) {
  return new Paragraph({
    children: [tnr(text, { bold: true, size: 24 })],
    alignment: AlignmentType.LEFT,
    spacing: { line: 276, lineRule: 'auto', before: 180, after: 60 }
  });
}
function h3(text) {
  return new Paragraph({
    children: [tnr(text, { bold: true, italics: true, size: 24 })],
    alignment: AlignmentType.LEFT,
    spacing: { line: 276, lineRule: 'auto', before: 120, after: 60 }
  });
}
function bodyP(text, align = AlignmentType.JUSTIFIED) {
  return p([tnr(text)], align);
}
function emptyP() {
  return new Paragraph({ children: [tnr('')], spacing: SPACING });
}
function codePara(text) {
  return new Paragraph({
    children: [mono(text)],
    alignment: AlignmentType.LEFT,
    spacing: SPACING_CODE,
    indent: { left: 360 },
    shading: { type: ShadingType.CLEAR, fill: 'F5F5F5' }
  });
}

// ── Table helpers ────────────────────────────────────────────────────────────

const brd    = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
const brdAll = { top: brd, bottom: brd, left: brd, right: brd };

function tcell(text, width, bold = false, shade = null) {
  return new TableCell({
    borders: brdAll,
    width: { size: width, type: WidthType.DXA },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    ...(shade ? { shading: { type: ShadingType.CLEAR, fill: shade } } : {}),
    children: [new Paragraph({
      children: [tnr(text, { bold, size: 22 })],
      alignment: AlignmentType.LEFT,
      spacing: { line: 240, lineRule: 'auto', after: 0 }
    })]
  });
}
function trow(cells, isHeader = false) {
  return new TableRow({ children: cells, tableHeader: isHeader });
}

// ── Code block helper ────────────────────────────────────────────────────────

function codeBlock(lines) { return lines.map(line => codePara(line)); }

// ── Document assembly ────────────────────────────────────────────────────────

const CONTENT_W = 9973; // 12240 - 1417(left) - 850(right)

const children = [];

// ══════════════════════════════════════════════════════════════════
// TITLE PAGE
// ══════════════════════════════════════════════════════════════════

children.push(
  emptyP(), emptyP(),
  centeredP(tnr('Міністерство освіти і науки України', { bold: true, size: 24 })),
  centeredP(tnr('Національний технічний університет України', { size: 24 })),
  centeredP(tnr('«Київський політехнічний інститут імені Ігоря Сікорського»', { size: 24 })),
  centeredP(tnr('Кафедра автоматизації та комп’ютерно-інтегрованих технологій', { size: 24 })),
  emptyP(), emptyP(), emptyP(), emptyP(),
  centeredP(tnr('КУРСОВА РОБОТА', { bold: true, size: 28 })),
  centeredP(tnr('з дисципліни «Основи веб-програмування»', { size: 24 })),
  emptyP(),
  centeredP(tnr('Тема: «Застосунок для планування подорожей — TravelMate»', { bold: true, size: 24 })),
  centeredP(tnr('Варіант 18', { size: 24 })),
  emptyP(), emptyP(), emptyP(), emptyP(),
  new Paragraph({
    children: [tnr('Виконав: студент групи ТВз-41', { size: 24 })],
    alignment: AlignmentType.RIGHT, spacing: SPACING
  }),
  new Paragraph({
    children: [tnr('Фурсов Максим Михайлович', { bold: true, size: 24 })],
    alignment: AlignmentType.RIGHT, spacing: SPACING
  }),
  new Paragraph({
    children: [
      tnr('GitHub: ', { size: 24 }),
      new ExternalHyperlink({
        link: 'https://github.com/MaxFursov/travelmate-kursova',
        children: [new TextRun({
          text: 'github.com/MaxFursov/travelmate-kursova',
          font: 'Times New Roman', size: 24, color: '0563C1', underline: {}
        })]
      })
    ],
    alignment: AlignmentType.RIGHT, spacing: SPACING
  }),
  emptyP(),
  new Paragraph({
    children: [tnr('Перевірив: ____________________', { size: 24 })],
    alignment: AlignmentType.RIGHT, spacing: SPACING
  }),
  emptyP(), emptyP(), emptyP(), emptyP(),
  centeredP(tnr('Київ — 2026', { size: 24 })),
  new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } })
);

// ══════════════════════════════════════════════════════════════════
// SECTION 5 — DATA FETCH / UPDATE MECHANISMS
// ══════════════════════════════════════════════════════════════════

children.push(h1('5. Розробка механізмів отримання та оновлення даних'));

children.push(
  bodyP('У застосунку TravelMate обмін даними між клієнтом і сервером організований за допомогою стандартного браузерного Fetch API. Всі запити виконуються асинхронно з використанням async/await. Для захисту ресурсів застосовується сесійна автентифікація: кожен запит до захищених маршрутів автоматично передає cookie-заголовок із ідентифікатором сесії завдяки параметру credentials: \'same-origin\'.')
);

children.push(h2('5.1. Загальний патерн виклику API'));
children.push(
  bodyP('Перед завантаженням будь-якої захищеної сторінки клієнтський JavaScript виконує перевірку автентифікації (auth guard). Якщо сесія неактивна, відбувається негайний редирект на сторінку входу. Шаблон перевірки сесії однаковий для всіх захищених сторінок (dashboard.html, trip-detail.html, trip-create.html, profile.html):')
);
children.push(...codeBlock([
  '// Перевірка автентифікації (auth guard)',
  'const ar = await fetch(\'/auth/status\', { credentials: \'same-origin\' });',
  'if (!ar.ok) { location.href = \'/login.html\'; return; }',
  'const { authenticated } = await ar.json();',
  'if (!authenticated)  { location.href = \'/login.html\'; return; }',
]));
children.push(emptyP());
children.push(
  bodyP('Після успішної перевірки сесії сторінка переходить до завантаження даних. Усі запити огорнуті в блок try/catch: при мережевій помилці або неочікуваному статусі відповіді відображається повідомлення про помилку за допомогою функції showAlert().')
);

children.push(h2('5.2. Отримання даних (READ)'));
children.push(
  bodyP('Таблиця 5.1 описує всі GET-запити, що виконуються клієнтською частиною застосунку.'),
  emptyP()
);

const readHeader = trow([
  tcell('Сторінка', 2000, true, 'DDEEFF'),
  tcell('Ендпоінт', 2800, true, 'DDEEFF'),
  tcell('Призначення', 5173, true, 'DDEEFF'),
], true);
const readRows = [
  ['dashboard.html',    'GET /auth/status',          'Перевірка активності сесії та отримання даних поточного користувача'],
  ['dashboard.html',    'GET /api/trips',             'Список усіх поїздок користувача; параметр ?status= для фільтрації'],
  ['trip-detail.html',  'GET /auth/status',           'Auth guard перед завантаженням деталей поїздки'],
  ['trip-detail.html',  'GET /api/trips/:id',         'Дані однієї поїздки разом із populated зупинками (destinations)'],
  ['trip-detail.html',  'GET /api/country?name=...',  'Інформація про країну поїздки із зовнішнього API (через proxy)'],
  ['profile.html',      'GET /auth/status',           'Дані профілю користувача (ім\'я, email, валюта, дата реєстрації)'],
  ['profile.html',      'GET /api/trips',             'Статистика поїздок для відображення Travel Stats'],
];
children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [2000, 2800, 5173],
    rows: [readHeader, ...readRows.map(([page, ep, desc]) =>
      trow([tcell(page, 2000), tcell(ep, 2800), tcell(desc, 5173)])
    )]
  }),
  new Paragraph({
    children: [tnr('Таблиця 5.1 — GET-запити клієнтської частини', { italics: true, size: 20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line: 240, lineRule: 'auto', after: 120 }
  })
);

children.push(h2('5.3. Відображення списку поїздок'));
children.push(
  bodyP('На сторінці dashboard.html після отримання масиву поїздок від /api/trips кожна поїздка перетворюється на HTML-картку функцією buildCard(trip), яка формує розмітку зі статусом, типом, назвою, дестинацією, датами та бюджетом. Далі картки вставляються у DOM через innerHTML. Фільтрація за вкладками (All / Upcoming / Active / Completed / Drafts) виконується на клієнті без додаткових запитів шляхом перебудови сітки:')
);
children.push(...codeBlock([
  'function renderGrid(filter) {',
  '  const filtered = filter === \'all\'',
  '    ? trips',
  '    : trips.filter(t => t.status === filter);',
  '  grid.innerHTML = filtered.length',
  '    ? filtered.map(buildCard).join(\'\')',
  '    : emptyState;',
  '}',
  '',
  'tabs.forEach(btn => btn.addEventListener(\'click\', () => {',
  '  tabs.forEach(b => b.classList.remove(\'active\'));',
  '  btn.classList.add(\'active\');',
  '  renderGrid(btn.dataset.filter);',
  '}));',
]));

children.push(h2('5.4. Створення та оновлення даних (CREATE / UPDATE)'));
children.push(
  bodyP('Форма створення нової поїздки (trip-create.html) збирає дані з усіх полів та відправляє їх на сервер одним JSON-об\'єктом через POST /api/trips. Після успішної відповіді відбувається редирект на сторінку деталей новоствореної поїздки:')
);
children.push(...codeBlock([
  '// trip-create.html — відправка форми',
  'const res = await fetch(\'/api/trips\', {',
  '  method:  \'POST\',',
  '  headers: { \'Content-Type\': \'application/json\' },',
  '  credentials: \'same-origin\',',
  '  body: JSON.stringify(payload)',
  '});',
  'const data = await res.json();',
  'if (!res.ok) throw new Error(data.errors?.[0]?.msg || data.error);',
  'window.location.href = \'/trip-detail.html?id=\' + data.trip._id;',
]));
children.push(emptyP());
children.push(
  bodyP('Аналогічно реалізовано оновлення профілю (PUT /auth/profile) та зміну пароля (PUT /auth/change-password). Форми profile.html спочатку заповнюються поточними даними з /auth/status, а після змін надсилають лише оновлені поля. У разі помилки валідації сервер повертає масив errors[], перше повідомлення якого відображається користувачу.')
);

children.push(h2('5.5. Видалення даних (DELETE)'));
children.push(
  bodyP('Видалення поїздки та окремих зупинок реалізовано через DELETE-запити з підтвердженням через браузерний confirm(). Після успішного видалення поїздки стан компонента оновлюється без перезавантаження сторінки:')
);
children.push(...codeBlock([
  '// Видалення зупинки з поїздки',
  'async function removeDestination(destId) {',
  '  if (!confirm(\'Remove this destination?\')) return;',
  '  const res = await fetch(',
  '    `/api/trips/${tripId}/destinations/${destId}`,',
  '    { method: \'DELETE\', credentials: \'same-origin\' }',
  '  );',
  '  if (!res.ok) throw new Error(\'Failed\');',
  '  // Оновлення стану без перезавантаження',
  '  currentTrip.destinations =',
  '    currentTrip.destinations.filter(d => d._id !== destId);',
  '  renderDestinations(currentTrip);',
  '  populateHeader(currentTrip);',
  '}',
]));

children.push(h2('5.6. Обробка стану завантаження та помилок'));
children.push(
  bodyP('Для покращення UX на всіх сторінках реалізовані стани завантаження: спінер відображається під час очікування відповіді сервера, а контент — лише після успішного завантаження. Функція showAlert() виводить кольорові повідомлення (success / danger) і автоматично приховує їх через 4 секунди. Це забезпечує миттєвий зворотний зв\'язок для всіх дій користувача без зайвих перезавантажень сторінки.')
);

// ══════════════════════════════════════════════════════════════════
// SECTION 6 — DATABASE DEVELOPMENT
// ══════════════════════════════════════════════════════════════════

children.push(h1('6. Розробка бази даних для збереження та отримання інформації'));

children.push(
  bodyP('Для зберігання даних застосунку TravelMate обрано документо-орієнтовану СУБД MongoDB. Взаємодія з базою даних здійснюється через бібліотеку Mongoose, яка забезпечує схемну валідацію, типізацію полів, хуки (pre/post middleware) та зручні методи запитів на базі Promise.')
);

children.push(h2('6.1. Обґрунтування вибору MongoDB'));
children.push(
  bodyP('MongoDB було обрано з таких причин:')
);
children.push(
  p([tnr('•  Гнучка схема — вкладений об\'єкт budget.breakdown зберігається як піддокумент без необхідності окремих таблиць;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Нативний JSON — дані моделей безпосередньо серіалізуються у відповіді API без перетворень;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Масштабованість — горизонтальне масштабування для зростання кількості поїздок та користувачів;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Mongoose ODM — декларативні схеми, вбудована валідація, хуки pre(\'save\') для хешування паролів та оновлення updatedAt.', { size: 24 })], AlignmentType.LEFT),
);

children.push(h2('6.2. Структура бази даних'));
children.push(
  bodyP('База даних travelmate містить п\'ять колекцій, описаних у таблиці 6.1.'),
  emptyP()
);

const dbHeader = trow([
  tcell('Колекція', 2000, true, 'DDEEFF'),
  tcell('Модель', 1800, true, 'DDEEFF'),
  tcell('Призначення', 6173, true, 'DDEEFF'),
], true);
const dbRows = [
  ['users',           'User',          'Облікові записи користувачів: ім\'я, email, хеш пароля, біо, валюта, роль'],
  ['trips',           'Trip',          'Поїздки: назва, опис, країна, місто, дати, тип, статус, бюджет, масив destinations, посилання на owner'],
  ['destinations',    'Destination',   'Зупинки поїздки: місто, країна, дати, проживання, нотатки; посилання на trip'],
  ['itineraryitems',  'ItineraryItem', 'Пункти денного плану: день, час, активність, локація, категорія; посилання на trip'],
  ['sessions',        '(connect-mongo)','Сесії користувачів: зберігаються автоматично MongoStore; TTL-індекс на expires'],
];
children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [2000, 1800, 6173],
    rows: [dbHeader, ...dbRows.map(([col, model, desc]) =>
      trow([tcell(col, 2000), tcell(model, 1800), tcell(desc, 6173)])
    )]
  }),
  new Paragraph({
    children: [tnr('Таблиця 6.1 — Колекції бази даних travelmate', { italics: true, size: 20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line: 240, lineRule: 'auto', after: 120 }
  })
);

children.push(h2('6.3. Підключення до бази даних'));
children.push(
  bodyP('Підключення до MongoDB виконується при старті сервера через mongoose.connect(). URI бази зчитується зі змінної оточення MONGODB_URI, що дозволяє змінювати адресу без модифікації коду:')
);
children.push(...codeBlock([
  '// server.js',
  'mongoose.connect(process.env.MONGODB_URI',
  '  || \'mongodb://localhost:27017/travelmate\')',
  '  .then(() => console.log(\'MongoDB connected successfully\'))',
  '  .catch(err => console.error(\'MongoDB connection error:\', err));',
]));
children.push(emptyP());
children.push(
  bodyP('Mongoose автоматично керує пулом з\'єднань. Сесії користувачів зберігаються в тій самій базі через пакет connect-mongo, який підключається до MongoStore із параметром touchAfter: 24 * 3600 — це запобігає зайвим записам при кожному запиті.')
);

children.push(h2('6.4. Індекси та продуктивність'));
children.push(
  bodyP('У моделях визначено такі індекси для прискорення типових запитів:')
);
children.push(...codeBlock([
  '// models/User.js — унікальний індекс на email',
  'email: { type: String, unique: true, ... }',
  '',
  '// models/ItineraryItem.js — складений індекс trip+day',
  'itineraryItemSchema.index({ trip: 1, day: 1 });',
]));
children.push(emptyP());
children.push(
  bodyP('Поле email колекції users має унікальний індекс, що забезпечує як прискорення пошуку при вході, так і цілісність даних. Складений індекс { trip, day } у колекції itineraryitems оптимізує вибірку денних планів поїздки.')
);

children.push(h2('6.5. CRUD-операції через Mongoose'));
children.push(
  bodyP('Кожна дія над даними реалізована відповідним методом Mongoose. Метод findOne з фільтром { owner: req.user._id } гарантує ізоляцію даних між користувачами:')
);
children.push(...codeBlock([
  '// CREATE — збереження нової поїздки',
  'const trip = new Trip({ ...req.body, owner: req.user._id });',
  'await trip.save();',
  '',
  '// READ — поїздки поточного користувача (з populate)',
  'const trips = await Trip.find({ owner: req.user._id })',
  '  .populate(\'destinations\')',
  '  .sort({ createdAt: -1 });',
  '',
  '// UPDATE — оновлення поїздки з валідацією',
  'const trip = await Trip.findOneAndUpdate(',
  '  { _id: req.params.id, owner: req.user._id },',
  '  { ...req.body, updatedAt: new Date() },',
  '  { new: true, runValidators: true }',
  ');',
  '',
  '// DELETE — видалення з каскадним очищенням destinations',
  'const trip = await Trip.findOneAndDelete(',
  '  { _id: req.params.id, owner: req.user._id }',
  ');',
  'await Destination.deleteMany({ trip: req.params.id });',
]));

children.push(h2('6.6. Валідація та хуки Mongoose'));
children.push(
  bodyP('Схеми Mongoose містять вбудовану валідацію на рівні бази даних. Хук pre(\'save\') у моделі User автоматично хешує пароль перед збереженням, а також оновлює поле updatedAt у моделі Trip. Модель Trip має víртуальне поле durationDays, яке обчислює тривалість поїздки в днях і включається у JSON-відповіді.')
);

// ══════════════════════════════════════════════════════════════════
// SECTION 7 — THIRD-PARTY SERVICE INTEGRATION
// ══════════════════════════════════════════════════════════════════

children.push(h1('7. Інтеграція сторонніх сервісів в систему'));

children.push(
  bodyP('У застосунок TravelMate інтегровано безкоштовний публічний API REST Countries (https://restcountries.com/v3.1), який надає детальну інформацію про країни світу: офіційну назву, столицю, регіон, населення, мови, валюти та зображення прапора.')
);

children.push(h2('7.1. Опис зовнішнього API'));
children.push(
  bodyP('REST Countries — відкритий RESTful-сервіс без необхідності реєстрації та API-ключів. Запит виконується за шаблоном:')
);
children.push(...codeBlock([
  'GET https://restcountries.com/v3.1/name/{name}',
  '  ?fields=name,capital,flags,languages,currencies,region,population',
]));
children.push(emptyP());
children.push(
  bodyP('Параметр ?fields= обмежує відповідь лише потрібними полями, що зменшує розмір переданих даних. API повертає масив JSON-об\'єктів; перший елемент вважається найкращим збігом.')
);

children.push(h2('7.2. Серверний проксі-маршрут'));
children.push(
  bodyP('Виклик зовнішнього API винесено на сервер у файл routes/country.js. Це рішення дає такі переваги:')
);
children.push(
  p([tnr('•  Уникнення CORS — браузер не робить cross-origin запитів напряму;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Кешування — один запит із сервера обслуговує всіх клієнтів;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Нормалізація — відповідь перетворюється на плоску структуру, зручну для клієнта;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Безпека — зовнішня URL-адреса прихована від користувача.', { size: 24 })], AlignmentType.LEFT),
);
children.push(emptyP());
children.push(
  bodyP('Повний код проксі-маршруту:')
);
children.push(...codeBlock([
  '// routes/country.js',
  'const cache = new Map();',
  'const CACHE_TTL_MS = 60 * 60 * 1000; // 1 година',
  '',
  'router.get(\'/\', async (req, res) => {',
  '  const name = (req.query.name || \'\').trim();',
  '  if (!name)',
  '    return res.status(400).json({ error: \'Country name is required.\' });',
  '',
  '  // Перевірка кешу',
  '  const cached = cache.get(name.toLowerCase());',
  '  if (cached && Date.now() - cached.ts < CACHE_TTL_MS)',
  '    return res.json(cached.data);',
  '',
  '  try {',
  '    const url = `https://restcountries.com/v3.1/name/`',
  '      + `${encodeURIComponent(name)}`',
  '      + `?fields=name,capital,flags,languages,currencies,region,population`;',
  '    const upstream = await fetch(url);',
  '    if (upstream.status === 404)',
  '      return res.status(404).json({ error: `Country not found.` });',
  '    if (!upstream.ok)',
  '      throw new Error(`Upstream: ${upstream.status}`);',
  '',
  '    const [country] = await upstream.json();',
  '    const result = {',
  '      name:       country.name?.common || name,',
  '      official:   country.name?.official || \'\',',
  '      capital:    country.capital?.[0]  || \'—\',',
  '      region:     country.region        || \'—\',',
  '      flagPng:    country.flags?.png    || \'\',',
  '      flagAlt:    country.flags?.alt    || `Flag of ${name}`,',
  '      population: country.population    || 0,',
  '      languages:  Object.values(country.languages || {})',
  '                    .join(\', \') || \'—\',',
  '      currency:   Object.values(country.currencies || {})',
  '                    .map(c => `${c.name} (${c.symbol || \'?\'})`).',
  '                    join(\', \') || \'—\'',
  '    };',
  '    cache.set(name.toLowerCase(), { ts: Date.now(), data: result });',
  '    res.json(result);',
  '  } catch (err) {',
  '    res.status(502).json({ error: \'Failed to fetch country info.\' });',
  '  }',
  '});',
]));

children.push(h2('7.3. Кешування відповідей'));
children.push(
  bodyP('Кешування реалізовано за допомогою вбудованого об\'єкта Map. Ключем є нормалізована назва країни (toLowerCase()), значенням — об\'єкт із полями ts (timestamp) та data (нормалізована відповідь). TTL становить 1 годину. Такий підхід не потребує зовнішніх залежностей (Redis тощо) і цілком відповідає масштабу навчального проєкту.')
);

children.push(h2('7.4. Відображення даних на клієнті'));
children.push(
  bodyP('На сторінці trip-detail.html (вкладка Overview) розміщено блок «Country Information». Після завантаження поїздки викликається функція loadCountryInfo(trip.country), яка робить GET /api/country?name=... і заповнює віджет даними. Відображаються: прапор країни (зображення), офіційна назва, столиця, регіон, населення, мови та валюта. Якщо API недоступний або країну не знайдено, блок залишається прихованим без помилок для користувача.')
);
children.push(...codeBlock([
  '// trip-detail.html — завантаження даних про країну',
  'async function loadCountryInfo(countryName) {',
  '  const res = await fetch(',
  '    `/api/country?name=${encodeURIComponent(countryName)}`,',
  '    { credentials: \'same-origin\' }',
  '  );',
  '  if (!res.ok) return; // тихо ігноруємо помилку',
  '  const c = await res.json();',
  '  // Прапор',
  '  if (c.flagPng)',
  '    flagEl.innerHTML = `<img src="${c.flagPng}" alt="${c.flagAlt}">`;',
  '  // Деталі: офіційна назва, столиця, регіон, населення, мови, валюта',
  '  document.getElementById(\'countryDetails\').innerHTML = [',
  '    [\'Official name\', c.official],',
  '    [\'Capital\',       c.capital],',
  '    [\'Region\',        c.region],',
  '    [\'Population\',    c.population.toLocaleString()],',
  '    [\'Languages\',     c.languages],',
  '    [\'Currency\',      c.currency]',
  '  ].map(renderPair).join(\'\');',
  '}',
]));

// ══════════════════════════════════════════════════════════════════
// SECTION 8 — SERVER ARCHITECTURE
// ══════════════════════════════════════════════════════════════════

children.push(h1('8. Створення серверної архітектури додатку'));

children.push(
  bodyP('Серверна частина застосунку TravelMate побудована на основі Node.js та фреймворку Express.js. Архітектура сервера реалізує шаблон MVC (Model-View-Controller): моделі Mongoose відповідають за рівень даних, маршрути — за контролери, а статичні HTML-файли — за представлення.')
);

children.push(h2('8.1. Структура серверного коду'));
children.push(
  bodyP('Таблиця 8.1 описує організацію файлів серверної частини проєкту.'),
  emptyP()
);

const structHeader = trow([
  tcell('Шлях', 3000, true, 'DDEEFF'),
  tcell('Призначення', 6973, true, 'DDEEFF'),
], true);
const structRows = [
  ['server.js',                  'Точка входу: конфігурація Express, middleware, маршрути, обробник помилок'],
  ['config/passport.js',         'Стратегія LocalStrategy для Passport.js (пошук User + comparePassword)'],
  ['middleware/auth.js',         'Функція isAuthenticated — перевірка активної сесії для захищених маршрутів'],
  ['routes/auth.js',             'Маршрути /auth: реєстрація, вхід, вихід, статус, оновлення профілю, зміна пароля'],
  ['routes/trips.js',            'CRUD /api/trips та /api/trips/:id/destinations — поїздки та їх зупинки'],
  ['routes/destinations.js',     'Допоміжний маршрут /api/destinations для окремих операцій із зупинками'],
  ['routes/country.js',          'Проксі /api/country — запити до REST Countries API з кешуванням'],
  ['models/User.js',             'Схема Mongoose для колекції users'],
  ['models/Trip.js',             'Схема Mongoose для колекції trips'],
  ['models/Destination.js',      'Схема Mongoose для колекції destinations'],
  ['models/ItineraryItem.js',    'Схема Mongoose для колекції itineraryitems'],
  ['public/',                    'Статичні файли: HTML-сторінки, CSS, JavaScript клієнта'],
  ['.env',                       'Змінні оточення: MONGODB_URI, SESSION_SECRET, PORT'],
];
children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [3000, 6973],
    rows: [structHeader, ...structRows.map(([path, desc]) =>
      trow([tcell(path, 3000), tcell(desc, 6973)])
    )]
  }),
  new Paragraph({
    children: [tnr('Таблиця 8.1 — Структура серверного коду', { italics: true, size: 20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line: 240, lineRule: 'auto', after: 120 }
  })
);

children.push(h2('8.2. Стек middleware'));
children.push(
  bodyP('Middleware (проміжне програмне забезпечення) підключається у визначеному порядку до екземпляра Express-додатку. Кожен middleware виконує одну відповідальність та передає запит далі через виклик next(). Порядок підключення критичний: безпека-парсери-сесія-passport-маршрути.')
);
children.push(emptyP());

const mwHeader = trow([
  tcell('Middleware', 2800, true, 'DDEEFF'),
  tcell('Пакет', 2000, true, 'DDEEFF'),
  tcell('Призначення', 5173, true, 'DDEEFF'),
], true);
const mwRows = [
  ['helmet()',            'helmet',           'Встановлює HTTP-заголовки безпеки: CSP, X-Frame-Options, HSTS тощо'],
  ['cors()',              'cors',             'Cross-Origin Resource Sharing; у dev-режимі дозволяє localhost:3000'],
  ['rateLimit() /api',   'express-rate-limit','Обмеження 100 запитів / 15 хв для API-маршрутів'],
  ['rateLimit() /auth',  'express-rate-limit','Обмеження 20 запитів / 15 хв для маршрутів автентифікації'],
  ['express.json()',     'express (вбудов.)', 'Розбір тіла запиту у форматі JSON'],
  ['express.urlencoded()','express (вбудов.)','Розбір form-encoded тіла запиту'],
  ['session()',          'express-session',  'Підтримка сесій; store — MongoStore; cookie httpOnly + secure в prod'],
  ['passport.initialize()','passport',       'Ініціалізація Passport.js (стратегія LocalStrategy)'],
  ['passport.session()', 'passport',         'Серіалізація/десеріалізація користувача з/до сесії'],
  ['express.static()',   'express (вбудов.)', 'Роздача статичних файлів із директорії /public'],
];
children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [2800, 2000, 5173],
    rows: [mwHeader, ...mwRows.map(([mw, pkg, desc]) =>
      trow([tcell(mw, 2800), tcell(pkg, 2000), tcell(desc, 5173)])
    )]
  }),
  new Paragraph({
    children: [tnr('Таблиця 8.2 — Стек middleware застосунку TravelMate', { italics: true, size: 20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line: 240, lineRule: 'auto', after: 120 }
  })
);

children.push(h2('8.3. Автентифікація та управління сесіями'));
children.push(
  bodyP('Автентифікація реалізована через Passport.js з LocalStrategy. Стратегія шукає користувача за email у MongoDB та порівнює наданий пароль із bcrypt-хешем за допомогою методу user.comparePassword(). При успішному вході req.login() серіалізує userId у сесію. Конфігурація Passport знаходиться у config/passport.js:')
);
children.push(...codeBlock([
  '// config/passport.js',
  'passport.use(new LocalStrategy(',
  '  { usernameField: \'email\' },',
  '  async (email, password, done) => {',
  '    const user = await User.findOne({ email: email.toLowerCase() });',
  '    if (!user) return done(null, false, { message: \'User not found\' });',
  '    const match = await user.comparePassword(password);',
  '    if (!match) return done(null, false, { message: \'Wrong password\' });',
  '    return done(null, user);',
  '  }',
  '));',
  '',
  'passport.serializeUser((user, done) => done(null, user._id));',
  'passport.deserializeUser(async (id, done) => {',
  '  const user = await User.findById(id);',
  '  done(null, user);',
  '});',
]));
children.push(emptyP());
children.push(
  bodyP('Сесії зберігаються у MongoDB через MongoStore (пакет connect-mongo). Параметр touchAfter: 24 * 3600 гарантує, що запис сесії оновлюється не частіше одного разу на добу, що зменшує навантаження на базу. Cookie має прапори httpOnly: true (захист від XSS) та secure: true у production-режимі.')
);

children.push(h2('8.4. Маршрути та їх захист'));
children.push(
  bodyP('Всі маршрути /api/trips та /api/destinations захищено middleware isAuthenticated, який перевіряє req.isAuthenticated(). Якщо сесія неактивна, повертається 401 Unauthorized. Таблиця 8.3 перелічує всі API-ендпоінти застосунку.'),
  emptyP()
);

const routeHeader = trow([
  tcell('Метод', 800,  true, 'DDEEFF'),
  tcell('Маршрут', 3000, true, 'DDEEFF'),
  tcell('Захист', 900, true, 'DDEEFF'),
  tcell('Призначення', 5273, true, 'DDEEFF'),
], true);
const routeRows = [
  ['POST',   '/auth/register',                    'Ні',  'Реєстрація нового користувача'],
  ['POST',   '/auth/login',                        'Ні',  'Вхід у систему (Passport LocalStrategy)'],
  ['POST',   '/auth/logout',                       'Ні',  'Завершення сесії та видалення cookie'],
  ['GET',    '/auth/status',                       'Ні',  'Перевірка автентифікації та дані користувача'],
  ['PUT',    '/auth/profile',                      'Так', 'Оновлення профілю (ім\'я, email, біо, валюта)'],
  ['PUT',    '/auth/change-password',              'Так', 'Зміна пароля з перевіркою поточного'],
  ['DELETE', '/auth/account',                      'Так', 'Видалення облікового запису'],
  ['GET',    '/api/trips',                          'Так', 'Список поїздок; параметр ?status= для фільтру'],
  ['POST',   '/api/trips',                          'Так', 'Створення нової поїздки'],
  ['GET',    '/api/trips/:id',                      'Так', 'Деталі однієї поїздки з populated destinations'],
  ['PUT',    '/api/trips/:id',                      'Так', 'Оновлення поїздки'],
  ['DELETE', '/api/trips/:id',                      'Так', 'Видалення поїздки та її destinations'],
  ['POST',   '/api/trips/:id/destinations',         'Так', 'Додавання нової зупинки до поїздки'],
  ['DELETE', '/api/trips/:id/destinations/:destId', 'Так', 'Видалення зупинки з поїздки'],
  ['GET',    '/api/country',                        'Так', 'Проксі REST Countries API з кешуванням'],
];
children.push(
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [800, 3000, 900, 5273],
    rows: [routeHeader, ...routeRows.map(([method, route, auth, desc]) =>
      trow([tcell(method, 800), tcell(route, 3000), tcell(auth, 900), tcell(desc, 5273)])
    )]
  }),
  new Paragraph({
    children: [tnr('Таблиця 8.3 — API-ендпоінти застосунку TravelMate', { italics: true, size: 20 })],
    alignment: AlignmentType.CENTER,
    spacing: { line: 240, lineRule: 'auto', after: 120 }
  })
);

children.push(h2('8.5. Обробка помилок'));
children.push(
  bodyP('Глобальний обробник помилок реєструється останнім у ланцюжку middleware (сигнатура з чотирма параметрами: err, req, res, next). У development-режимі клієнту повертається повідомлення помилки, у production — лише загальний рядок \'An error occurred\' для запобігання витоку внутрішніх деталей:')
);
children.push(...codeBlock([
  '// server.js — глобальний error handler',
  'app.use((err, req, res, next) => {',
  '  console.error(err.stack);',
  '  const status = err.status || 500;',
  '  res.status(status).json({',
  '    error: process.env.NODE_ENV === \'production\'',
  '      ? \'An error occurred\'',
  '      : err.message',
  '  });',
  '});',
]));

children.push(h2('8.6. Безпека серверу'));
children.push(
  bodyP('Helmet.js налаштовано з власною політикою Content Security Policy (CSP), яка обмежує джерела скриптів, стилів, шрифтів та зображень. Це запобігає XSS-атакам. Rate Limiting захищає від brute-force атак на форми входу та реєстрації. CORS налаштовано таким чином, що у production-режимі cross-origin запити повністю заблоковані (origin: false), а у development — дозволені лише з localhost:3000. Змінні оточення (PORT, MONGODB_URI, SESSION_SECRET) зберігаються у файлі .env і не потрапляють у репозиторій завдяки .gitignore.')
);

// ══════════════════════════════════════════════════════════════════
// CONCLUSION
// ══════════════════════════════════════════════════════════════════

children.push(h1('Висновок'));
children.push(
  bodyP('У ході виконання пунктів 5–8 курсової роботи було розроблено та реалізовано повноцінну серверну та клієнтську інфраструктуру застосунку TravelMate. Підсумки по кожному розділу:'),
  p([tnr('•  Розділ 5: реалізовано механізми отримання та оновлення даних через Fetch API з auth guard, обробкою стану завантаження, помилок та клієнтською фільтрацією без зайвих запитів до сервера;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Розділ 6: розроблено базу даних MongoDB з п\'ятьма колекціями, Mongoose-схемами з валідацією, індексами для продуктивності та повним набором CRUD-операцій з ізоляцією даних між користувачами;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Розділ 7: інтегровано зовнішній REST Countries API через серверний проксі-маршрут з in-memory кешуванням (TTL 1 год), нормалізацією відповіді та відображенням даних у віджеті на сторінці деталей поїздки;', { size: 24 })], AlignmentType.LEFT),
  p([tnr('•  Розділ 8: створено серверну архітектуру на Express.js із багаторівневим middleware-стеком (Helmet, CORS, Rate Limiter, Session, Passport), організованими маршрутами /auth та /api, глобальною обробкою помилок та конфігурацією через змінні оточення.', { size: 24 })], AlignmentType.LEFT),
  emptyP(),
  bodyP('Застосунок повністю функціональний, код розміщено у відкритому репозиторії GitHub: https://github.com/MaxFursov/travelmate-kursova.'),
);

// ══════════════════════════════════════════════════════════════════
// ASSEMBLE DOCUMENT
// ══════════════════════════════════════════════════════════════════

const doc = new Document({
  numbering: { config: [] },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1134, right: 850, bottom: 1134, left: 1417,
                  header: 720, footer: 720, gutter: 0 }
      }
    },
    children
  }]
});

Packer.toBuffer(doc).then(buf => {
  const out = path.join(__dirname, 'CW_5-8_ТВз-41_ФурсовМаксимМихайлович.docx');
  fs.writeFileSync(out, buf);
  console.log('Written:', out, `(${(buf.length / 1024).toFixed(1)} KB)`);
}).catch(console.error);
