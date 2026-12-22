/* =====================================================================
   НАСТРОЙКИ И ДАННЫЕ САЙТА EVEREST AUTO (ДЕМО)

   Каталог машин берётся из Google Таблицы (лист «Машины»). Как подключить:
   1. Собрать таблицу: python3 everest-auto-tools/make_table.py → таблица .xlsx
   (своей таблицы у Everest Auto пока нет — сайт берёт машины из FALLBACK ниже)
   2. Google Таблицы → Файл → Импорт → загрузить этот файл.
   3. Файл → Поделиться → Опубликовать в интернете → лист «Машины» → CSV →
      Опубликовать. Скопировать ссылку и вставить ниже в sheets.cars.
   Правка в таблице появляется на сайте примерно через 5 минут.

   Пока ссылки нет (или таблица не открылась) — сайт показывает машины из
   FALLBACK ниже. Это УСЛОВНЫЕ машины и цены для демо.
   ===================================================================== */
window.RA_CONFIG = {
  sheets: {
    cars: '' // ← сюда ссылку CSV листа «Машины» своей таблицы (пока пусто = машины из FALLBACK)
  },

  // WhatsApp цифрами, без +. Сейчас стоит номер разработчика — чтобы на показе заявки
  // реально приходили. Для салона заменить на их номер (в 2ГИС: 77029158588, в Instagram: 77784222122).
  // Пусто = WhatsApp откроется с готовым текстом и спросит, кому отправить.
  whatsapp: '77474842590',

  // Страница «Добавить машину» (add.html) для сотрудников салона: фото с телефона → Google Диск,
  // строка → лист «Машины». Сюда — ссылка …/exec скрипта everest-auto-tools/add-car.gs
  // (как подключить — в начале того файла). Пусто = страница в демо-режиме, ничего не сохраняет.
  addUrl: '', // ← сюда ссылку …/exec скрипта своей таблицы (пока пусто = админка в демо-режиме)

  // Телефон салона для кнопки «Позвонить» (из их карточки 2ГИС). Пусто = кнопки нет.
  phone: '+7 702 915 85 88',

  // Кредит в калькуляторе и «≈ … ₸/мес» в карточках.
  // ВНИМАНИЕ: ставка условная, для демо. Настоящую дают банки-партнёры салона.
  credit: { rate: 24, months: [12, 24, 36, 48, 60, 72, 84], defaultMonths: 60 },

  // 2ГИС: карточка салона и точка на карте (настоящие, из 2ГИС).
  gis: 'https://2gis.kz/astana/firm/70000001114760915',
  map: { lat: 51.122418, lon: 71.486772 }
};

/* Запасной каталог — копия data/cars.csv. Машины и цены УСЛОВНЫЕ. */
window.RA_FALLBACK = {
  cars: `
марка,модель,год,пробег_км,цена,кузов,двигатель,коробка,привод,цвет,фото,статус,показывать,старая_цена
Changan,CS55 Plus,2025,0,9500000,кроссовер,1.5 бензин,робот,передний,красный,"https://drive.google.com/file/d/1hGcBl8-qP4qqZ6kvANRfLKPWPnQq9kYQ/view?usp=sharing, https://drive.google.com/file/d/1Ix7L9wnK4dBJQfUwbeweXDHZYfLbhm7-/view?usp=sharing, https://drive.google.com/file/d/1z3OKmKIs3kKwZ5Ut0VDlmVpjvFBRO6Ba/view?usp=sharing",в наличии,да,
Changan,CS55 Plus,2025,0,9700000,кроссовер,1.5 бензин,робот,передний,белый,img/cars/cs55-white.webp img/cars/cs55-white-2.webp,в наличии,да,
Changan,CS75 Plus,2025,0,12490000,кроссовер,1.5 бензин,автомат,передний,серый,img/cars/cs75-dark.webp,в наличии,да,
Changan,CS75 Plus,2025,0,13290000,кроссовер,2.0 бензин,автомат,передний,серебристый,img/cars/cs75-silver.webp img/cars/cs75-silver-2.webp,в наличии,да,13990000
Changan,X7 Plus,2025,0,12990000,кроссовер,1.5 бензин,робот,передний,красный,img/cars/x7-red.webp img/cars/x7-red-2.webp,в наличии,да,
Changan,X5 Plus,2025,0,8990000,кроссовер,1.5 бензин,робот,передний,серый,img/cars/x5-gray.webp,в наличии,да,
Changan,X5 Plus,2025,0,8990000,кроссовер,1.5 бензин,робот,передний,белый,img/cars/x5-white.webp,бронь,да,
Changan,CS35 Plus,2025,0,8290000,кроссовер,1.4 бензин,робот,передний,серый,img/cars/cs35-gray.webp,в наличии,да,
Changan,UNI-K,2025,0,17490000,кроссовер,2.0 бензин,автомат,полный,серебристый,img/cars/unik-silver.webp,в наличии,да,
Changan,UNI-V,2025,0,11790000,седан,1.5 бензин,робот,передний,белый,img/cars/univ-white.webp img/cars/univ-white-2.webp,в наличии,да,
Changan,Alsvin,2025,0,6890000,седан,1.5 бензин,робот,передний,белый,img/cars/alsvin-white.webp img/cars/alsvin-white-2.webp,в наличии,да,
Changan,Eado Plus,2025,0,7990000,седан,1.4 бензин,робот,передний,красный,img/cars/eado-red.webp,в наличии,да,
Changan,CS75 Plus,2022,38000,10300000,кроссовер,1.5 бензин,автомат,передний,белый,img/cars/cs75-white.webp,в наличии,да,10900000
Changan,CS55 Plus,2023,24000,8400000,кроссовер,1.5 бензин,робот,передний,серый,img/cars/cs55-gray.webp img/cars/cs55-gray-2.webp,в наличии,да,
Changan,X5 Plus,2024,0,8590000,кроссовер,1.5 бензин,робот,передний,белый,img/cars/x5-beige.webp,продано,да,
`
};

/* Фото для примера из Wikimedia Commons (обрезаны, чужие номера размыты). Автора и лицензию надо показывать - они в окне машины.
   Когда салон даст свои снимки, заменить и фото, и строки здесь. Формат - файл: [автор, лицензия, страница фото, текст лицензии] */
window.RA_CREDITS = {
  "cs55-white": ["JustAnotherCarDesigner", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_003.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs55-white-2": ["JustAnotherCarDesigner", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_004.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs75-dark": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_005.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs75-silver": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_003.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs75-silver-2": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_002.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "x7-red": ["JustAnotherCarDesigner", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Oshan_X7_Plus_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "x7-red-2": ["JustAnotherCarDesigner", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Oshan_X7_Plus_002.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "x5-gray": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Oshan_X5_Plus_010.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "x5-white": ["JustAnotherCarDesigner", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Oshan_X5_Plus_003.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs35-gray": ["Randolph1981", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS35_Plus_parked_at_a_rest_area.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "unik-silver": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_UNI-K_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "univ-white": ["Woshifongge2006", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_UNI-V_in_a_residential_parking_area_2.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "univ-white-2": ["Retired electrician", "CC0", "https://commons.wikimedia.org/wiki/File:Moscow,_Changan_Uni-V,_Aug_2025_01.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "alsvin-white": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Alsvin_II_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "alsvin-white-2": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Alsvin_II_002.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "eado-red": ["Retired electrician", "CC0", "https://commons.wikimedia.org/wiki/File:Moscow,_red_Changan_EADO-plus,_July_2025_01.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs75-white": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs55-gray": ["Anonymousfox36", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_IMG005.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs55-gray-2": ["Anonymousfox36", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_IMG006.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "x5-beige": ["Quzhouliulian", "CC0", "https://commons.wikimedia.org/wiki/File:Oshan_X5_Plus_011.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"]
};
