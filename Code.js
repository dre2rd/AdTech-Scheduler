// ===================================
// ГЛОБАЛЬНЫЙ КЭШ ДЛЯ SPREADSHEETS
// ===================================
var SPREADSHEET_CACHE = {};

function getCachedSpreadsheet(spreadsheetId) {
  if (!SPREADSHEET_CACHE[spreadsheetId]) {
    SPREADSHEET_CACHE[spreadsheetId] = SpreadsheetApp.openById(spreadsheetId);
  }
  return SPREADSHEET_CACHE[spreadsheetId];
}

function clearSpreadsheetCache() {
  SPREADSHEET_CACHE = {};
}

// ===== КОНСТАНТЫ И КОНФИГУРАЦИЯ =====

const CONFIG = {
  answersSheetId: 'SPREADSHEET_ID_22',
  answersSheetName: '2026',
  placementsSheetId: 'SPREADSHEET_ID_16',
  placementsSheetName: 'Размещения',
  dsSpreadsheetId: 'SPREADSHEET_ID_44',  // ← Таблица для ДС
  dsTemplateSheetName: 'РИМ Шаблон',
  dsNonMarkedTemplateSheetName: 'РИМ Шаблон Немаркируемая',
  markingTemplateId: 'SPREADSHEET_ID_20',    // ← Таблица для маркировки
  markingAdvertiserSheetName: 'Заявка4_маркировка рекламодателя',
  markingSelfPromoSheetName: 'Заявка4_маркировка Магнит Маркетом',
  markingCodesSheetName: 'Коды ККТУ',
  templateFolderId: 'SPREADSHEET_ID_41'
};


// Инструменты, НЕ требующие маркировки
const EXCLUDED_FROM_MARKING = new Set([
  // Бренд-полки (немаркируемые инструменты из старого NON_MARKED_INSTRUMENTS)
  'Бренд-полка', 
  'Бренд-полка 2', 
  'Бренд-полка 3', 
  'Бренд-полка 4',
  'Бренд-полка 5', 
  'Бренд-полка 6', 
  'Бренд-полка 7', 
  'Бренд-полка 8',
  'PUSH', 
  'PUSH пакет',
  
  // Прочие исключения (из старого EXCLUDED_FROM_MARKING)
  'Внешнее продвижение',
  'Листовки в ПВЗ',
  'Сэмпл. печат. материалов',
  'Сэмпл. товаров',
  'Промокод 2'
]);


const INSTRUMENT_RENAME_MAP = new Map([
  ['Баннер в карусели на гл. 1', 'Баннер в карусели на главной странице Магнит Маркета'],
  ['Баннер в карусели на гл. 2', 'Баннер в карусели на главной странице Магнит Маркета'],
  ['Баннер в карусели на гл. 3', 'Баннер в карусели на главной странице Магнит Маркета'],
  ['Баннер 2', 'Баннер 2-го уровня на главной странице Магнит Маркета'],
  ['Баннер 3', 'Баннер 3-го уровня на главной странице Магнит Маркета'],
  ['Баннер 4', 'Баннер 4-го уровня на главной странице Магнит Маркета'],
  ['Баннер 5', 'Баннер 5-го уровня на главной странице Магнит Маркета'],
  ['Брендир-е категории на гл.', 'Брендированные популярные категории на главной странице Магнит Маркета (до 2-х продакт имиджей)'],
  ['Брендир-е категории на гл. 2', 'Брендированные популярные категории на главной странице Магнит Маркета (до 2-х продакт имиджей)'],
  ['Бренд-полка', 'Бренд-полка 1-го уровня на главной странице Магнит Маркета'],
  ['Бренд-полка 2', 'Бренд-полка 2-го уровня на главной странице Магнит Маркета'],
  ['Бренд-полка 3', 'Бренд-полка 3-го уровня на главной странице Магнит Маркета'],
  ['Бренд-полка 4', 'Бренд-полка 4-го уровня на главной странице Магнит Маркета'],
  ['Pop-up', 'Pop-up'],
  ['Pop-up 2', 'Pop-up'],
  ['Pop-up 3', 'Pop-up'],
  ['Баннер в категории', 'Баннер в категории Магнит Маркета'],
  ['Сториз (фото) квота 1', 'Сториз с фото'],
  ['Сториз (фото) квота 2', 'Сториз с фото'],
  ['Сториз (фото) квота 3', 'Сториз с фото'],
  ['Сториз (фото) квота 4', 'Сториз с фото'],
  ['Сториз (фото) квота 5', 'Сториз с фото'],
  ['Сториз (фото) квота 6', 'Сториз с фото'],
  ['Сториз (фото) квота 7', 'Сториз с фото'],
  ['Сториз (фото) квота 8', 'Сториз с фото'],
  ['Сториз (видео) квота 1', 'Сториз с видео'],
  ['Сториз (видео) квота 2', 'Сториз с видео'],
  ['PUSH', 'Push в приложении Магнит Маркет (минимум 10 000 контактов), за шт'],
  ['PUSH пакет', 'Push-пакет в приложении Магнит Маркет (от 100 000 контактов), за услугу'],
  ['SMM', 'Маркетинг в социальных сетях (SMM)'],
  ['SMM квота 2', 'Маркетинг в социальных сетях (SMM)'],
  ['SMM квота 3', 'Маркетинг в социальных сетях (SMM)'],
  ['Баннер в карусели на гл. OMNI', 'Баннер в карусели на главной странице приложения Магнит: акции и доставка'],
  ['Квадратный баннер на гл. OMNI', 'Квадратный баннер на главной странице приложения Магнит: акции и доставка'],
  ['Сторис на гл. OMNI (квота 1)', 'Сторис на главной странице приложения Магнит: акции и доставка'],
  ['Сторис на гл. OMNI (квота 2)', 'Сторис на главной странице приложения Магнит: акции и доставка'],
  ['Бренд-полка в категории', 'Бренд-полка в категории Магнит Маркета'],
  ['Листовки в ПВЗ', 'Распространение листовок в пвз (в кол-ве 100 000 шт)'],
  ['Сэмпл. товаров', 'Сэмплирование товаров/подарков (от 20 000 шт)'],
  ['Сэмпл. печат. материалов', 'Сэмплирование печатных рекламных материалов (от 20 000 шт)'],
  ['Push OMNI (вся ауд.)', 'Push OMNI (вся ауд.)'],
  ['Push OMNI (до 15% ауд.)', 'Push OMNI (до 15% ауд.)'],
  ['Брендированные категории OMNI', 'Брендированные категории OMNI'],
  ['Брендированные категории Доставка', 'Брендированные категории Доставка'],
  ['Внешнее продвижение', 'Внешнее продвижение']
]);


// ===== КОНФИГУРАЦИЯ ИНСТРУМЕНТОВ 2026 =====

const INSTRUMENTS_CONFIG_2026 = {
  'Скидкотряс': {
    spreadsheetId: 'SPREADSHEET_ID_10',
    sheetName: 'Скидкотряс'
  },
  
  'Pop-up 2': {
    spreadsheetId: 'SPREADSHEET_ID_70',
    sheetName: 'Pop-up 2'
  },
  'Pop-up 2 (1/2)': {
    spreadsheetId: 'SPREADSHEET_ID_87',
    sheetName: 'Pop-up 2 (1/2)'
  },
  'Pop-up 2 (2/2)': {
    spreadsheetId: 'SPREADSHEET_ID_23',
    sheetName: 'Pop-up 2 (2/2)'
  },
  'Pop-up (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_5',
    sheetName: 'Pop-up (2/3)'
  },
  'Pop-up (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_86',
    sheetName: 'Pop-up (1/3)'
  },
  'Pop-up (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_79',
    sheetName: 'Pop-up (3/3)'
  },
  'Баннер в категории (2/2)': {
    spreadsheetId: 'SPREADSHEET_ID_30',
    sheetName: 'Баннер в категории (2/2)'
  },
  'Баннер в категории (1/2)': {
    spreadsheetId: 'SPREADSHEET_ID_28',
    sheetName: 'Баннер в категории (1/2)'
  },
  'Баннер 5 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_40',
    sheetName: 'Баннер 5 (3/3)'
  },
  'Баннер 5 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_45',
    sheetName: 'Баннер 5 (2/3)'
  },
  'Баннер 5 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_59',
    sheetName: 'Баннер 5 (1/3)'
  },
  'Баннер 4 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_37',
    sheetName: 'Баннер 4 (3/3)'
  },
  'Баннер 4 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_51',
    sheetName: 'Баннер 4 (2/3)'
  },
  'Баннер 4 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_53',
    sheetName: 'Баннер 4 (1/3)'
  },
  'Баннер 3 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_35',
    sheetName: 'Баннер 3 (3/3)'
  },
  'Баннер 3 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_21',
    sheetName: 'Баннер 3 (2/3)'
  },
  'Баннер 3 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_67',
    sheetName: 'Баннер 3 (1/3)'
  },
  'Баннер 2 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_81',
    sheetName: 'Баннер 2 (3/3)'
  },
  'Баннер 2 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_64',
    sheetName: 'Баннер 2 (2/3)'
  },
  'Баннер 2 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_74',
    sheetName: 'Баннер 2 (1/3)'
  },
  'Закреп товара на лендинге': {
    spreadsheetId: 'SPREADSHEET_ID_26',
    sheetName: 'Закреп товара на лендинге'
  },
  'Баннер 2': {
    spreadsheetId: 'SPREADSHEET_ID_33',
    sheetName: 'Баннер 2'
  },
  'Баннер в карусели на гл. 3 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_62',
    sheetName: 'Баннер в карусели на гл. 3 (3/3)'
  },
  'Баннер в карусели на гл. 3 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_75',
    sheetName: 'Баннер в карусели на гл. 3 (2/3)'
  },
  'Баннер в карусели на гл. 3 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_85',
    sheetName: 'Баннер в карусели на гл. 3 (1/3)'
  },
  'Баннер в карусели на гл. 2 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_66',
    sheetName: 'Баннер в карусели на гл. 2 (3/3)'
  },
  'Баннер в карусели на гл. 2 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_32',
    sheetName: 'Баннер в карусели на гл. 2 (2/3)'
  },
  'Баннер в карусели на гл. 2 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_48',
    sheetName: 'Баннер в карусели на гл. 2 (1/3)'
  },
  'Баннер в карусели на гл. 1 (3/3)': {
    spreadsheetId: 'SPREADSHEET_ID_19',
    sheetName: 'Баннер в карусели на гл. 1 (3/3)'
  },
  'Баннер в карусели на гл. 1 (2/3)': {
    spreadsheetId: 'SPREADSHEET_ID_60',
    sheetName: 'Баннер в карусели на гл. 1 (2/3)'
  },
  'Баннер в карусели на гл. 1 (1/3)': {
    spreadsheetId: 'SPREADSHEET_ID_57',
    sheetName: 'Баннер в карусели на гл. 1 (1/3)'
  },
  'Баннер в карусели на гл. 3': {
    spreadsheetId: 'SPREADSHEET_ID_43',
    sheetName: 'Баннер в карусели на гл. 3'
  },
  'Баннер в карусели на гл. 2': {
    spreadsheetId: 'SPREADSHEET_ID_71',
    sheetName: 'Баннер в карусели на гл. 2'
  },
  'Баннер в карусели на гл. 1': {
    spreadsheetId: 'SPREADSHEET_ID_29',
    sheetName: 'Баннер в карусели на гл. 1'
  },
  'Баннер в подборке': {
    spreadsheetId: 'SPREADSHEET_ID_27',
    sheetName: 'Баннер в подборке'
  },
  'Баннер в подборке 2': {
    spreadsheetId: 'SPREADSHEET_ID_56',
    sheetName: 'Баннер в подборке 2'
  },
  'Баннер в подборке 3': {
    spreadsheetId: 'SPREADSHEET_ID_39',
    sheetName: 'Баннер в подборке 3'
  },
  'Сэмпл. печат. материалов': {
    spreadsheetId: 'SPREADSHEET_ID_76',
    sheetName: 'Сэмпл. печат. материалов'
  },
  'Сэмпл. товаров': {
    spreadsheetId: 'SPREADSHEET_ID_73',
    sheetName: 'Сэмпл. товаров'
  },
  'Съемки обзора (квота 2)': {
    spreadsheetId: 'SPREADSHEET_ID_38',
    sheetName: 'Съемки обзора (квота 2)'
  },
  'Съемки обзора (квота 1)': {
    spreadsheetId: 'SPREADSHEET_ID_46',
    sheetName: 'Съемки обзора (квота 1)'
  },
  'Промокод': {
    spreadsheetId: 'SPREADSHEET_ID_18',
    sheetName: 'Промокод'
  },
  'Листовки в ПВЗ': {
    spreadsheetId: 'SPREADSHEET_ID_1',
    sheetName: 'Листовки в ПВЗ'
  },
  'Буст в ТОП': {
    spreadsheetId: 'SPREADSHEET_ID_69',
    sheetName: 'Буст в ТОП'
  },
  'Брендир-е категории на гл. 2': {
    spreadsheetId: 'SPREADSHEET_ID_55',
    sheetName: 'Брендир-е категории на гл. 2'
  },
  'Брендир-е категории на гл.': {
    spreadsheetId: 'SPREADSHEET_ID_61',
    sheetName: 'Брендир-е категории на гл.'
  },
  'Бренд-полка 8': {
    spreadsheetId: 'SPREADSHEET_ID_83',
    sheetName: 'Бренд-полка 8'
  },
  'Бренд-полка 7': {
    spreadsheetId: 'SPREADSHEET_ID_54',
    sheetName: 'Бренд-полка 7'
  },
  'Бренд-полка 6': {
    spreadsheetId: 'SPREADSHEET_ID_68',
    sheetName: 'Бренд-полка 6'
  },
  'Бренд-полка 5': {
    spreadsheetId: 'SPREADSHEET_ID_4',
    sheetName: 'Бренд-полка 5'
  },
  'Бренд-полка 4': {
    spreadsheetId: 'SPREADSHEET_ID_14',
    sheetName: 'Бренд-полка 4'
  },
  'Бренд-полка 3': {
    spreadsheetId: 'SPREADSHEET_ID_80',
    sheetName: 'Бренд-полка 3'
  },
  'Бренд-полка': {
    spreadsheetId: 'SPREADSHEET_ID_7',
    sheetName: 'Бренд-полка'
  },
  'Бренд-полка 2': {
    spreadsheetId: 'SPREADSHEET_ID_12',
    sheetName: 'Бренд-полка 2'
  },
  'Бейдж на карточке товара': {
    spreadsheetId: 'SPREADSHEET_ID_42',
    sheetName: 'Бейдж на карточке товара'
  },
  'Баннер в категории': {
    spreadsheetId: 'SPREADSHEET_ID_6',
    sheetName: 'Баннер в категории'
  },
  'Баннер 5': {
    spreadsheetId: 'SPREADSHEET_ID_24',
    sheetName: 'Баннер 5'
  },
  'Баннер 4': {
    spreadsheetId: 'SPREADSHEET_ID_72',
    sheetName: 'Баннер 4'
  },
  'Баннер 3': {
    spreadsheetId: 'SPREADSHEET_ID_58',
    sheetName: 'Баннер 3'
  },
  'Pop-up': {
    spreadsheetId: 'SPREADSHEET_ID_9',
    sheetName: 'Pop-up'
  },
  'SMM квота 3': {
    spreadsheetId: 'SPREADSHEET_ID_25',
    sheetName: 'SMM квота 3'
  },
  'SMM квота 2': {
    spreadsheetId: 'SPREADSHEET_ID_36',
    sheetName: 'SMM квота 2'
  },
  'SMM': {
    spreadsheetId: 'SPREADSHEET_ID_63',
    sheetName: 'SMM'
  },

  'PUSH пакет': {
    spreadsheetId: 'SPREADSHEET_ID_47',
    sheetName: 'PUSH пакет'
  },
  'PUSH': {
    spreadsheetId: 'SPREADSHEET_ID_49',
    sheetName: 'PUSH'
  },
  'Push OMNI (до 15% ауд.)': {
    spreadsheetId: 'SPREADSHEET_ID_65',
    sheetName: 'Push OMNI (до 15% ауд.)'
  },
  'Push OMNI (вся ауд.)': {
    spreadsheetId: 'SPREADSHEET_ID_15',
    sheetName: 'Push OMNI (вся ауд.)'
  },
  'Pop-up 3': {
    spreadsheetId: 'SPREADSHEET_ID_82',
    sheetName: 'Pop-up 3'
  }
  ,
  'Колесо удачи 1/12': {
    spreadsheetId: 'SPREADSHEET_ID_77',
    sheetName: 'Колесо удачи 1/12'
  },
  'Колесо удачи 2/12': {
    spreadsheetId: 'SPREADSHEET_ID_3',
    sheetName: 'Колесо удачи 2/12'
  },
  'Колесо удачи 3/12': {
    spreadsheetId: 'SPREADSHEET_ID_78',
    sheetName: 'Колесо удачи 3/12'
  },
  'Колесо удачи 4/12': {
    spreadsheetId: 'SPREADSHEET_ID_50',
    sheetName: 'Колесо удачи 4/12'
  }
  ,
  'Колесо удачи 5/12': {
    spreadsheetId: 'SPREADSHEET_ID_13',
    sheetName: 'Колесо удачи 5/12'
  }
  ,
  'Колесо удачи 6/12': {
    spreadsheetId: 'SPREADSHEET_ID_84',
    sheetName: 'Колесо удачи 6/12'
  }
  ,
  'Колесо удачи 7/12': {
    spreadsheetId: 'SPREADSHEET_ID_34',
    sheetName: 'Колесо удачи 7/12'
  }
  ,
  'Колесо удачи 8/12': {
    spreadsheetId: 'SPREADSHEET_ID_11',
    sheetName: 'Колесо удачи 8/12'
  }
  ,
  'Колесо удачи 9/12': {
    spreadsheetId: 'SPREADSHEET_ID_52',
    sheetName: 'Колесо удачи 9/12'
  }
  ,
  'Колесо удачи 10/12': {
    spreadsheetId: 'SPREADSHEET_ID_31',
    sheetName: 'Колесо удачи 10/12'
  }
  ,
  'Колесо удачи 11/12': {
    spreadsheetId: 'SPREADSHEET_ID_2',
    sheetName: 'Колесо удачи 10/12'
  }
  ,
  'Колесо удачи 12/12': {
    spreadsheetId: 'SPREADSHEET_ID_8',
    sheetName: 'Колесо удачи 11/12'
  }

};

// ===== УТИЛИТАРНЫЕ ФУНКЦИИ =====

/**
 * Переименовывает инструмент согласно карте
 */
function renameInstrument(originalName) {
  return INSTRUMENT_RENAME_MAP.get(originalName) || originalName;
}

function copyFormulasFromTemplate(sheet, templateRowIndex, targetRowIndex, lastCol) {
  // A=1, T=20, U=21, Y=25, Z=26, AC=29, AD=30, AE=31
  const FORMULA_COLUMNS = new Set([1, 20, 21, 25, 26, 29, 30, 31]);

  try {
    // Шаг 1: Очищаем содержимое целевой строки
    sheet.getRange(targetRowIndex, 1, 1, lastCol).clearContent();

    // Шаг 2: Для формульных столбцов — копируем через copyTo
    // copyTo АВТОМАТИЧЕСКИ корректирует относительные ссылки
    // (например V143 → V178 при переносе из строки 143 в 178)
    for (const col of FORMULA_COLUMNS) {
      if (col <= lastCol) {
        const srcCell = sheet.getRange(templateRowIndex, col);
        const dstCell = sheet.getRange(targetRowIndex, col);
        srcCell.copyTo(dstCell, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
      }
    }

    Logger.log(`copyFormulasFromTemplate: ${templateRowIndex} → ${targetRowIndex} OK`);

  } catch (error) {
    Logger.log(`copyFormulasFromTemplate ERROR: ${error.message}`);
    throw error;
  }
}


/**
 * Форматирует дату в DD.MM.YYYY
 */
function formatDate(date) {
  if (!date) return '';
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  return `${day}.${month}.${year}`;
}

/**
 * Получает конфигурацию инструментов по году
 */
function getInstrumentConfig(bookingYear) {
  const year = parseInt(bookingYear);
  if (year === 2025) {
    return INSTRUMENTS_CONFIG_2025;
  } else if (year === 2026) {
    return INSTRUMENTS_CONFIG_2026;
  } else {
    // По умолчанию 2026
    return INSTRUMENTS_CONFIG_2026;
  }
}

function parseDateFromString(dateString) {
    if (!dateString || typeof dateString !== 'string') return null;
    dateString = dateString.trim();

    // 1. Попытка парсинга формата YYYY-MM-DD
    let date = new Date(dateString);
    const isoRegex = /^\d{4}-\d{2}-\d{2}/;
    if (!isNaN(date.getTime()) && isoRegex.test(dateString)) {
        date.setUTCHours(0, 0, 0, 0);
        // Logger.log(`parseDateFromString: Успешно распарсено (ISO) "${dateString}" в ${date.toISOString()}`);
        return date;
    }

    // 2. Попытка парсинга формата DD.MM.YYYY или DD.MM.YY
    // --- ИЗМЕНЕНИЕ ЗДЕСЬ: \d{4} заменено на \d{2,4} ---
    const parts = dateString.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);
    if (!parts) {
         // Logger.log(`parseDateFromString: Строка "${dateString}" не соответствует ни YYYY-MM-DD, ни DD.MM.YYYY/YY`);
        return null;
    }

    const day = parseInt(parts[1], 10);
    const month = parseInt(parts[2], 10);
    // --- ИЗМЕНЕНИЕ ЗДЕСЬ: Обработка 2-значного года ---
    const yearStr = parts[3];
    let year = parseInt(yearStr, 10);
    if (yearStr.length === 2) {
        year += 2000; // Предполагаем 21 век для ГГ
         Logger.log(`parseDateFromString: Обнаружен 2-значный год (${yearStr}), преобразован в ${year}.`);
    }
    // --- КОНЕЦ ИЗМЕНЕНИЯ ---


    if (month < 1 || month > 12 || day < 1 || day > 31) {
         Logger.log(`parseDateFromString: Невалидные значения дня (${day}) или месяца (${month}) в "${dateString}"`);
         return null;
    }

    date = new Date(Date.UTC(year, month - 1, day));

    // Проверка валидности с использованием СКОРРЕКТИРОВАННОГО года
    if (isNaN(date.getTime()) || date.getUTCFullYear() !== year || date.getUTCMonth() !== (month - 1) || date.getUTCDate() !== day) {
         Logger.log(`parseDateFromString: Итоговая дата невалидна или не совпадает с исходными числами для "${dateString}" (год проверки: ${year})`);
        return null;
    }
     // Logger.log(`parseDateFromString: Успешно распарсено (DMY) "${dateString}" в ${date.toISOString()}`);
    return date;
}

function findTemplateRowBelowWeek(sheet, weekHeaderRowIndex, colA, colB) {
  const MAX_LOOKAHEAD = 30;
  const fallbackRow = weekHeaderRowIndex + 1;
  
  if (fallbackRow > sheet.getMaxRows()) {
    return -1;
  }
  
  // Читаем диапазон за один запрос
  const range = sheet.getRange(fallbackRow, colA, Math.min(MAX_LOOKAHEAD, sheet.getMaxRows() - fallbackRow + 1), 2);
  const values = range.getDisplayValues();
  
  for (let i = 0; i < values.length; i++) {
    const a = String(values[i][0]).trim().toUpperCase();
    const b = String(values[i][1]).trim();
    
    // Если пустая строка, пропускаем
    if (!a && !b) continue;
    
    // Если это строка с "НЕДЕЛЯ", останавливаемся
    if (a.startsWith('НЕДЕЛЯ') || a.startsWith('WEEK')) {
      break;
    }
    
    // Первая непустая строка - это шаблон
    return fallbackRow + i;
  }
  
  return fallbackRow;
}

function findWeekRowIndex(targetDate, dateRangeData) {
  if (!targetDate || !(targetDate instanceof Date) || isNaN(targetDate.getTime())) {
    return -1;
  }
  
  const targetTime = targetDate.getTime();
  const weekRegex = /(\d{1,2})\.(\d{1,2})\.(\d{2,4})-(\d{1,2})\.(\d{1,2})\.(\d{2,4})/i;
  
  // Поиск с конца (свежие даты вероятнее)
  for (let i = dateRangeData.length - 1; i >= 0; i--) {
    const cellValue = dateRangeData[i][0];
    
    if (typeof cellValue !== 'string') continue;
    
    const match = cellValue.trim().match(weekRegex);
    if (!match) continue;
    
    const startDateStr = match[1] + '.' + match[2] + '.' + match[3];
    const endDateStr = match[4] + '.' + match[5] + '.' + match[6];
    
    const weekStartDate = parseDateFromString(startDateStr);
    const weekEndDate = parseDateFromString(endDateStr);
    
    if (weekStartDate && weekEndDate) {
      const weekStartTime = weekStartDate.getTime();
      const weekEndTime = weekEndDate.getTime() + 86399999; // +23:59:59.999
      
      if (targetTime >= weekStartTime && targetTime <= weekEndTime) {
        Logger.log('findWeekRowIndex: Найдено в строке ' + (i + 1));
        return i + 1; // Возвращаем номер строки (1-based)
      }
    }
  }
  
  return -1;
}


function findTemplateRowBelowWeek(sheet, weekHeaderRowIndex, colA, colB) {
  const MAX_LOOKAHEAD = 30;
  const fallbackRow = weekHeaderRowIndex + 1;
  
  if (fallbackRow > sheet.getMaxRows()) {
    return -1;
  }
  
  // Читаем диапазон за один запрос
  const range = sheet.getRange(fallbackRow, colA, Math.min(MAX_LOOKAHEAD, sheet.getMaxRows() - fallbackRow + 1), 2);
  const values = range.getDisplayValues();
  
  for (let i = 0; i < values.length; i++) {
    const a = String(values[i][0]).trim().toUpperCase();
    const b = String(values[i][1]).trim();
    
    // Если пустая строка, пропускаем
    if (!a && !b) continue;
    
    // Если это строка с "НЕДЕЛЯ", останавливаемся
    if (a.startsWith('НЕДЕЛЯ') || a.startsWith('WEEK')) {
      break;
    }
    
    // Первая непустая строка - это шаблон
    return fallbackRow + i;
  }
  
  return fallbackRow;
}





function isRowEffectivelyEmptyForInput_(sheet, rowIndex, colB) {
  const v = String(sheet.getRange(rowIndex, colB).getDisplayValue()).trim();
  return v === '';
}

function getInstrumentSheetFromExternalTable(instrument, cache, bookingYear) {
  const cacheKey = `sheet:${instrument}`;
  
  if (cache.has(cacheKey)) {
    return cache.get(cacheKey);
  }
  
  try {
    // ✅ ИСПРАВЛЕНИЕ: Выбираем конфигурацию по году
    const INSTRUMENTS_CONFIG = (bookingYear === '2026') 
      ? INSTRUMENTS_CONFIG_2026 
      : INSTRUMENTS_CONFIG_2025;
    
    const config = INSTRUMENTS_CONFIG[instrument];
    
    if (!config) {
      Logger.log(`❌ Конфигурация для инструмента '${instrument}' не найдена`);
      cache.set(cacheKey, null);
      return null;
    }
    
    const externalSs = SpreadsheetApp.openById(config.spreadsheetId);
    const sheet = externalSs.getSheetByName(config.sheetName);
    
    if (sheet) {
      cache.set(cacheKey, sheet);
      Logger.log(`✓ Инструмент '${instrument}' закэширован`);
      return sheet;
    } else {
      Logger.log(`❌ Лист '${config.sheetName}' не найден`);
      cache.set(cacheKey, null);
      return null;
    }
  } catch (error) {
    Logger.log(`❌ Ошибка открытия таблицы для '${instrument}': ${error}`);
    cache.set(cacheKey, null);
    return null;
  }
}


// ===== ФУНКЦИЯ СОЗДАНИЯ ДС =====
function createAndFillDS(bookedInstruments, commonData) {
  console.log("=== Создание ДС ===");
  const sheetsUrls = [];
  const calculatedInstruments = [];
  let totalAmount = 0;
  
  if (!bookedInstruments || bookedInstruments.length === 0) {
    return { sheetsUrls, calculatedInstruments, totalAmount };
  }
  
  try {
    const dsSs = SpreadsheetApp.openById(CONFIG.dsSpreadsheetId);
    const templateSheet = dsSs.getSheetByName(CONFIG.dsTemplateSheetName);
    const nonMarkedSheet = dsSs.getSheetByName(CONFIG.dsNonMarkedTemplateSheetName);
    
    if (!templateSheet || !nonMarkedSheet) {
      throw new Error("Шаблоны ДС не найдены");
    }
    
    // Разделяем инструменты на маркируемые и немаркируемые
    const grouped = { marked: [], nonMarked: [] };
    bookedInstruments.forEach(inst => {
      if (EXCLUDED_FROM_MARKING.has(inst.instrument)) {
        grouped.nonMarked.push(inst);
      } else {
        grouped.marked.push(inst);
      }
    });
    
    const now = new Date();
    const formattedDate = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd.MM.yyyy_HHmm");
    
    // Создаем ДС для маркируемых инструментов
    if (grouped.marked.length > 0) {
      const sheetName = `${commonData.inn || 'NOINN'}_${formattedDate}_ДС`;
      const newSheet = createDSSheet(dsSs, templateSheet, grouped.marked, commonData, sheetName);
      const url = dsSs.getUrl() + "#gid=" + newSheet.getSheetId();
      sheetsUrls.push({ url: url, text: "ДС (маркируемые инструменты)" });
      
      const calculations = readCalculationsFromDS(newSheet, grouped.marked);
      calculatedInstruments.push(...calculations.instruments);
      totalAmount += calculations.subtotal;
    }
    
    // Создаем ДС для немаркируемых инструментов
    if (grouped.nonMarked.length > 0) {
      const sheetName = `${commonData.inn || 'NOINN'}_${formattedDate}_ДС_немаркируемые`;
      const newSheet = createDSSheet(dsSs, nonMarkedSheet, grouped.nonMarked, commonData, sheetName);
      const url = dsSs.getUrl() + "#gid=" + newSheet.getSheetId();
      sheetsUrls.push({ url: url, text: "ДС (немаркируемые инструменты)" });
      
      const calculations = readCalculationsFromDS(newSheet, grouped.nonMarked);
      calculatedInstruments.push(...calculations.instruments);
      totalAmount += calculations.subtotal;
    }
    
    console.log("ДС создан, листов:", sheetsUrls.length);
    return { sheetsUrls, calculatedInstruments, totalAmount };
    
  } catch (error) {
    console.error("Ошибка создания ДС:", error);
    throw error;
  }
}


function createDSSheet(spreadsheet, templateSheet, instruments, commonData, sheetName) {
  console.log(`Создание листа: ${sheetName}`);
  
  // Копируем шаблон внутри той же таблицы
  const newSheet = templateSheet.copyTo(spreadsheet).setName(sheetName);
  
  const numInstruments = instruments.length;
  const startRow = 8;
  const templateLastColumn = templateSheet.getLastColumn();
  
  // Вставляем дополнительные строки, если инструментов > 1
  if (numInstruments > 1) {
    newSheet.insertRowsBefore(startRow + 1, numInstruments - 1);
    
    // Копируем форматирование
    const sourceRange = newSheet.getRange(startRow, 1, 1, templateLastColumn);
    const targetRange = newSheet.getRange(startRow + 1, 1, numInstruments - 1, templateLastColumn);
    sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);
  }
  
  // Заполняем общие данные
  newSheet.getRange(1, 6).setValue(commonData.inn); // F1
  newSheet.getRange(1, 7).setValue(commonData.category); // G1
  
  // Заполняем инструменты
  for (let i = 0; i < numInstruments; i++) {
    const instrument = instruments[i];
    const rowIndex = startRow + i;
    const renamedInstrument = renameInstrument(instrument.instrument);
    
    // Форматируем дату
    let formattedStartDate = '';
    if (instrument.startDate) {
      const dateObj = parseDateFromString(instrument.startDate);
      if (dateObj) {
        formattedStartDate = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'dd.MM.yyyy');
      }
    }
    
    // Заполняем ячейки
    newSheet.getRange(rowIndex, 1).setValue(i + 1); // A - №
    newSheet.getRange(rowIndex, 2).setValue(renamedInstrument); // B - Инструмент
    newSheet.getRange(rowIndex, 15).setValue(formattedStartDate); // O - Дата
    newSheet.getRange(rowIndex, 16).setValue(instrument.bookingFormat); // P - Формат
    
    if (templateLastColumn >= 19 && instrument.package) {
      newSheet.getRange(rowIndex, 19).setValue(instrument.package); // S - Пакет
    }
  }
  
  SpreadsheetApp.flush();
  return newSheet;
}

function readCalculationsFromDS(dsSheet, instruments) {
  // ✅ УПРОЩЕНО: Возвращаем только инструменты, БЕЗ сбора сумм
  const instrumentsWithSums = instruments.map(inst => {
    return {
      instrument: renameInstrument(inst.instrument),
      originalInstrument: inst.instrument,
      price: 0,  // Не собираем
      bookingFormat: inst.bookingFormat,
      startDate: inst.startDate,
      package: inst.package
    };
  });
  
  return {
    instruments: instrumentsWithSums,
    subtotal: 0  // Не собираем
  };
}


// ===== ФУНКЦИЯ СОЗДАНИЯ МАРКИРОВКИ =====
function createFilledMarking(commonData, instrumentsForMarking, totalAmount) {
  console.log('=== Создание маркировки ===');
  
  if (!instrumentsForMarking || instrumentsForMarking.length === 0) {
    console.log('Нет инструментов для маркировки');
    return { success: false, error: 'Нет инструментов для маркировки' };
  }
  
  try {
    const isSelfPromo = !!commonData.isSelfPromo;
    const templateSs = SpreadsheetApp.openById(CONFIG.markingTemplateId);
    const advertiserSheet = templateSs.getSheetByName(CONFIG.markingAdvertiserSheetName);
    const selfPromoSheet = templateSs.getSheetByName(CONFIG.markingSelfPromoSheetName);
    const codesSheet = templateSs.getSheetByName(CONFIG.markingCodesSheetName);
    
    if (!advertiserSheet || !selfPromoSheet || !codesSheet) {
      throw new Error('Шаблоны маркировки не найдены');
    }
    
    // Создаем новую таблицу
    const now = new Date();
    const formattedDate = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd.MM.yyyy_HHmm');
    const suffix = isSelfPromo ? 'SELF' : 'ADV';
    const newSpreadsheetName = `${suffix}_${commonData.inn || 'NOINN'}_${commonData.brand || 'NOBRAND'}_${formattedDate}`;
    
    const newSpreadsheet = SpreadsheetApp.create(newSpreadsheetName);
    console.log(`Создана таблица маркировки: ${newSpreadsheetName}`);
    
    // Копируем лист с кодами сразу
    const clonedCodesSheet = codesSheet.copyTo(newSpreadsheet);
    clonedCodesSheet.setName(CONFIG.markingCodesSheetName);
    SpreadsheetApp.flush();
    
    if (isSelfPromo) {
      // Копируем шаблон саморекламы в НОВУЮ таблицу
      const clonedSheet = selfPromoSheet.copyTo(newSpreadsheet);
      clonedSheet.setName(CONFIG.markingSelfPromoSheetName);
      SpreadsheetApp.flush();
      
      // Заполняем СКОПИРОВАННЫЙ лист
      fillApplicationDataSelfPromo(clonedSheet, instrumentsForMarking);
      SpreadsheetApp.flush();
      
    } else {
      // Копируем шаблон рекламодателя в НОВУЮ таблицу
      const clonedSheet = advertiserSheet.copyTo(newSpreadsheet);
      clonedSheet.setName(CONFIG.markingAdvertiserSheetName);
      SpreadsheetApp.flush();
      
      // Заполняем СКОПИРОВАННЫЙ лист
      fillApplicationDataAdvertiser(clonedSheet, commonData, instrumentsForMarking, totalAmount);
      SpreadsheetApp.flush();
    }
    
    // Удаляем дефолтный лист
    const sheets = newSpreadsheet.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      const sheet = sheets[i];
      if (sheet.getName().indexOf('Sheet') === 0 || sheet.getName().indexOf('Лист') === 0) {
        try {
          newSpreadsheet.deleteSheet(sheet);
        } catch (e) {
          console.log('Не удалось удалить дефолтный лист');
        }
      }
    }
    
    // Перемещаем в папку
    try {
      const file = DriveApp.getFileById(newSpreadsheet.getId());
      const folder = DriveApp.getFolderById(CONFIG.templateFolderId);
      folder.addFile(file);
      DriveApp.getRootFolder().removeFile(file);
    } catch (e) {
      console.log('Не удалось переместить в папку:', e);
    }
    
    const url = newSpreadsheet.getUrl();
    console.log(`Маркировка создана: ${url}`);
    
    return { success: true, url: url, spreadsheetId: newSpreadsheet.getId() };
    
  } catch (error) {
    console.error('Ошибка создания маркировки:', error);
    return { success: false, error: error.toString() };
  }
}


function fillApplicationDataSelfPromo(sheet, instrumentsData) {
  console.log('Заполнение данных саморекламы...');
  
  const startRow = 13;
  const updates = [];
  
  for (let i = 0; i < instrumentsData.length; i++) {
    const inst = instrumentsData[i];
    const rowIndex = startRow + i;
    const originalName = inst.originalInstrument || inst.instrument;
    
    // B - Название инструмента
    const fullName = renameInstrument(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 2), value: fullName });
    
    // D - Тип инструмента
    const instrumentType = getInstrumentTypeForApplication(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 4), value: instrumentType });
    
    // E - Модель оплаты
    updates.push({ range: sheet.getRange(rowIndex, 5), value: 'Показ' }); // ← ИЗМЕНЕНО С "Цифровая"
    
    // F - mm.ru
    updates.push({ range: sheet.getRange(rowIndex, 6), value: 'mm.ru' });
    
    // G - Код инструмента
    const instrumentName = getInstrumentNameForApplication(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 7), value: instrumentName });
    
    // I - Дата
    let formattedStartDate = '';
    if (inst.startDate) {
      const dateObj = parseDateFromString(inst.startDate);
      if (dateObj) {
        formattedStartDate = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'dd.MM.yyyy');
      }
    }
    updates.push({ range: sheet.getRange(rowIndex, 9), value: formattedStartDate });
  }
  
  updates.forEach(u => u.range.setValue(u.value));
  SpreadsheetApp.flush();
}


function fillApplicationDataAdvertiser(sheet, commonData, instrumentsData, totalAmount) {
  console.log('Заполнение данных рекламодателя...');
  
  const AGENCY_MAP = new Map([
    ['Агентство 1, 0000000000', { name: 'Агентство 1', inn: '0000000000' }],
    ['Агентство 2, 0000000000', { name: 'Агентство 2', inn: '0000000000' }],
    ['Агентство 3, 0000000000', { name: 'Агентство 3', inn: '0000000000' }],
    ['Агентство 4, 0000000000', { name: 'Агентство 4', inn: '0000000000' }],
    ['Агентство 5, 0000000000', { name: 'Агентство 5', inn: '0000000000' }],
    ['Агентство 6, 0000000000', { name: 'Агентство 6', inn: '0000000000' }],
    ['Агентство 7, 0000000000', { name: 'Агентство 7', inn: '0000000000' }],
    ['Агентство 8, 0000000000', { name: 'Агентство 8', inn: '0000000000' }],
    ['Агентство 9, 0000000000', { name: 'Агентство 9', inn: '0000000000' }]
  ]);
  
  // Заполняем агентство
  if (commonData.agency && AGENCY_MAP.has(commonData.agency)) {
    const agencyInfo = AGENCY_MAP.get(commonData.agency);
    sheet.getRange('C8').setValue(agencyInfo.name);
    sheet.getRange('C22').setValue(agencyInfo.name);
    sheet.getRange('C9').setValue(agencyInfo.inn);
    sheet.getRange('C23').setValue(agencyInfo.inn);
    sheet.getRange('C21').setValue(commonData.inn);
  } else {
    if (commonData.inn) {
      sheet.getRange('C9').setValue(commonData.inn);
    }
  }
  
  SpreadsheetApp.flush();
  
  // Заполняем инструменты (строка 30)
  const startRow = 30;
  const updates = [];
  
  for (let i = 0; i < instrumentsData.length; i++) {
    const inst = instrumentsData[i];
    const rowIndex = startRow + i;
    const originalName = inst.originalInstrument || inst.instrument;
    
    // B - Название инструмента
    const fullName = renameInstrument(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 2), value: fullName });
    
    // D - Тип инструмента (Баннер, Текст, Видео и т.д.)
    const instrumentType = getInstrumentTypeForApplication(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 4), value: instrumentType });
    
    // E - Модель оплаты (Показ, Действие, Клик, Иное)
    updates.push({ range: sheet.getRange(rowIndex, 5), value: 'Показ' }); // ← ИЗМЕНЕНО С "Цифровая"
    
    // F - Площадка (mm.ru)
    updates.push({ range: sheet.getRange(rowIndex, 6), value: 'mm.ru' });
    
    // G - Код инструмента
    const instrumentName = getInstrumentNameForApplication(originalName);
    updates.push({ range: sheet.getRange(rowIndex, 7), value: instrumentName });
    
    // I - Дата
    let formattedStartDate = '';
    if (inst.startDate) {
      const dateObj = parseDateFromString(inst.startDate);
      if (dateObj) {
        formattedStartDate = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'dd.MM.yyyy');
      }
    }
    updates.push({ range: sheet.getRange(rowIndex, 9), value: formattedStartDate });
  }
  
  updates.forEach(u => u.range.setValue(u.value));
  SpreadsheetApp.flush();
}


function getInstrumentTypeForApplication(originalInstrument) {
  if (!originalInstrument) return 'Баннер';
  
  // Определяем тип по названию инструмента
  const lower = originalInstrument.toLowerCase();
  
  if (/промо/i.test(originalInstrument)) {
    return 'Текстово-графический блок';
  }
  
  if (/pop-up/i.test(lower) || /попап/i.test(lower)) {
    return 'Баннер';
  }
  
  if (/видео/i.test(lower) || /video/i.test(lower)) {
    return 'Видео';
  }
  
  if (/smm/i.test(lower)) {
    return 'Текстово-графический блок';
  }
  
  if (/push/i.test(lower)) {
    return 'Текст';
  }
  
  // По умолчанию
  return 'Баннер';
}



function sanitizeValueForHash(input, timezone) {
  if (input === null || typeof input === 'undefined') return '';
  if (input instanceof Date) {
    return Utilities.formatDate(input, timezone, "yyyy-MM-dd'T'HH:mm:ss'Z'");
  }
  return String(input).trim();
}

function getInstrumentNameForApplication(originalInstrument) {
  if (!originalInstrument) return '';
  
  // Особые правила для Pop-up
  if (/Pop-up/i.test(originalInstrument)) {
    return 'Pop-up';
  }
  
  // Возвращаем переименованный инструмент
  return renameInstrument(originalInstrument);
}

// ===== ГЛАВНАЯ ФУНКЦИЯ ОБРАБОТКИ =====
function submitMultipleBookings(formData) {
  console.log('submitMultipleBookings');
  const commonData = formData.commonData;
  const originalInstrumentsData = formData.instrumentsData;
  const sheetsUrls = [];
  let markingUrl = null;

  try {
    // Шаг 1
    console.log('Шаг 1');
    const bookingResult = processBookingDataOnly(formData);

    if (!bookingResult.success) {
      const errorText = bookingResult.error
        || (bookingResult.details || [])
            .filter(d => d.error)
            .map(d => `• ${d.instrument}: ${d.error}`)
            .join('\n')
        || 'Неизвестная ошибка при обработке бронирования';

      return {
        success: false,
        message: 'Ошибка обработки бронирования',
        error: errorText,
        urls: [],
        totalAmount: 0,
        instruments: []
      };
    }

    const allDetails = bookingResult.details;
    const instrumentsSummary = bookingResult.instrumentsSummary;
    const totalAmount = bookingResult.totalAmount || 0;

    // Шаг 2
    console.log('Шаг 2');
    const placementsResult = writeToPlacementsAllDetails(allDetails, commonData, originalInstrumentsData);
    if (!placementsResult.success) {
      console.error('Ошибка шага 2: ', placementsResult.error);
    }

    // Шаг 3
    console.log('Шаг 3');
    try {
      writeToAnswersSheet(originalInstrumentsData, commonData, instrumentsSummary);
    } catch (error) {
      console.error('Ошибка шага 3: ', error);
    }

    // Шаг 4
    console.log('Шаг 4');
    const bookedInstruments = originalInstrumentsData.filter(inst => inst.bookingType === 'Забронировано');
    if (bookedInstruments.length > 0) {
      console.log('Создание ДС');
      const dsResult = createAndFillDS(bookedInstruments, commonData);
      if (dsResult.sheetsUrls && dsResult.sheetsUrls.length > 0) {
        sheetsUrls.push(...dsResult.sheetsUrls);
        console.log('ДС создано, листов: ' + dsResult.sheetsUrls.length);
      }
    }

    // Шаг 5
    console.log('Шаг 5');
    const instrumentsForMarking = bookedInstruments
      ? bookedInstruments.filter(inst => !EXCLUDEDFROMMARKING.has(inst.instrument) && !NONMARKEDINSTRUMENTS.has(inst.instrument))
      : [];

    if (instrumentsForMarking.length > 0) {
      console.log('Создание маркировки');
      const markingResult = createFilledMarking(commonData, instrumentsForMarking, totalAmount);
      if (markingResult.success && markingResult.url) {
        markingUrl = markingResult.url;
        sheetsUrls.push({ url: markingResult.url, text: 'Маркировка' });
        console.log('Маркировка: ' + markingResult.url);
      }
    }

    let message = `✅ Готово! Обработано позиций: ${originalInstrumentsData.length}\n`;
    if (instrumentsSummary && instrumentsSummary.length > 0) {
      instrumentsSummary.forEach(item => {
        message += `\n${item.instrument}: ${formatAmount(item.amount)} ₽ (${item.rows} стр.)`;
      });
      message += `\n\nИтого: ${formatAmount(totalAmount)} ₽`;
    }
    if (sheetsUrls.length > 0) {
      message += `\n\nСозданных файлов: ${sheetsUrls.length}`;
    }

    console.log('submitMultipleBookings завершён успешно');

    return {
      success: true,
      message: message,
      urls: sheetsUrls,
      totalAmount: totalAmount,
      instruments: instrumentsSummary,
      markingUrl: markingUrl
    };

  } catch (error) {
    console.error('submitMultipleBookings ОШИБКА: ', error);
    return {
      success: false,
      message: 'Произошла непредвиденная ошибка',
      error: error.message || error.toString(),
      urls: sheetsUrls,
      totalAmount: 0,
      instruments: []
    };
  }
}

/**
 * Отмена бронирования. Вызывается из cancel_form.html через google.script.run.
 * @param {Object} cancelData - { manager, instrument, startDate, bookingYear }
 */
/**
 * Отмена бронирования. Вызывается из cancel_form.html через google.script.run.
 * @param {Object} cancelData - { manager, instrument, startDate, bookingYear }
 */
/**
 * Функция отмены бронирования
 */
function cancelBooking(cancelData) {
  try {
    console.log('cancelBooking START', cancelData);

    const instrumentConfig = INSTRUMENTS_CONFIG_2026[cancelData.instrument];
    
    if (!instrumentConfig) {
      throw new Error(`Конфиг для инструмента ${cancelData.instrument} не найден.`);
    }

    const ss = SpreadsheetApp.openById(instrumentConfig.spreadsheetId);
    const instrumentSheet = ss.getSheetByName(instrumentConfig.sheetName);
    
    if (!instrumentSheet) {
      throw new Error(`Лист ${instrumentConfig.sheetName} не найден в таблице.`);
    }

    const lastRow = instrumentSheet.getLastRow();
    if (lastRow < 3) {
      throw new Error(`Нет данных в листе инструмента ${cancelData.instrument}.`);
    }

    // Базовые столбцы: F - Дата (6), G - Статус (7)
    const dates = instrumentSheet.getRange(1, 6, lastRow, 1).getValues();
    const statuses = instrumentSheet.getRange(1, 7, lastRow, 1).getValues();
    
    // НОВЫЕ СТОЛБЦЫ ДЛЯ ПРОВЕРКИ ГРАНИЦ БРОНИ: H (Менеджер), K (Бренд), S (Хэш)
    const managers = instrumentSheet.getRange(1, 8, lastRow, 1).getValues();
    const brands = instrumentSheet.getRange(1, 11, lastRow, 1).getValues();
    const hashes = instrumentSheet.getRange(1, 19, lastRow, 1).getValues();
    
    // P - Категория (16)
    const categories = instrumentSheet.getRange(1, 16, lastRow, 1).getValues();

    const startDate = parseDateFromString(cancelData.startDate);
    if (!startDate) {
      throw new Error(`Некорректная начальная дата: ${cancelData.startDate}`);
    }

    const targetDateString = formatDate(startDate);

    let firstCancelRow = -1;
    let numCancelRows = 0;
    let categoryFromSheet = '';

    // Ищем первую строку с нужной датой и активным бронированием
    for (let r = 2; r < lastRow; r++) { // Начинаем с 3-й строки (индекс 2)
      const rowDateObj = dates[r][0];
      const rowStatus = statuses[r][0] ? String(statuses[r][0]).trim() : '';

      if (rowDateObj instanceof Date) {
        const dStr = formatDate(rowDateObj);
        
        if (dStr === targetDateString && (rowStatus === 'Забронировано' || rowStatus === 'Предбронь')) {
          
          // Проверяем менеджера (защита от отмены чужой брони, если даты совпали случайно)
          const startManager = String(managers[r][0] || '').trim();
          if (cancelData.manager && startManager !== '' && startManager !== String(cancelData.manager).trim()) {
             continue; // Это бронь другого менеджера, ищем дальше
          }

          firstCancelRow = r + 1; // Перевод 0-index в 1-index API Sheets
          categoryFromSheet = categories[r][0] || '';

          const startHash = String(hashes[r][0] || '').trim();
          const startBrand = String(brands[r][0] || '').trim();

          // Ищем сколько подряд строк занято (отменяем только текущий блок)
          let k = r;
          while (k < lastRow) {
            const currentStatus = statuses[k][0] ? String(statuses[k][0]).trim() : '';
            const currentHash = String(hashes[k][0] || '').trim();
            const currentManager = String(managers[k][0] || '').trim();
            const currentBrand = String(brands[k][0] || '').trim();

            if (currentStatus === 'Забронировано' || currentStatus === 'Предбронь') {
              
              // Логика разграничения бронирований
              if (startHash !== '') {
                // Если есть сгенерированный хэш, он должен строго совпадать
                if (currentHash !== startHash) break;
              } else {
                // Если хэша нет (для старых броней), проверяем совпадение менеджера и бренда
                if (currentManager !== startManager || currentBrand !== startBrand) break;
              }

              numCancelRows++;
              k++;
            } else {
              break;
            }
          }
          break; // Выходим из внешнего цикла поиска, так как нужный блок найден
        }
      }
    }

    if (firstCancelRow === -1) {
      return { success: false, error: `Активное бронирование на дату ${cancelData.startDate} не найдено.` };
    }

    const rowsToCancel = [];
    for (let i = 0; i < numCancelRows; i++) {
      rowsToCancel.push(firstCancelRow + i);
    }

    // X - Сумма (24)
    const xValues = instrumentSheet.getRange(firstCancelRow, 24, numCancelRows, 1).getValues();
    let totalCanceledAmount = 0;
    for (let i = 0; i < xValues.length; i++) {
      const cellVal = xValues[i][0];
      let amount = 0;
      if (typeof cellVal === 'number') {
        amount = cellVal;
      } else if (typeof cellVal === 'string' && cellVal.trim() !== '') {
        const cleanVal = cellVal.replace(/\s/g, '').replace(/,/g, '.');
        const parsed = parseFloat(cleanVal);
        if (!isNaN(parsed)) amount = parsed;
      }
      totalCanceledAmount += amount;
    }

    // Возвращаем статус "Доступно" в G (7)
    const availableValues = rowsToCancel.map(() => ['Доступно']);
    instrumentSheet.getRange(firstCancelRow, 7, numCancelRows, 1).setValues(availableValues);

    // Очищаем: H(8), K(11), L(12), M(13), N(14), P(16), Q(17), S(19), T(20), X(24)
    const COLSTOCLEAR = [8, 11, 12, 13, 14, 16, 17, 19, 20, 24];
    const emptyValues = rowsToCancel.map(() => ['']);
    
    COLSTOCLEAR.forEach(col => {
      instrumentSheet.getRange(firstCancelRow, col, numCancelRows, 1).setValues(emptyValues);
    });

    SpreadsheetApp.flush();

    // Запись в Answers (отмены)
    writeToAnswersCancellation({
      cancelDate: new Date(),
      instrumentName: cancelData.instrument,
      startDate: startDate,
      manager: cancelData.manager, 
      category: categoryFromSheet,
      amount: totalCanceledAmount
    });

    console.log(`Отменен инструмент: ${cancelData.instrument}`);


    console.log('cancelBooking SUCCESS', 'rows:', numCancelRows, 'totalAmount:', totalCanceledAmount);
    return { success: true, message: `Бронирование успешно отменено. Освобождено строк: ${numCancelRows}.` };

  } catch (error) {
    console.error('cancelBooking ERROR', error);
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Записывает данные об отмене в лист "Отмены" таблицы 18iVj3vW4R8NYUBOHMIp8qXi65qU3RkJlQUQNQq7ATfM
 * Столбцы: A=дата отмены, B=инструмент, C=пусто, D=начало брони, E=менеджер, F=категория, G=сумма
 */
function writeToAnswersCancellation(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.answersSheetId);

    let sheet = ss.getSheetByName('Отмены');
    if (!sheet) {
      // Создаём лист если его ещё нет
      sheet = ss.insertSheet('Отмены');
      sheet.getRange(1, 1, 1, 7).setValues([[
        'Дата отмены',   // A
        'Инструмент',    // B
        '',              // C - не используется
        'Начало брони',  // D
        'Менеджер',      // E
        'Категория',     // F
        'Сумма'          // G
      ]]);
    }

    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 7).setValues([[
      data.cancelDate,      // A - дата когда было удаление
      data.instrumentName,  // B - название инструмента
      '',                   // C - не используется
      data.startDate,       // D - начальная дата отменяемой брони из формы
      data.manager,         // E - менеджер из формы
      data.category,        // F - категория из столбца P листа инструмента
      data.amount || 0      // G - сумма из столбца X листа инструмента
    ]]);

    SpreadsheetApp.flush();
    console.log('writeToAnswersCancellation: записана строка', nextRow);

  } catch (error) {
    console.error('writeToAnswersCancellation ERROR:', error);
    // Не бросаем ошибку наверх — основная операция отмены уже выполнена
  }
}


function formatAmount(amount) {
  if (!amount) return '0';
  return amount.toLocaleString('ru-RU');
}


// ===== ФУНКЦИИ ЗАПИСИ В ТАБЛИЦУ ОТВЕТОВ =====

/**
 * Подготавливает данные для записи в таблицу Ответов
 */
function prepareAnswersData(formData, dsUrl) {
  const timestamp = new Date();
  const data = [];

  formData.instruments.forEach((inst, index) => {
    const row = [
      timestamp,
      formData.brand,
      formData.agency,
      formData.inn,
      formData.manager,
      formData.contractNumber,
      formData.contractDate,
      formData.bookingYear || '2026',
      inst.instrument,
      inst.startDate,
      inst.endDate || '',
      inst.bookingType || '',
      inst.type || '',
      inst.package || '',
      inst.bookingMonth || '',
      inst.price || '',
      inst.links || '',
      inst.additionalInfo || '',
      dsUrl
    ];
    data.push(row);
  });

  return data;
}

/**
 * Записывает данные в таблицу Ответов
 */
function writeToAnswersSheet(instrumentsData, commonData, instrumentsSummary) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.answersSheetId);
    const sheet = ss.getSheetByName(CONFIG.answersSheetName);

    if (!sheet) {
      throw new Error(`Лист "${CONFIG.answersSheetName}" не найден`);
    }

    const timestamp = new Date();
    const rowsForAnswers = [];

    instrumentsData.forEach((inst, index) => {
      let dateValueForAnswers = null;
      if (inst.startDate) {
        dateValueForAnswers = parseDateFromString(inst.startDate);
      }

      // Берём сумму по индексу — это гарантирует правильное сопоставление
      // даже если один инструмент встречается несколько раз с разными датами
      const summaryItem = instrumentsSummary && instrumentsSummary[index]
        ? instrumentsSummary[index]
        : null;
      const instrumentAmount = summaryItem ? (summaryItem.amount || 0) : 0;

      const row = [
        timestamp,                          // A - Временная метка
        inst.instrument,                    // B - Инструмент
        inst.bookingFormat,                 // C - Формат бронирования
        inst.bookingMonth,                  // D - Месяц бронирования
        dateValueForAnswers,                // E - Дата начала
        commonData.manager,                 // F - Менеджер
        commonData.inn,                     // G - ИНН
        commonData.brand,                   // H - Бренд
        inst.package,                       // I - Пакет
        commonData.agency,                  // J - Агентство
        commonData.category,                // K - Категория
        commonData.partnerType,             // L - Тип партнера
        inst.quantity,                      // M - Количество
        inst.bookingType,                   // N - Тип бронирования
        inst.type,                          // O - Тип (доп. услуга)
        commonData.bookingYear || '2026',   // P - Год
        inst.type,       // Q - Способ оплаты
        commonData.commercialManager,       // R - Коммерческий менеджер
        instrumentAmount                    // S - Сумма по данному инструменту ← НОВОЕ
      ];

      rowsForAnswers.push(row);
    });

    if (rowsForAnswers.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsForAnswers.length, rowsForAnswers[0].length)
           .setValues(rowsForAnswers);
      SpreadsheetApp.flush();
    }

    return true;

  } catch (error) {
    console.error('Ошибка записи в таблицу Ответов:', error);
    throw error;
  }
}


function findLastOccupiedRow(sheet, weekHeaderRowIndex, colB) {
  const MAX_LOOKAHEAD = 50;
  let lastOccupiedRow = weekHeaderRowIndex; // По умолчанию - строка недели
  
  // Читаем диапазон столбца B (инструменты)
  const startRow = weekHeaderRowIndex + 1;
  const numRowsToCheck = Math.min(MAX_LOOKAHEAD, sheet.getMaxRows() - startRow + 1);
  
  if (numRowsToCheck <= 0) return lastOccupiedRow;
  
  const values = sheet.getRange(startRow, colB, numRowsToCheck, 1).getDisplayValues();
  
  for (let i = 0; i < values.length; i++) {
    const cellValue = String(values[i][0]).trim().toUpperCase();
    
    // Если встретили "НЕДЕЛЯ" - это уже следующая неделя, останавливаемся
    if (cellValue.startsWith('НЕДЕЛЯ') || cellValue.startsWith('WEEK')) {
      break;
    }
    
    // Если ячейка не пустая - это занятая строка
    if (cellValue !== '') {
      lastOccupiedRow = startRow + i;
    }
  }
  
  return lastOccupiedRow;
}



// ===== ФУНКЦИИ ЗАПИСИ В ТАБЛИЦУ РАЗМЕЩЕНИЯ =====
function writeToPlacements(details, commonData, originalInstrumentsData) {
  Logger.log('--- writeToPlacements v22 (Хэш берем из деталей) ---');
  
  if (!details || !Array.isArray(details) || !commonData || !originalInstrumentsData || !Array.isArray(originalInstrumentsData)) {
    return { success: false, error: 'invalid args' };
  }
  if (originalInstrumentsData.length === 0) return { success: true, error: null };

  const placementsSpreadsheetId = 'SPREADSHEET_ID_17';
  const placementsSheetName = 'Бронирования'; 
  const COLA = 1;
  const COLB = 2;
  const COLC = 3;
  const COLF = 6;
  const COLKCATEGORY = 11;
  const COLLAGENCY = 12;
  const COLMMANAGER = 13;
  const COLSCOMMERCIAL = 19;
  const COLU_PLACEMENTS = 21; // U (Хэш)
  const COLVINN = 22;

  let placementsSs, placementsSheet;
  let overallSuccess = true;
  const errors = [];
  let hadFilter = false;

  try {
    placementsSs = getCachedSpreadsheet(placementsSpreadsheetId);
    placementsSheet = placementsSs.getSheetByName(placementsSheetName) || placementsSs.getSheets()[0];
    
    const lastCol = placementsSheet.getMaxColumns();
    const existingFilter = placementsSheet.getFilter();
    
    if (existingFilter) {
      hadFilter = true;
      existingFilter.remove();
      SpreadsheetApp.flush();
    }

    const lastRowPlacements = placementsSheet.getLastRow();
    const dateRangeData = lastRowPlacements >= 1 ? placementsSheet.getRange(1, COLA, lastRowPlacements, 1).getDisplayValues() : [];
    
    const instrumentsByWeek = {};
    const processedOriginalIndexes = new Set();

    for (let originalIndex = 0; originalIndex < originalInstrumentsData.length; originalIndex++) {
      if (processedOriginalIndexes.has(originalIndex)) continue;
      const instrumentOriginal = originalInstrumentsData[originalIndex];
      const startDate = parseDateFromString(instrumentOriginal.startDate);
      if (!startDate) { processedOriginalIndexes.add(originalIndex); continue; }

      const weekHeaderRowIndex = findWeekRowIndex(startDate, dateRangeData);
      if (weekHeaderRowIndex !== -1) {
        if (!instrumentsByWeek[weekHeaderRowIndex]) instrumentsByWeek[weekHeaderRowIndex] = [];
        instrumentsByWeek[weekHeaderRowIndex].push({ original: instrumentOriginal, common: commonData });
        processedOriginalIndexes.add(originalIndex);
      }
    }

    const sortedWeekIndices = Object.keys(instrumentsByWeek).map(Number).sort((a, b) => b - a);

    for (const weekHeaderRowIndex of sortedWeekIndices) {
      const instrumentsForThisWeek = instrumentsByWeek[weekHeaderRowIndex];
      const templateRowIndex = findTemplateRowBelowWeek(placementsSheet, weekHeaderRowIndex, COLA, COLB);
      if (templateRowIndex === -1) continue;

      let insertAfterRow = templateRowIndex;
      while (insertAfterRow < placementsSheet.getMaxRows()) {
        const a = String(placementsSheet.getRange(insertAfterRow+1, COLA).getDisplayValue()).trim().toUpperCase();
        if (a.startsWith('НЕДЕЛЯ') || a.startsWith('WEEK') || (!a && !String(placementsSheet.getRange(insertAfterRow+1, COLB).getDisplayValue()).trim())) break;
        insertAfterRow++;
      }

      for (let i = 0; i < instrumentsForThisWeek.length; i++) {
        const item = instrumentsForThisWeek[i];
        
        // Достаем хэш, который мы передали из хэндлеров Шага 1
        const detailObj = details.find(d => d.instrument === item.original.instrument);
        const itemHash = detailObj && detailObj.hash ? detailObj.hash : '';

        let targetRowForWrite = -1;
        if (i === 0 && isRowEffectivelyEmptyForInput(placementsSheet, templateRowIndex, COLB)) {
          targetRowForWrite = templateRowIndex;
          clearRowValuesKeepFormulasAndValidations(placementsSheet, targetRowForWrite, lastCol);
          insertAfterRow = templateRowIndex;
        } else {
          placementsSheet.insertRowAfter(insertAfterRow);
          targetRowForWrite = insertAfterRow + 1;
          insertAfterRow = targetRowForWrite;
          copyFormulasFromTemplate(placementsSheet, templateRowIndex, targetRowForWrite, lastCol);
        }

        placementsSheet.getRange(targetRowForWrite, COLB).setValue(item.common.brand);
        placementsSheet.getRange(targetRowForWrite, COLC).setValue(item.original.instrument);
        placementsSheet.getRange(targetRowForWrite, COLF).setValue(item.original.type);
        placementsSheet.getRange(targetRowForWrite, COLKCATEGORY).setValue(item.common.category);
        placementsSheet.getRange(targetRowForWrite, COLLAGENCY).setValue(item.common.agency);
        placementsSheet.getRange(targetRowForWrite, COLMMANAGER).setValue(item.common.manager);
        placementsSheet.getRange(targetRowForWrite, COLSCOMMERCIAL).setValue(item.common.commercialManager);
        placementsSheet.getRange(targetRowForWrite, COLVINN).setValue(item.common.inn);
        placementsSheet.getRange(targetRowForWrite, COLU_PLACEMENTS).setValue(itemHash); // Пишем хэш
      }
    }
    SpreadsheetApp.flush();
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (hadFilter && placementsSheet) {
      try {
        const lastRow = placementsSheet.getLastRow();
        const lastCol = placementsSheet.getMaxColumns();
        if (lastRow >= 1 && lastCol >= 1) placementsSheet.getRange(1, 1, lastRow, lastCol).createFilter();
      } catch (e) {}
    }
  }

  return { success: overallSuccess, error: errors.length > 0 ? errors.join(', ') : null };
}




function isRowEffectivelyEmptyForInput(sheet, rowIndex, colB) {
  const v = String(sheet.getRange(rowIndex, colB).getDisplayValue()).trim();
  return v === '';
}

function clearRowValuesKeepFormulasAndValidations(sheet, rowIndex, lastCol) {
  const range = sheet.getRange(rowIndex, 1, 1, lastCol);
  const formulas = range.getFormulas()[0];
  const values = range.getValues()[0];

  for (let c = 0; c < lastCol; c++) {
    // ✅ НЕ ТРОГАТЬ столбцы с формулами: A (0), U (20), AC (28)
    if (c === 0 || c === 20 || c === 28) continue;
    
    // Пропускаем ячейки с формулами
    if (formulas[c]) continue;
    
    // Пропускаем пустые
    if (values[c] === null || values[c] === '') continue;
    
    values[c] = null;
  }

  range.setValues([values]);
}







// ===== ОБРАБОТЧИКИ БРОНИРОВАНИЙ ПО ТИПАМ =====
function callAppropriateHandler(
  bookingFormat, instrumentName, bookingDate, bookingMonth, bookingStatus, 
  manager, inn, brand, packageName, agency, quantity, category, partnerType, 
  sheetCache, bookingActivityType, commercialManager
) {
  console.log('Вызов хэндлера для формата:', bookingFormat);
  console.log('instrumentName:', instrumentName);

  try {
    // ==========================================
    // ГЕНЕРАЦИЯ ХЭША НА ЭТАПЕ БРОНИРОВАНИЯ
    // ==========================================
    let generatedHash = "";
    if (sheetCache && sheetCache.sheet) {
      const instSs = sheetCache.sheet.getParent();
      const timezone = instSs.getSpreadsheetTimeZone();
      
      const a1ValueRaw = sheetCache.sheet.getRange('A1').getValue();
      const a1Value = sanitizeValueForHash(a1ValueRaw, timezone);
      
      const mValue = sanitizeValueForHash(inn, timezone);
      const jValue = sanitizeValueForHash(agency, timezone);
      const hValue = sanitizeValueForHash(manager, timezone);
      const fValue = sanitizeValueForHash(bookingActivityType || '', timezone);
      
      const stringToHash = `${bookingDate || bookingMonth || ''}${mValue}${jValue}${hValue}${a1Value}${fValue}`;
      generatedHash = MD5OPTIMIZED(stringToHash);
    }
    // ==========================================

    // Приводим формат к нижнему регистру для надежности
    const format = String(bookingFormat).trim().toLowerCase();

    // Поддерживаем как старые английские, так и новые русские форматы из выпадающего списка
    if (format === 'weekly' || format === '2week' || format === '3week' || format === 'недельный' || format === 'неделя') {
      return handleWeeklyBooking(
        sheetCache, bookingDate, bookingStatus, manager, inn, brand, 
        packageName, agency, instrumentName, quantity, category, partnerType, 
        bookingActivityType, commercialManager, generatedHash
      );
    } else if (format === 'daily' || format === 'дневной' || format === 'день') {
      return handleDailyBooking(
        sheetCache, bookingDate, bookingStatus, manager, inn, brand, 
        packageName, agency, instrumentName, quantity, category, partnerType, 
        bookingActivityType, commercialManager, generatedHash
      );
    } else if (format === 'monthly' || format === 'месячный' || format === 'месяц') {
      return handleMonthlyBooking(
        sheetCache, bookingMonth, bookingStatus, manager, inn, brand, 
        packageName, agency, instrumentName, quantity, category, partnerType, 
        bookingActivityType, commercialManager, generatedHash
      );
    } else if (format === '4-week' || format === '4week' || format === '4 недели') {
      return handleFourWeeklyBooking(
        sheetCache, bookingDate, bookingStatus, manager, inn, brand, 
        packageName, agency, instrumentName, quantity, category, partnerType, 
        bookingActivityType, commercialManager, generatedHash
      );
    } else if (format === '5-week' || format === '5week' || format === '5 недель') {
      return handleFiveWeeklyBooking(
        sheetCache, bookingDate, bookingStatus, manager, inn, brand, 
        packageName, agency, instrumentName, quantity, category, partnerType, 
        bookingActivityType, commercialManager, generatedHash
      );
    } else {
      console.error('Неизвестный формат бронирования:', bookingFormat);
      return { success: false, error: `Неизвестный формат бронирования: ${bookingFormat} для ${instrumentName}`, details: [], totalAmount: 0, processedRows: 0 };
    }
  } catch (error) {
    console.error(`Ошибка в callAppropriateHandler:`, error);
    return { success: false, error: error.toString(), details: [], totalAmount: 0, processedRows: 0 };
  }
}

function handleDailyBooking(
  sheetCache, bookingDate, bookingStatus, manager, inn, brand,
  packageName, agency, instrumentName, quantity, category,
  partnerType, bookingActivityType, commercialManager, generatedHash
) {
  Logger.log("Начало handleDailyBooking для инструмента: " + instrumentName);
  
  const instrumentSheet = sheetCache.sheet;
  const statusValues = sheetCache.statusValues;

  if (!bookingDate || !(bookingDate instanceof Date) || isNaN(bookingDate.getTime())) {
    return { success: false, error: "Некорректная дата бронирования.", details: [], totalAmount: 0, processedRows: 0 };
  }

  const targetTimestamp = bookingDate.getTime();
  let startRowIndex = -1;

  for (let i = 0; i < statusValues.length; i++) {
    const row = statusValues[i];
    const dateVal = row[5]; // Столбец F (индекс 5)
    
    if (dateVal instanceof Date) {
      const utc00 = new Date(Date.UTC(dateVal.getUTCFullYear(), dateVal.getUTCMonth(), dateVal.getUTCDate(), 0, 0, 0, 0));
      if (utc00.getTime() === targetTimestamp) {
        startRowIndex = i;
        break;
      }
    }
  }

  if (startRowIndex === -1) {
    return { success: false, error: "Указанная дата не найдена в таблице.", details: [], totalAmount: 0, processedRows: 0 };
  }

  const actualRowNumber = startRowIndex + 1;
  const row = statusValues[startRowIndex];
  const currentStatus = row[6] ? String(row[6]).trim() : "";
  const isAvailable = (!currentStatus || currentStatus === "Доступно");

  if (!isAvailable) {
    return { success: false, error: "Статус на эту дату: " + currentStatus + ".", details: [], totalAmount: 0, processedRows: 0 };
  }

  try {
    const COLG = 7;
    const COLK = 11;
    const COLT = 20;
    const COLX = 24;
    const COLS = 19;

    instrumentSheet.getRange(actualRowNumber, COLG, 1, 3).setValues([[bookingStatus, manager, commercialManager]]);
    instrumentSheet.getRange(actualRowNumber, COLK, 1, 7).setValues([[brand, agency, inn, packageName, quantity, category, partnerType]]);
    instrumentSheet.getRange(actualRowNumber, COLT, 1, 1).setValue(bookingActivityType);

    if (generatedHash) {
      instrumentSheet.getRange(actualRowNumber, COLS, 1, 1).setValue(generatedHash);
    }

    let amount = 0;

    // Обнуление суммы для способа оплаты "Подарок"
    if (bookingActivityType === "Подарок") {
      instrumentSheet.getRange(actualRowNumber, COLX).setValue(0);
      amount = 0;
    } else {
      const cellValue = instrumentSheet.getRange(actualRowNumber, COLX).getValue();
      if (typeof cellValue === 'number') {
        amount = cellValue;
      } else if (typeof cellValue === 'string' && cellValue.trim() !== '') {
        const cleanValue = cellValue.replace(/\s/g, '').replace(/,/g, '.');
        const parsed = parseFloat(cleanValue);
        if (!isNaN(parsed)) amount = parsed;
      }
    }

    const rowDate = statusValues[startRowIndex][5];
    
    return {
      success: true,
      processedRows: 1,
      details: [{
        row: actualRowNumber,
        instrument: instrumentName,
        bookingDate: (rowDate instanceof Date) ? rowDate.toISOString() : null,
        bookingStatus: bookingStatus,
        manager: manager,
        amount: amount,
        hash: generatedHash
      }],
      totalAmount: amount
    };
  } catch (error) {
    return { success: false, error: error.toString(), details: [], totalAmount: 0, processedRows: 0 };
  }
}


function handleWeeklyBooking(
  sheetCache, bookingDate, bookingStatus, manager, inn, brand,
  packageName, agency, instrumentName, quantity, category,
  partnerType, bookingActivityType, commercialManager, generatedHash
) {
  Logger.log("Начало handleWeeklyBooking для инструмента: " + instrumentName);
  
  const instrumentSheet = sheetCache.sheet;
  const statusValues = sheetCache.statusValues;

  if (!bookingDate || !(bookingDate instanceof Date) || isNaN(bookingDate.getTime())) {
    return { success: false, error: "Некорректная дата бронирования.", details: [], totalAmount: 0, processedRows: 0 };
  }

  const targetTimestamp = bookingDate.getTime();
  let startRowIndex = -1;

  for (let i = 0; i < statusValues.length; i++) {
    const row = statusValues[i];
    const dateVal = row[5];
    
    if (dateVal instanceof Date) {
      const utc00 = new Date(Date.UTC(dateVal.getUTCFullYear(), dateVal.getUTCMonth(), dateVal.getUTCDate(), 0, 0, 0, 0));
      if (utc00.getTime() === targetTimestamp) {
        startRowIndex = i;
        break;
      }
    }
  }

  if (startRowIndex === -1) {
    return { success: false, error: "Указанная дата не найдена в таблице.", details: [], totalAmount: 0, processedRows: 0 };
  }

  const rowsToUpdate = [];
  for (let day = 0; day < 7; day++) {
    const rowIndex = startRowIndex + day;
    if (rowIndex >= statusValues.length) break;

    const actualRowNumber = rowIndex + 1;
    const row = statusValues[rowIndex];
    const currentStatus = row[6] ? String(row[6]).trim() : "";
    const isAvailable = (!currentStatus || currentStatus === "Доступно");

    if (isAvailable) {
      rowsToUpdate.push(actualRowNumber);
    }
  }

  if (rowsToUpdate.length === 0) {
    return { success: false, error: "Нет свободных дат для бронирования.", details: [], totalAmount: 0, processedRows: 0 };
  }

  try {
    const COLG = 7;
    const COLK = 11;
    const COLT = 20;
    const COLX = 24;
    const COLS = 19;

    const firstRow = rowsToUpdate[0];
    const numRows = rowsToUpdate.length;

    const updateValuesGHI = rowsToUpdate.map(() => [bookingStatus, manager, commercialManager]);
    instrumentSheet.getRange(firstRow, COLG, numRows, 3).setValues(updateValuesGHI);

    const updateValuesKQ = rowsToUpdate.map(() => [brand, agency, inn, packageName, quantity, category, partnerType]);
    instrumentSheet.getRange(firstRow, COLK, numRows, 7).setValues(updateValuesKQ);

    const updateValuesT = rowsToUpdate.map(() => [bookingActivityType]);
    instrumentSheet.getRange(firstRow, COLT, numRows, 1).setValues(updateValuesT);

    if (generatedHash) {
      const updateValuesHash = rowsToUpdate.map(() => [generatedHash]);
      instrumentSheet.getRange(firstRow, COLS, numRows, 1).setValues(updateValuesHash);
    }

    let totalAmount = 0;
    const amounts = [];

    // Обнуление суммы для способа оплаты "Подарок"
    if (bookingActivityType === "Подарок") {
      const zeroValues = rowsToUpdate.map(() => [0]);
      instrumentSheet.getRange(firstRow, COLX, numRows, 1).setValues(zeroValues);
      
      for (let i = 0; i < rowsToUpdate.length; i++) {
        amounts.push(0);
      }
    } else {
      for (let i = 0; i < rowsToUpdate.length; i++) {
        const rowNum = rowsToUpdate[i];
        const cellValue = instrumentSheet.getRange(rowNum, COLX).getValue();
        let amount = 0;
        if (typeof cellValue === 'number') {
          amount = cellValue;
        } else if (typeof cellValue === 'string' && cellValue.trim() !== '') {
          const cleanValue = cellValue.replace(/\s/g, '').replace(/,/g, '.');
          const parsed = parseFloat(cleanValue);
          if (!isNaN(parsed)) amount = parsed;
        }
        amounts.push(amount);
        totalAmount += amount;
      }
    }

    const details = [];
    for (let i = 0; i < rowsToUpdate.length; i++) {
      const rowNum = rowsToUpdate[i];
      const rowDate = statusValues[rowNum - 1][5];
      details.push({
        row: rowNum,
        instrument: instrumentName,
        bookingDate: (rowDate instanceof Date) ? rowDate.toISOString() : null,
        bookingStatus: bookingStatus,
        manager: manager,
        amount: amounts[i] || 0,
        hash: generatedHash
      });
    }

    return {
      success: true,
      processedRows: rowsToUpdate.length,
      details: details,
      totalAmount: totalAmount
    };
  } catch (error) {
    return { success: false, error: error.toString(), details: [], totalAmount: 0, processedRows: 0 };
  }
}

/**
 * Проверяет, нужно ли обновлять строку
 * @param {number} targetRow - номер строки (1-based)
 * @param {Array} cachedStatusValues - кэш статусов
 * @param {string} bookingStatus - новый статус бронирования
 * @returns {boolean} true если нужно обновить
 */
function shouldUpdate(targetRow, cachedStatusValues, bookingStatus) {
  try {
    // targetRow - это 1-based индекс
    // cachedStatusValues - это массив, где индекс 0 = строка 1
    const cacheIndex = targetRow - 1;
    
    if (cacheIndex < 0 || cacheIndex >= cachedStatusValues.length) {
      console.log(`shouldUpdate: индекс ${cacheIndex} вне диапазона кэша (0-${cachedStatusValues.length - 1})`);
      return true; // Если данных в кэше нет, разрешаем обновление
    }
    
    const rowData = cachedStatusValues[cacheIndex];
    
    if (!rowData || !Array.isArray(rowData) || rowData.length < 2) {
      console.log(`shouldUpdate: некорректные данные в кэше для строки ${targetRow}`);
      return true;
    }
    
    // Столбец G (индекс 1 в кэше, т.к. кэш начинается с F=0)
    const currentStatus = String(rowData[1] || '').trim();
    
    console.log(`shouldUpdate: строка ${targetRow}, текущий статус="${currentStatus}", новый статус="${bookingStatus}"`);
    
    // Если текущий статус "Доступно" или пустой - разрешаем обновление
    if (!currentStatus || currentStatus === 'Доступно' || currentStatus === '') {
      console.log(`shouldUpdate: статус "Доступно" или пустой -> разрешено обновление`);
      return true;
    }
    
    // Если статус уже установлен и совпадает с новым - пропускаем
    if (currentStatus === bookingStatus) {
      console.log(`shouldUpdate: статус уже установлен в "${bookingStatus}" -> пропускаем`);
      return false;
    }
    
    // Если статус установлен, но отличается от нового
    console.log(`shouldUpdate: ВНИМАНИЕ! Попытка перезаписать "${currentStatus}" на "${bookingStatus}"`);
    return false; // Не перезаписываем существующее бронирование
    
  } catch (error) {
    console.error(`shouldUpdate: ошибка проверки для строки ${targetRow}:`, error);
    return true; // В случае ошибки разрешаем обновление
  }
}




function handleMonthlyBooking(
  sheetCache, bookingMonth, bookingStatus, manager, inn, brand,
  packageName, agency, instrumentName, quantity, category,
  partnerType, bookingActivityType, commercialManager, generatedHash
) {
  var targetSheet = sheetCache.sheet;
  var cachedStatusValues = sheetCache.statusValues;
  var result = { success: true, processedRows: 0, details: [] };

  if (!cachedStatusValues || !Array.isArray(cachedStatusValues)) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: null, amount: null, error: "Нет закэшированных данных." });
    return result;
  }

  var targetRow = -1;
  for (var i = 0; i < cachedStatusValues.length; i++) {
    var cellValueMonth = cachedStatusValues[i][5];
    if (cellValueMonth) {
      var sheetMonthStr = cellValueMonth.toString().trim().toLowerCase();
      var inputMonthStr = bookingMonth.toString().trim().toLowerCase();
      if (sheetMonthStr === inputMonthStr) {
        targetRow = i + 1;
        break;
      }
    }
  }

  if (targetRow === -1) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: null, amount: null, error: "Указанный месяц не найден." });
    return result;
  }

  var currentStatus = cachedStatusValues[targetRow - 1][6];
  if (currentStatus && currentStatus.toString().trim() !== "Доступно") {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: targetRow, amount: null, error: "Статус: " + currentStatus });
    return result;
  }

  try {
    var updateRangeGHI = targetSheet.getRange(targetRow, 7, 1, 3);
    var updateValuesGHI = [[bookingStatus, manager, commercialManager]];
    
    var updateRangeKQ = targetSheet.getRange(targetRow, 11, 1, 7);
    var updateValuesKQ = [[brand, agency, inn, packageName, quantity, category, partnerType]];
    
    var updateRangeT = targetSheet.getRange(targetRow, 20);
    var updateValuesT = [[bookingActivityType]];

    updateRangeGHI.setValues(updateValuesGHI);
    updateRangeKQ.setValues(updateValuesKQ);
    updateRangeT.setValues(updateValuesT);

    if (generatedHash) {
      targetSheet.getRange(targetRow, 19, 1, 1).setValue(generatedHash);
    }

    result.processedRows = 1;
    let amount = 0;

    // Обнуление суммы для способа оплаты "Подарок"
    if (bookingActivityType === "Подарок") {
      targetSheet.getRange(targetRow, 24).setValue(0);
      amount = 0;
    } else {
      var cellValue = targetSheet.getRange(targetRow, 24).getValue();
      if (typeof cellValue === 'number') {
        amount = cellValue;
      } else if (typeof cellValue === 'string' && cellValue.trim() !== '') {
        var cleanValue = cellValue.replace(/\s/g, '').replace(/,/g, '.');
        var parsed = parseFloat(cleanValue);
        if (!isNaN(parsed)) amount = parsed;
      }
    }

    result.totalAmount = amount;
    result.details.push({
      instrument: instrumentName,
      row: targetRow,
      amount: amount,
      hash: generatedHash,
      error: null
    });

  } catch (updateError) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: targetRow, amount: null, error: updateError.toString() });
  }

  return result;
}

function handleFourWeeklyBooking(
  sheetCache, bookingDate, bookingStatus, manager, inn, brand,
  packageName, agencyName, instrumentName, quantity, category,
  partnerType, bookingActivityType, commercialManager, generatedHash
) {
  var targetSheet = sheetCache.sheet;
  var cachedStatusValues = sheetCache.statusValues;
  var result = { success: true, processedRows: 0, details: [] };

  if (!cachedStatusValues || !Array.isArray(cachedStatusValues)) {
    result.success = false;
    result.details.push({ instrument: instrumentName, error: "Нет закэшированных данных." });
    return result;
  }

  var dateRowIndex = -1;
  if (bookingDate instanceof Date && !isNaN(bookingDate.getTime())) {
    var bookingDateMs = bookingDate.getTime();
    for (let i = 0; i < cachedStatusValues.length; i++) {
      const cellValue = cachedStatusValues[i][5];
      if (cellValue instanceof Date) {
        try {
          const originalCellValueMs = cellValue.getTime();
          const cellDateForComparison = new Date(originalCellValueMs);
          cellDateForComparison.setUTCHours(0, 0, 0, 0);
          if (cellDateForComparison.getTime() === bookingDateMs) {
            dateRowIndex = i;
            break;
          }
        } catch (e) {}
      }
    }
  }

  if (dateRowIndex === -1) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: null, amount: null, error: "Указанная дата не найдена." });
    return result;
  }

  var startTargetRow = dateRowIndex + 1;
  var rowsToUpdateData = [];
  var rowsCheckedCount = 0;

  for (var day = 0; day < 28; day++) {
    var currentRow = startTargetRow + day;
    rowsCheckedCount++;
    if (shouldUpdate(currentRow, cachedStatusValues, bookingStatus)) {
      rowsToUpdateData.push({
        row: currentRow,
        valuesGtoI: [[bookingStatus, manager, commercialManager]],
        valuesKtoQ: [[brand, agencyName, inn, packageName, quantity, category, partnerType]]
      });
    } else {
      if (currentRow > cachedStatusValues.length) break;
    }
  }

  if (rowsToUpdateData.length === 0) {
    result.success = false;
    result.details.push({ instrument: instrumentName, error: "Нет свободных строк для бронирования." });
    return result;
  }

  var isConsecutive = true;
  for (var k = 0; k < rowsToUpdateData.length - 1; k++) {
    if (rowsToUpdateData[k + 1].row !== rowsToUpdateData[k].row + 1) {
      isConsecutive = false;
      break;
    }
  }

  try {
    if (isConsecutive) {
      var firstRow = rowsToUpdateData[0].row;
      var numRows = rowsToUpdateData.length;
      
      var valuesArray1 = rowsToUpdateData.map(item => item.valuesGtoI[0]);
      var valuesArray2 = rowsToUpdateData.map(item => item.valuesKtoQ[0]);
      var valuesArrayT = rowsToUpdateData.map(() => [bookingActivityType]);
      var valuesArrayS = generatedHash ? rowsToUpdateData.map(() => [generatedHash]) : null;

      targetSheet.getRange(firstRow, 7, numRows, 3).setValues(valuesArray1);
      targetSheet.getRange(firstRow, 11, numRows, 7).setValues(valuesArray2);
      targetSheet.getRange(firstRow, 20, numRows, 1).setValues(valuesArrayT);
      
      if (valuesArrayS) {
        targetSheet.getRange(firstRow, 19, numRows, 1).setValues(valuesArrayS);
      }

      // Обнуление суммы для способа оплаты "Подарок"
      if (bookingActivityType === "Подарок") {
        const zeroValues = rowsToUpdateData.map(() => [0]);
        targetSheet.getRange(firstRow, 24, numRows, 1).setValues(zeroValues);
      }
    } else {
      rowsToUpdateData.forEach(function(item) {
        targetSheet.getRange(item.row, 7, 1, 3).setValues(item.valuesGtoI);
        targetSheet.getRange(item.row, 11, 1, 7).setValues(item.valuesKtoQ);
        targetSheet.getRange(item.row, 20).setValue(bookingActivityType);
        if (generatedHash) {
          targetSheet.getRange(item.row, 19).setValue(generatedHash);
        }
        if (bookingActivityType === "Подарок") {
          targetSheet.getRange(item.row, 24).setValue(0);
        }
      });
    }

    let totalAmount = 0;
    rowsToUpdateData.forEach(function(item) {
      var updatedRow = item.row;
      result.processedRows++;
      
      let amount = 0;
      if (bookingActivityType !== "Подарок") {
        var cellValue = targetSheet.getRange(updatedRow, 24).getValue();
        if (typeof cellValue === 'number') {
          amount = cellValue;
        } else if (typeof cellValue === 'string' && cellValue.trim() !== '') {
          var cleanValue = cellValue.replace(/\s/g, '').replace(/,/g, '.');
          var parsed = parseFloat(cleanValue);
          if (!isNaN(parsed)) amount = parsed;
        }
      }
      
      totalAmount += amount;
      result.details.push({
        instrument: instrumentName,
        row: updatedRow,
        amount: amount,
        hash: generatedHash,
        error: null
      });
    });

    result.totalAmount = totalAmount;

  } catch (updateError) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: startTargetRow, amount: null, error: updateError.toString() });
  }

  return result;
}

function handleFiveWeeklyBooking(
  sheetCache, bookingDate, bookingStatus, manager, inn, brand,
  packageName, agencyName, instrumentName, quantity, category,
  partnerType, bookingActivityType, commercialManager, generatedHash
) {
  var targetSheet = sheetCache.sheet;
  var cachedStatusValues = sheetCache.statusValues;
  var result = { success: true, processedRows: 0, details: [] };

  if (!cachedStatusValues || !Array.isArray(cachedStatusValues)) {
    result.success = false;
    result.details.push({ instrument: instrumentName, error: "Нет закэшированных данных." });
    return result;
  }

  var dateRowIndex = -1;
  if (bookingDate instanceof Date && !isNaN(bookingDate.getTime())) {
    var bookingDateMs = bookingDate.getTime();
    for (let i = 0; i < cachedStatusValues.length; i++) {
      const cellValue = cachedStatusValues[i][5];
      if (cellValue instanceof Date) {
        try {
          const originalCellValueMs = cellValue.getTime();
          const cellDateForComparison = new Date(originalCellValueMs);
          cellDateForComparison.setUTCHours(0, 0, 0, 0);
          if (cellDateForComparison.getTime() === bookingDateMs) {
            dateRowIndex = i;
            break;
          }
        } catch (e) {}
      }
    }
  }

  if (dateRowIndex === -1) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: null, amount: null, error: "Указанная дата не найдена." });
    return result;
  }

  var startTargetRow = dateRowIndex + 1;
  var rowsToUpdateData = [];
  var rowsCheckedCount = 0;

  for (var day = 0; day < 35; day++) {
    var currentRow = startTargetRow + day;
    rowsCheckedCount++;
    if (shouldUpdate(currentRow, cachedStatusValues, bookingStatus)) {
      rowsToUpdateData.push({
        row: currentRow,
        valuesGtoI: [[bookingStatus, manager, commercialManager]],
        valuesKtoQ: [[brand, agencyName, inn, packageName, quantity, category, partnerType]]
      });
    } else {
      if (currentRow > cachedStatusValues.length) break;
    }
  }

  if (rowsToUpdateData.length === 0) {
    result.success = false;
    result.details.push({ instrument: instrumentName, error: "Нет свободных строк для бронирования." });
    return result;
  }

  var isConsecutive = true;
  for (var k = 0; k < rowsToUpdateData.length - 1; k++) {
    if (rowsToUpdateData[k + 1].row !== rowsToUpdateData[k].row + 1) {
      isConsecutive = false;
      break;
    }
  }

  try {
    if (isConsecutive) {
      var firstRow = rowsToUpdateData[0].row;
      var numRows = rowsToUpdateData.length;
      
      var valuesArray1 = rowsToUpdateData.map(item => item.valuesGtoI[0]);
      var valuesArray2 = rowsToUpdateData.map(item => item.valuesKtoQ[0]);
      var valuesArrayT = rowsToUpdateData.map(() => [bookingActivityType]);
      var valuesArrayS = generatedHash ? rowsToUpdateData.map(() => [generatedHash]) : null;

      targetSheet.getRange(firstRow, 7, numRows, 3).setValues(valuesArray1);
      targetSheet.getRange(firstRow, 11, numRows, 7).setValues(valuesArray2);
      targetSheet.getRange(firstRow, 20, numRows, 1).setValues(valuesArrayT);
      
      if (valuesArrayS) {
        targetSheet.getRange(firstRow, 19, numRows, 1).setValues(valuesArrayS);
      }

      // Обнуление суммы для способа оплаты "Подарок"
      if (bookingActivityType === "Подарок") {
        const zeroValues = rowsToUpdateData.map(() => [0]);
        targetSheet.getRange(firstRow, 24, numRows, 1).setValues(zeroValues);
      }
    } else {
      rowsToUpdateData.forEach(function(item) {
        targetSheet.getRange(item.row, 7, 1, 3).setValues(item.valuesGtoI);
        targetSheet.getRange(item.row, 11, 1, 7).setValues(item.valuesKtoQ);
        targetSheet.getRange(item.row, 20).setValue(bookingActivityType);
        if (generatedHash) {
          targetSheet.getRange(item.row, 19).setValue(generatedHash);
        }
        if (bookingActivityType === "Подарок") {
          targetSheet.getRange(item.row, 24).setValue(0);
        }
      });
    }

    let totalAmount = 0;
    rowsToUpdateData.forEach(function(item) {
      var updatedRow = item.row;
      result.processedRows++;
      
      let amount = 0;
      if (bookingActivityType !== "Подарок") {
        var cellValue = targetSheet.getRange(updatedRow, 24).getValue();
        if (typeof cellValue === 'number') {
          amount = cellValue;
        } else if (typeof cellValue === 'string' && cellValue.trim() !== '') {
          var cleanValue = cellValue.replace(/\s/g, '').replace(/,/g, '.');
          var parsed = parseFloat(cleanValue);
          if (!isNaN(parsed)) amount = parsed;
        }
      }
      
      totalAmount += amount;
      result.details.push({
        instrument: instrumentName,
        row: updatedRow,
        amount: amount,
        hash: generatedHash,
        error: null
      });
    });

    result.totalAmount = totalAmount;

  } catch (updateError) {
    result.success = false;
    result.details.push({ instrument: instrumentName, row: startTargetRow, amount: null, error: updateError.toString() });
  }

  return result;
}

// ===== ГЛАВНАЯ ФУНКЦИЯ ОБРАБОТКИ ДАННЫХ =====

/**
 * Обрабатывает данные бронирования из формы
 */
function processBookingDataOnly(formData) {
  console.log('Начало обработки данных бронирования');
  console.log('=== ПОЛНЫЕ ДАННЫЕ ФОРМЫ ===');
  console.log(JSON.stringify(formData, null, 2));
  console.log('=== КОНЕЦ ДАННЫХ ===');

  try {
    const commonData = formData.commonData;
    const instrumentsData = formData.instrumentsData;

    if (!instrumentsData || instrumentsData.length === 0) {
      return { success: false, error: 'Список инструментов пуст', details: [], instrumentsSummary: [], totalAmount: 0 };
    }

    const allDetails = [];
    let hasErrors = false;
    const instrumentsSummary = [];
    let totalAmount = 0;
    const cache = new Map();

    for (let i = 0; i < instrumentsData.length; i++) {
      const inst = instrumentsData[i];
      console.log('Обработка инструмента: ' + inst.instrument);
      console.log('inst.bookingType: ' + JSON.stringify(inst.bookingType));

      let bookingStatus = inst.bookingType;
      let sheetCache;

      try {
        const instrumentSheet = getInstrumentSheetFromExternalTable(inst.instrument, cache, commonData.bookingYear);
        if (!instrumentSheet) {
          console.error('Не найден лист для инструмента: ' + inst.instrument);
          allDetails.push({ rowIndex: -1, instrument: inst.instrument, error: `Инструмент не найден в конфигурации: ${inst.instrument}` });
          hasErrors = true;
          continue;
        }

        console.log(`✓ Инструмент '${inst.instrument}' загружен`);

        const lastRow = instrumentSheet.getLastRow();
        const statusValues = instrumentSheet.getRange(1, 1, lastRow, 7).getValues();
        console.log(`Кэш загружен: ${lastRow} строк, 7 столбцов`);

        sheetCache = { sheet: instrumentSheet, statusValues: statusValues, instrument: inst.instrument };
        console.log(`✓ Инструмент ${inst.instrument} закэширован`);

      } catch (cacheError) {
        console.error('Ошибка загрузки инструмента ' + inst.instrument + ': ', cacheError);
        allDetails.push({ rowIndex: -1, instrument: inst.instrument, error: `Ошибка загрузки инструмента: ${cacheError.toString()}` });
        hasErrors = true;
        continue;
      }

      console.log('Используемый статус: ' + JSON.stringify(bookingStatus));

      let bookingDate = null;
      if (inst.startDate) {
        bookingDate = parseDateFromString(inst.startDate);
        console.log('Дата распознана: ' + (bookingDate ? bookingDate.toISOString() : null));
      }

      try {
        const result = callAppropriateHandler(
          inst.bookingFormat,
          inst.instrument,
          bookingDate,
          inst.bookingMonth,
          bookingStatus,
          commonData.manager,
          commonData.inn,
          commonData.brand,
          inst.package,
          commonData.agency,
          inst.quantity,
          commonData.category,
          commonData.partnerType,
          sheetCache,
          inst.type,
          commonData.commercialManager
        );

        console.log('Результат обработчика получен');
        console.log('result.success: ' + (result ? result.success : null));
        console.log('result.details: ' + (result && result.details ? result.details.length : null));
        console.log('result.totalAmount: ' + (result && result.totalAmount !== undefined ? result.totalAmount : undefined));

        // ✅ ЗДЕСЬ ДОБАВЛЕНО СОХРАНЕНИЕ ОБНОВЛЕНИЯ В ОЧЕРЕДЬ
        if (result && result.success) {
          console.log(`Успешно обработан инструмент ${inst.instrument}, отправляем в Техлист...`);
          markSourceAsUpdated_(inst.instrument, commonData.bookingYear);
        }
        // ✅ КОНЕЦ ВСТАВКИ

        if (result && result.details) {
          allDetails.push(...result.details);
          console.log('Добавлено деталей: ' + result.details.length);
        }

        if (!result || !result.success) {
          hasErrors = true;
          const errMsg = result ? result.error : 'Неизвестная ошибка обработчика';
          console.log('Обработка завершилась с ошибкой: ' + errMsg);
        }

        if (result && result.totalAmount !== undefined && result.totalAmount !== null) {
          console.log('Сбор суммы: ' + result.totalAmount + ' ₽');
          instrumentsSummary.push({ instrument: inst.instrument, amount: result.totalAmount, rows: result.processedRows || 0 });
          totalAmount += result.totalAmount;
        } else {
          console.log('Сбор суммы: 0 ₽');
          instrumentsSummary.push({ instrument: inst.instrument, amount: 0, rows: 0 });
        }

      } catch (error) {
        console.error('Ошибка обработки инструмента ' + inst.instrument + ': ', error);
        console.error('Stack:', error.stack);
        allDetails.push({ rowIndex: -1, instrument: inst.instrument, error: error.toString() });
        hasErrors = true;
      }
    }

    console.log('Обработка бронирования завершена');
    console.log('Всего деталей: ' + allDetails.length);
    console.log('Всего инструментов с суммами: ' + instrumentsSummary.length);
    console.log('Общая сумма: ' + totalAmount + ' ₽');

    // Собираем читаемое сообщение об ошибках для передачи наверх
    const errorMessages = hasErrors
      ? allDetails
        .filter(d => d.error)
        .map(d => `• ${d.instrument}: ${d.error}`)
        .join('\n')
      : null;

    return {
      success: !hasErrors,
      error: errorMessages,
      details: allDetails,
      instrumentsSummary: instrumentsSummary,
      totalAmount: totalAmount
    };

  } catch (error) {
    console.error('processBookingDataOnly КРИТИЧЕСКАЯ ОШИБКА: ', error);
    console.error('Stack:', error.stack);
    throw error;
  }
}

// Функцию markSourceAsUpdated_ нужно поместить в этот же файл скрипта (внизу, вне других функций)
function markSourceAsUpdated_(instrumentName, bookingYear) {
  try {
    // Определяем, откуда брать конфиг
    const config = bookingYear === '2026' ? INSTRUMENTS_CONFIG_2026 : INSTRUMENTS_CONFIG_2025;
    const instrumentConfig = config[instrumentName];
    
    if (!instrumentConfig) {
      console.log('Конфиг для инструмента ' + instrumentName + ' не найден.');
      return;
    }
    
    const spreadsheetId = instrumentConfig.spreadsheetId;
    const sheetName = instrumentConfig.sheetName;
    
    // Таблица с очередью
    const queueSsId = 'SPREADSHEET_ID_22';
    const queueSheetName = 'Техлист';
    
    const queueSs = SpreadsheetApp.openById(queueSsId);
    let queueSheet = queueSs.getSheetByName(queueSheetName);
    
    // Создаем лист, если его вдруг нет
    if (!queueSheet) {
      queueSheet = queueSs.insertSheet(queueSheetName);
      queueSheet.appendRow(['Дата', 'ID Таблицы', 'Название листа', 'Статус']);
    }
    
    // Добавляем запись в очередь со статусом pending
    queueSheet.appendRow([new Date(), spreadsheetId, sheetName, 'pending']);
    console.log('Добавлено в очередь обновления: ' + sheetName);
    
  } catch (e) {
    console.log('Ошибка при добавлении в очередь: ' + e.message);
  }
}








function prepareAnswersData(formData, dsUrl) {
  const timestamp = new Date();
  const data = [];
  
  formData.instruments.forEach((inst, index) => {
    const row = [
      timestamp,
      inst.instrument,
      inst.bookingFormat || '',
      inst.bookingMonth || '',
      inst.startDate || '',
      formData.manager,
      formData.inn,
      formData.brand,
      inst.package || '',
      formData.agency,
      formData.category,
      formData.partnerType,
      inst.quantity || '',
      inst.bookingType || '',
      inst.type || '',
      formData.bookingYear || '2026',
      formData.paymentMethod || '',
      formData.commercialManager || '',
      dsUrl || ''
    ];
    data.push(row);
  });
  
  return data;
}

function getCachedStatusValues(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    if (lastRow < 1) return [];
    
    // Столбцы F-I (6-9): статусы бронирования
    return sheet.getRange(1, 6, lastRow, 4).getValues();
  } catch (e) {
    console.error('Ошибка кэширования статусов:', e);
    return [];
  }
}



// Новая вспомогательная функция
function handleInstrumentBooking(inst, formData, config, bookingYear) {
  try {
    // Открываем таблицу инструмента
    const ss = SpreadsheetApp.openById(config.spreadsheetId);
    const sheet = ss.getSheetByName(config.sheetName);
    
    if (!sheet) {
      console.log(`Лист не найден: ${config.sheetName}`);
      return null;
    }
    
    // Подготавливаем кэш
    const sheetCache = {
      sheet: targetSheet,
      statusValues: statusValues,
      instrument: inst.instrument  // ✅ ДОБАВЛЕНО!
    };
    
    // Определяем формат бронирования
    const bookingFormat = inst.bookingFormat || 'Недельный';
    
    // Парсим дату
    let bookingDate = null;
    if (inst.startDate) {
      bookingDate = parseDateFromString(inst.startDate);
    }
    
    // ВОТ ПРАВИЛЬНЫЙ ВЫЗОВ callAppropriateHandler
    const result = callAppropriateHandler(
      bookingFormat,                    // ← СТРОКА, не объект!
      inst.instrument,
      bookingDate,
      inst.bookingMonth || '',
      inst.bookingType || '',
      formData.manager,
      formData.inn,
      formData.brand,
      inst.package || '',
      formData.agency,
      inst.quantity || null,
      formData.category,
      formData.partnerType,
      sheetCache,
      inst.type || '',
      formData.commercialManager || ''
    );
    
    return result;
    
  } catch (error) {
    console.error(`Ошибка обработки инструмента ${inst.instrument}:`, error);
    return {
      success: false,
      details: [{
        instrument: inst.instrument,
        error: error.toString()
      }]
    };
  }
}


// ===== ФУНКЦИИ СОЗДАНИЯ ЗАЯВКИ И МАРКИРОВКИ =====

/**
 * Фильтрует инструменты для шаблона заявки
 */
function filterInstrumentsForTemplate(instruments) {
  return instruments.filter(inst => {
    const excluded = ['PUSH', 'SMM', 'Листовки в ПВЗ'];
    const renamed = renameInstrument(inst.instrument);
    return !excluded.some(ex => renamed.includes(ex));
  });
}



// ===== ГЛАВНАЯ ФУНКЦИЯ ОТПРАВКИ =====

/**
 * Основная функция обработки множественных бронирований
 * Вызывается напрямую из формы
 */

// ============================================
// ГЛАВНАЯ ФУНКЦИЯ - ЗАПУСКАЕТ ПРОЦЕСС
// ============================================
function startBookingProcess(rawInputData) {
  console.log("=== НАЧАЛО ПРОЦЕССА БРОНИРОВАНИЯ ===");
  
  // Валидация данных
  if (!rawInputData || !rawInputData.instrumentsData || !rawInputData.commonData) {
    return {
      success: false,
      error: "Некорректные входные данные",
      step: "validation"
    };
  }
  
  // Сохраняем данные во временное хранилище для последующих шагов
  const cache = CacheService.getUserCache();
  cache.put('bookingData', JSON.stringify(rawInputData), 600); // 10 минут
  
  return {
    success: true,
    message: "Процесс инициализирован",
    totalSteps: 5,
    data: rawInputData
  };
}

// ============================================
// ШАГ 1: ОБРАБОТКА БРОНИРОВАНИЯ
// ============================================
function step1_ProcessBooking() {
console.log('ШАГ 1: Обработка бронирования');
  try {
    const cache = CacheService.getUserCache();
    const rawInputData = JSON.parse(cache.get('bookingData'));
    if (!rawInputData) throw new Error('Данные формы не найдены в кэше');

    const bookingResult = processBookingDataOnly(rawInputData);

    if (!bookingResult.success) {
      // Формируем понятное сообщение из деталей, если поле error почему-то пустое
      const errorText = bookingResult.error
        || (bookingResult.details || [])
            .filter(d => d.error)
            .map(d => `• ${d.instrument}: ${d.error}`)
            .join('\n')
        || 'Неизвестная ошибка при обработке бронирования';

      console.error('Ошибка на шаге 1:\n' + errorText);

      return {
        success: false,
        step: 1,
        stepName: 'Обработка бронирования',
        error: errorText,
        totalAmount: 0,
        instruments: []
      };
    }

    cache.put('bookingResult', JSON.stringify(bookingResult), 600);

    return {
      success: true,
      step: 1,
      stepName: 'Обработка бронирования',
      message: `Обработано позиций: ${bookingResult.details ? bookingResult.details.length : 0}`,
      details: bookingResult.details,
      totalAmount: bookingResult.totalAmount || 0,
      instruments: bookingResult.instrumentsSummary
    };

  } catch (error) {
    console.error('Ошибка на шаге 1:', error);
    return {
      success: false,
      step: 1,
      stepName: 'Обработка бронирования',
      error: error.message || error.toString(),
      totalAmount: 0,
      instruments: []
    };
  }
}


function step2_WritePlacements() {
  console.log('--- Шаг 2: Запись в сводную таблицу (Placements) ---');
  try {
    const cache = CacheService.getUserCache();
    const bookingResultJson = cache.get('bookingResult');
    const rawInputDataJson = cache.get('bookingData');

    if (!bookingResultJson || !rawInputDataJson) {
      throw new Error('Данные кэша устарели или отсутствуют. Начните бронирование заново.');
    }

    const bookingResult = JSON.parse(bookingResultJson);
    const rawInputData = JSON.parse(rawInputDataJson);

    // Вызываем обновленную функцию writeToPlacements, передавая детали
    const result = writeToPlacements(
      bookingResult.details, 
      rawInputData.commonData, 
      rawInputData.instrumentsData
    );

    if (!result.success) {
      throw new Error(result.error);
    }

    // Считаем уникальные инструменты
    const uniqueInstruments = new Set();
    if (bookingResult.details && bookingResult.details.length > 0) {
      bookingResult.details.forEach(detail => {
        if (detail.instrument) uniqueInstruments.add(detail.instrument);
      });
    }

    return { 
      success: true, 
      step: 2, 
      stepName: 'Запись в сводную', 
      message: `Успешно (${uniqueInstruments.size} инстр.)` 
    };
  } catch (error) {
    console.error('Ошибка Шаг 2:', error);
    return { success: false, step: 2, stepName: 'Запись в сводную', error: error.toString() };
  }
}



// ============================================
// ШАГ 3: ЗАПИСЬ В ТАБЛИЦУ "ОТВЕТЫ НА ФОРМУ"
// ============================================
function step3_WriteAnswers() {
  console.log('ШАГ 3: Запись в таблицу Ответов');
  try {
    const cache = CacheService.getUserCache();
    const rawInputData = JSON.parse(cache.get('bookingData'));
    if (!rawInputData) throw new Error('Данные бронирования не найдены в кэше');

    // Достаём instrumentsSummary из результата шага 1
    // Порядок элементов в instrumentsSummary совпадает с порядком в instrumentsData
    const bookingResultJson = cache.get('bookingResult');
    const instrumentsSummary = bookingResultJson
      ? (JSON.parse(bookingResultJson).instrumentsSummary || [])
      : [];

    writeToAnswersSheet(rawInputData.instrumentsData, rawInputData.commonData, instrumentsSummary);

    cache.removeAll(['bookingData', 'bookingResult']);

    return {
      success: true,
      step: 3,
      stepName: 'Запись в таблицу Ответов',
      message: 'История бронирования сохранена'
    };
  } catch (error) {
    console.error('Ошибка на шаге 3:', error);
    return {
      success: false,
      step: 3,
      stepName: 'Запись в таблицу Ответов',
      error: error.toString()
    };
  }
}

// ============================================
// ШАГ 4: СОЗДАНИЕ ДС
// ============================================
function step4_CreateDS() {
  console.log("ШАГ 4: Создание ДС");
  
  try {
    const cache = CacheService.getUserCache();
    const rawInputData = JSON.parse(cache.get('bookingData'));
    
    if (!rawInputData) {
      throw new Error("Данные бронирования не найдены");
    }
    
    const bookedInstruments = rawInputData.instrumentsData.filter(
      inst => inst.bookingType === "Забронировано"
    );
    
    const dsResult = createAndFillDS(bookedInstruments, rawInputData.commonData);
    
    // Сохраняем результат для следующего шага
    cache.put('dsResult', JSON.stringify(dsResult), 600);
    
    return {
      success: true,
      step: 4,
      stepName: "Создание ДС",
      message: `Создано листов: ${dsResult.sheetsUrls.length}`,
      // ✅ ВОЗВРАЩАЕМ ССЫЛКИ
      links: dsResult.sheetsUrls,
      sheetsCount: dsResult.sheetsUrls.length
    };
    
  } catch (error) {
    console.error("Ошибка на шаге 4:", error);
    return {
      success: false,
      step: 4,
      stepName: "Создание ДС",
      error: error.toString()
    };
  }
}


// ============================================
// ШАГ 5: СОЗДАНИЕ МАРКИРОВКИ
// ============================================
function step5_CreateMarking() {
  console.log("ШАГ 5: Создание маркировки");
  
  try {
    const cache = CacheService.getUserCache();
    const rawInputData = JSON.parse(cache.get('bookingData'));
    const dsResult = JSON.parse(cache.get('dsResult'));
    
    if (!rawInputData || !dsResult) {
      throw new Error("Данные не найдены в кэше");
    }
    
    const bookedInstruments = rawInputData.instrumentsData.filter(
      inst => inst.bookingType === "Забронировано"
    );
    
    const instrumentsForMarking = bookedInstruments.filter(
      inst => !EXCLUDED_FROM_MARKING.has(inst.instrument)
    );
    
    let markingUrl = null;
    
    if (instrumentsForMarking.length > 0) {
      const markingResult = createFilledMarking(
        rawInputData.commonData, 
        instrumentsForMarking, 
        dsResult.totalAmount
      );
      
      if (markingResult.success) {
        markingUrl = markingResult.url;
      }
    }
    
    // Очищаем кэш
    cache.removeAll(['bookingData', 'bookingResult', 'dsResult']);
    
    return {
      success: true,
      step: 5,
      stepName: "Создание маркировки",
      message: markingUrl ? "Маркировка создана" : "Маркировка не требуется",
      // ✅ ВОЗВРАЩАЕМ URL
      url: markingUrl
    };
    
  } catch (error) {
    console.error("Ошибка на шаге 5:", error);
    return {
      success: false,
      step: 5,
      stepName: "Создание маркировки",
      error: error.toString()
    };
  }
}





// ===== WEB APP ФУНКЦИИ =====

/**
 * Функция для отображения HTML формы
 */
function doGet(e) {
  const action = e.parameter.action;

  // ← ДОБАВИТЬ ЭТО:
  if (action === 'cancel') {
    return HtmlService.createHtmlOutputFromFile('cancel_form')
      .setTitle('Отмена бронирования')
      .setWidth(560)
      .setHeight(680)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (action === 'progress') {
    return HtmlService.createHtmlOutputFromFile('progress')
      .setTitle('Прогресс бронирования')
      .setWidth(700)
      .setHeight(900)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // существующий код для основной формы остаётся без изменений:
  return HtmlService.createHtmlOutputFromFile('form')
    .setTitle('Форма бронирования')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}




function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

/**
 * Функция для получения данных формы (справочников, списков и т.д.)
 */
function getFormData() {
  const allInstruments = Object.keys(INSTRUMENTS_CONFIG_2026).sort();
  
  // Список агентств
  const agencies = [
    'Агентство 1, 0000000000', 'Агентство 2, 0000000000',
    'Агентство 3, 0000000000', 'Агентство 4, 0000000000',
    'Агентство 5, 0000000000', 'Агентство 6, 0000000000',
    'Агентство 7, 0000000000', 'Агентство 8, 0000000000',
    'Агентство 9, 0000000000', 'Агентство 10, 0000000000'
  ];

  const packages = [
      'Лайт', 'Оптимум', 'Эксперт', 'Максимум', 'Магнит Маркет х Доставка',
      'Пакет нативный «Охват, знание и конверсия» х Магнит Маркет',
      'Максимальный шанс Ультра', 'Максимальный шанс Про', 'Оптимальный шанс Ультра',
      'Оптимальный шанс Про', 'Базовый шанс Ультра', 'Базовый шанс Про',
      'Магнит продаж L', 'Магнит продаж M', 'Магнит продаж S',
      'Точка притяжения L', 'Точка притяжения M', 'Точка притяжения S',
      'Новогодний Магнит Продаж', 'Выбор 2Х', 'Выбор 3Х', 'Выбор 4Х', 'К лету', 'К лету - СОЛО', 'Летняя полка', 'Скидкотряс - индивидуальный формат', 'Сезонная распродажа'
    ];
  
  
  // Список категорий
  const categories = [
    'Автотовары',
'Аксессуары',
'Бытовая техника',
'Бытовая химия и личная гигиена',
'Дача, сад и огород',
'Детские товары',
'Здоровье',
'Зоотовары',
'Канцтовары',
'Книги',
'Красота',
'Обувь',
'Одежда',
'Продукты питания',
'Спорт и отдых',
'Строительство и ремонт',
'Товары для взрослых',
'Товары для дома',
'Хобби и творчество',
'Электроника'
  ];
  
  return {
    instruments: allInstruments,
    agencies: agencies,
    categories: categories,
    packages: packages
  };
}

/**
 * Возвращает данные для заполнения формы отмены: список менеджеров и инструментов.
 * Инструменты берём из обеих конфигураций (2025 и 2026).
 */
function getCancelFormData() {
  const managers = [
    'Менеджер 1',
    'Менеджер 2',
    'Менеджер 3',
    'Менеджер 4',
    'Менеджер 5',
    'Менеджер 6'
  ];

  const instruments = Object.keys(INSTRUMENTS_CONFIG_2026).sort();

  return {
    managers:    managers,
    instruments: instruments
  };
}

function markSourceAsUpdated_(instrumentName, bookingYear) {
  try {
    // Определяем, откуда брать конфиг
    const config = bookingYear === '2026' ? INSTRUMENTS_CONFIG_2026 : INSTRUMENTS_CONFIG_2025;
    const instrumentConfig = config[instrumentName];
    
    if (!instrumentConfig) {
      Logger.log('Конфиг для инструмента ' + instrumentName + ' не найден.');
      return;
    }
    
    const spreadsheetId = instrumentConfig.spreadsheetId;
    const sheetName = instrumentConfig.sheetName;
    
    // Таблица с очередью
    const queueSsId = 'SPREADSHEET_ID_22';
    const queueSheetName = 'Техлист';
    
    const queueSs = SpreadsheetApp.openById(queueSsId);
    let queueSheet = queueSs.getSheetByName(queueSheetName);
    
    // Создаем лист, если его вдруг нет
    if (!queueSheet) {
      queueSheet = queueSs.insertSheet(queueSheetName);
      queueSheet.appendRow(['Дата', 'ID Таблицы', 'Название листа', 'Статус']);
    }
    
    // Добавляем запись в очередь со статусом pending
    queueSheet.appendRow([new Date(), spreadsheetId, sheetName, 'pending']);
    Logger.log('Добавлено в очередь обновления: ' + sheetName);
    
  } catch (e) {
    Logger.log('Ошибка при добавлении в очередь: ' + e.message);
  }
}

// ==========================================
// ФУНКЦИИ ГЕНЕРАЦИИ MD5 ДЛЯ БРОНИРОВАНИЯ
// ==========================================
function MD5OPTIMIZED(inputString) {
  if (!inputString) return '';
  try {
    const bytes = Utilities.newBlob(String(inputString)).getBytes();
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes);
    
    return digest.map(byte => {
      const unsigned = byte < 0 ? byte + 256 : byte;
      return unsigned.toString(16).padStart(2, '0');
    }).join('');
  } catch (error) {
    console.error('MD5OPTIMIZED error:', error);
    return 'MD5ERROR!';
  }
}

function sanitizeValueForHash(input, timezone) {
  if (input === null || typeof input === 'undefined') return '';
  if (input instanceof Date) {
    return Utilities.formatDate(input, timezone, "yyyy-MM-dd'T'HH:mm:ss'Z'");
  }
  return String(input).trim();
}
// ===== КОНЕЦ ФАЙЛА =====
