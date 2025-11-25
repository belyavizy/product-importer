// TODO не вносится наименование на английском и сроки доставки 


const express = require('express');
const auth = require('basic-auth');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');
const axios = require('axios');
const cors = require('cors');
const { Console } = require('console');
require('dotenv').config();

const app = express();
app.use(cors());
app.use(express.json());

// BASIC AUTH middleware
const USERNAME = process.env.BASIC_USER;
const PASSWORD = process.env.BASIC_PASS;

app.use((req, res, next) => {
  const credentials = auth(req);

  if (!credentials || credentials.name !== USERNAME || credentials.pass !== PASSWORD) {
    res.setHeader('WWW-Authenticate', 'Basic realm="Protected Area"');
    return res.status(401).send('Access denied');
  }

  next();
});



app.use('/x8f9a2b7c', express.static(path.join(__dirname, 'public')));



const upload = multer({ dest: path.join(__dirname, 'tmp') });

// конфиг
const BITRIX_WEBHOOK_URL = process.env.BITRIX_WEBHOOK_URL || null;
const AUTO_CREATE_PARENT = (process.env.AUTO_CREATE_PARENT || 'false').toLowerCase() === 'true';



function normalizeHeader(h) {
  return (h||'').toString().trim().toLowerCase()
    .replace(/\s+|\/+|-|_/g, ' ')
    .replace(/["'`]/g,'')
    .normalize('NFKD')
    .replace(/[^a-z0-9а-яё ]/ig,'')
    .trim();
}

const COLUMN_SYNONYMS = {
  NAME: ["Наименование / Описание", "Описание", "Товар", "Наименование"],
  NAME_EN: ["Наименование на английском", "Название EN", "English Name"],
  SKU: ["Артикул / Код*", "Артикул", "Код товара", "SKU"],
  BRAND: ["Бренд", "Производитель/Бренд/Торговая марка", "Марка", "Производитель",  "ТМ"],
  QUANTITY: ["Кол-во", "Количество"],
  MEASURE: ["Ед. изм.", "Единица измерения"],
  WEIGHT: ["Вес, кг", "Вес"],
  SUPPLIER: ["Поставщик"],
  PURCHASE_PRICE: ["Закупочная стоимость", "Цена закупки", "Цена закуп"],
  PAYMENT_TERMS: ["Условия платежа"],
  DELIVERY_TIME: ["Длительность поставки, недель", "Срок поставки", "Поставка (недели)"],
  ADDITIONAL: ["Доп. Параметры**", "Доп. Параметры", "Доп."], 
  REQUIREMENTS: ["Доп. Требования***", "Доп. Требования", "Требования"], 
  COMMENT: ["Комментарии", "Комментарий", "Примечание"]
};

const REQUIRED_COLUMNS = ["NAME", "SKU", "PURCHASE_PRICE"];

function findColumnIndex(headers, names) {
  const normalizedHeaders = headers.map(h => h?.toString().trim().toLowerCase());
  for (const n of names) {
    const idx = normalizedHeaders.indexOf(n.toLowerCase());
    if (idx !== -1) return idx;
  }
  return -1;
}

const units = { 1: 'Метр', 3: 'Литр', 5: 'Грамм', 7: 'Килограмм', 9: 'Штука' };
const unitSynonyms = {
  'Метр': ['м', 'метр', 'метров'],
  'Литр': ['л', 'литр', 'литров'],
  'Грамм': ['г', 'грамм', 'граммов'],
  'Килограмм': ['кг', 'килограмм', 'килограммов'],
  'Штука': ['шт', 'штука', 'штук', 'шт.']
};
const unitLookup = {};
for (const [canonical, syns] of Object.entries(unitSynonyms)) {
  unitLookup[canonical.toLowerCase()] = canonical;
  syns.forEach(s => unitLookup[s.toLowerCase()] = canonical);
}

function normalizeUnit(input) {
  if (!input) return null;
  return unitLookup[input.toString().trim().toLowerCase()] || null;
}

function getUnitId(canonicalName) {
  for (const [id, name] of Object.entries(units)) {
    if (name === canonicalName) return parseInt(id);
  }
  return null;
}
function buildDetailText(row) {
  const parts = [];

  if (row.ADDITIONAL) parts.push(`Доп. параметры: ${row.ADDITIONAL}`);
  if (row.REQUIREMENTS) parts.push(`Доп. требования: ${row.REQUIREMENTS}`);
  if (row.COMMENT) parts.push(`Комментарий: ${row.COMMENT}`);

  return parts.join(';<br>\n');
}

const currency = 'EUR'; //TODO: добавить массив соотвествий валют 


app.post('/x8f9a2b7c/api/preview', upload.single('file'), async (req, res) => {
  console.log('\n[PREVIEW] Получен файл:', req.file?.originalname);
  if (!req.file) return res.status(400).json({ error: 'file missing' });

  const filePath = req.file.path;

  try {
    const workbook = xlsx.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    let rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    // Убираем полностью пустые строки
    rows = rows.filter(r =>
      Object.values(r).some(v => String(v).trim() !== "")
    );

    if (!rows || rows.length < 2)
      return res.status(400).json({ error: 'empty or no data' });

    // Определяем реальную строку заголовков
    let headerRowIndex = 0;
    if (rows[0].filter(Boolean).length < 3 && rows.length > 1) {
      console.log('[PREVIEW] Первая строка не похожа на заголовок, пропускаем');
      headerRowIndex = 1;
    }
    const headers = rows[headerRowIndex].map(h => (h || '').trim());
    console.log('[PREVIEW] Заголовки:', headers);

    // Маппинг столбцов
    const mapped = {};
    for (const key of Object.keys(COLUMN_SYNONYMS)) {
      const idx = findColumnIndex(headers, COLUMN_SYNONYMS[key]);
      mapped[key] = idx;
    }

    // Проверка обязательных столбцов
    const missing = REQUIRED_COLUMNS.filter(k => mapped[k] === -1);
    if (missing.length) {
      console.warn('[PREVIEW] Отсутствуют обязательные колонки:', missing);
      return res.status(400).json({ error: 'missing required columns', missing });
    }

    // Формирование данных
    const data = [];
    const issues = [];
    for (let i = headerRowIndex + 1; i < rows.length; i++) {
      const row = rows[i];
      const item = {};
      for (const key of Object.keys(mapped)) {
        const idx = mapped[key];
        item[key] = idx >= 0 ? (row[idx] || '').toString().trim() : '';
      }
        // Формируем поле DETAIL_TEXT из доп. колонок
        // Например, объединяем 'Доп параметры', 'Доп требования', 'Комментарий'
        const detailColumns = ['ADDITIONAL', 'REQUIREMENTS', 'COMMENT']; // замените на реальные ключи
        const detailParts = detailColumns.map(col => item[col]).filter(v => v);
        item.DETAIL_TEXT = detailParts.join(';\n'); // через ; и новую строку

      // работа с ед. изм.
      if (item.MEASURE) {
        const canonicalUnit = normalizeUnit(item.MEASURE);
        item.MEASURE = canonicalUnit || item.MEASURE;
      }

      // Проверка заполненности
      const rowMissing = REQUIRED_COLUMNS.filter(k => !item[k]);
      if (rowMissing.length) {
        issues.push({ row: i + 1, error: 'missing required fields', fields: rowMissing, data: item });
        continue;
      }

      data.push(item);
    }

    console.log(`[PREVIEW] Найдено строк: ${data.length}. Ошибок: ${issues.length}`);
    res.json({ headers, mapped, data, issues });

  } catch (err) {
    console.error('[PREVIEW] Ошибка при обработке Excel:', err);
    res.status(500).json({ error: 'parse_error', detail: err.message });
  } finally {
    // удаление временного файла
    try { fs.unlinkSync(filePath); } catch { }
  }
});

async function bitrixCall(webhook, method, body = {}, returnResponseToConsole = true) {
  let attempts = 3;

  while (attempts > 0) {
    try {
      const resp = await axios.post(`${webhook}${method}.json`, body);

      if (returnResponseToConsole) {
        console.log('RESPONSE:', JSON.stringify(resp.data, null, 2));
      }

      return resp.data;
    } catch (e) {
      const err = e.response?.data;

      if (err?.error === "QUERY_LIMIT_EXCEEDED") {
        console.warn(`[BITRIX] LIMIT EXCEEDED → retry after 1 sec (${attempts - 1} attempts left)`);
        attempts--;
        await new Promise(r => setTimeout(r, 1000));
        continue;
      }

      console.error(`[BITRIX CALL] ${method} ERROR:`, err || e.message);
      return null;
    }
  }

  console.error(`[BITRIX] FAILED after retries: ${method}`);
  return null;
}


 
// вызов API со множественными значениями
async function bitrixListAll(webhook, method, params = {}) {
  let results = [];
  let start = 0;
  while (true) {
    const resp = await bitrixCall(webhook, method, { ...params, start });
    if (resp.result && Array.isArray(resp.result.products || resp.result.offers)) {
      // Определяем ключ автоматически
      const key = resp.result.products ? 'products' : 'offers';
      results = results.concat(resp.result[key]);
    }
    if (!resp.next) break;
    start = resp.next;
  }
  return results;
}


// import эндпоинпт: получает спарсенные строки и вебхук с фронта
app.post('/x8f9a2b7c/api/import', async (req, res) => {
  try{
    console.log(`\n[IMPORT] Запущен импорт. Rows: ${Array.isArray(req.body.rows) ? req.body.rows.length : 0}, webhookUrl: ${!!req.body.webhookUrl}, matchBy: ${req.body.matchBy || 'sku'}`);

    const { rows, webhookUrl, matchBy } = req.body;
    if (!rows || !Array.isArray(rows)) return res.status(400).json({ error: 'rows missing' });
    
    const webhook = webhookUrl || BITRIX_WEBHOOK_URL;
    if (!webhook) return res.status(400).json({ error: 'bitrix webhook url required' });

    // кеширование справочников
    const supplierPropertyId = 117;
    const paymentPropertyId = 129;
    const brandPropertyId = 113; 

    // получаем значения списков
    async function getAllEnums(propertyId) {
      let items = [];
      let start = 0;
      while (true) {
        const resp = await bitrixCall(webhook, 'catalog.productPropertyEnum.list', { filter: { propertyId }, start }, false);
        if (resp.result && resp.result.productPropertyEnums) {
          items = items.concat(resp.result.productPropertyEnums);
        }
        if (!resp.next) break;
        start = resp.next;
      }
      return items;
    }

    console.log('[ENUMS] Загружаем списки поставщиков и условий платежа...');
    const supplierEnums = await getAllEnums(supplierPropertyId);
    const paymentEnums = await getAllEnums(paymentPropertyId);
    const brandEnums = await getAllEnums(brandPropertyId);
    console.log(`[ENUMS] Поставщики: ${supplierEnums.length}, Условия платежа: ${paymentEnums.length}, Бренд: ${brandPropertyId.length}`);



    // функция проверки/добавления значения
    async function ensureEnumValue(propertyId, value, cacheArr) {
      if (!value) return null;
      const found = cacheArr.find(e => e.value.toLowerCase().trim() === value.toLowerCase().trim());
      if (found) return found.id;

      console.log(`[ENUMS] Добавляем новое значение для property ${propertyId}: ${value}`);
      const addResp = await bitrixCall(webhook, 'catalog.productPropertyEnum.add', {
        fields: { propertyId, value, xmlId: value, sort: 5000 }
      });
      const newId = addResp.result;
      cacheArr.push({ id: newId, propertyId, value });
      return newId;
    }
    
    // получение id родителя
    function getParentId(parent) {
        return parent?.id || parent?.ID?.sku?.id || null;
    }

    const results = [];
    for (let i=0;i<rows.length;i++){
      const row = rows[i];
      const rowNum = i+1;
      const sku = row.SKU;
      const name = row.NAME;
      const brandId = await ensureEnumValue(brandPropertyId, row.BRAND, brandEnums);
      const purchasePrice = row.PURCHASE_PRICE;
      const caller = webhook ? { webhookUrl: webhook } : { oauthDomain }; 
      // Находим головной товар по артикулу
      let parent = null;
      let parentId = null;
      if ((matchBy||'sku') === 'sku' && sku){
        const params = { filter: { 'iblockId': 15, 'property111': sku }, select: ['id','iblockId', 'detailText'] };
        
        console.log(`[ROW ${rowNum}] Start: sku='${sku}', name='${name}'`);
        let findResults = [];
        try {
          
          findResults = await bitrixListAll(webhook, 'catalog.product.list', params);

          console.log(`[ROW ${rowNum}] find parent resp:`, findResults ? findResults.length : 0);
        } catch(e) {
          console.error(`[ROW ${rowNum}] error searching parent:`, e.response ? e.response.data : e.message);
        }

        if (findResults && findResults.length>0){
          parent = findResults[0];
        }
      }
      console.log('BRAND from Excel:', row.BRAND);
      console.log('Mapped brandId:', brandId);
        console.log("AUTO_CREATE_PARENT =", AUTO_CREATE_PARENT);
        console.log("RAW ENV =", process.env.AUTO_CREATE_PARENT);
        console.log("TYPE =", typeof AUTO_CREATE_PARENT);
        console.log("SKU =", sku);
        console.log("Parent = ", parent);
        
        let detailText = buildDetailText(row);
        if (parent) {
          if (!parent.detailText) {
            // обновляем на сайте через catalog.product.update
            await bitrixCall(webhook, 'catalog.product.update', {
              id: parent.id,
              fields: { detailText: detailText }
            });
            console.log(`[ROW ${rowNum}] PARENT_DETAIL_UPDATED`);
          } else {
            console.log(`[ROW ${rowNum}] PARENT_DETAIL_NOT_UPDATED: detailText already exists`);
          }
        }
        
      if (!parent){
        if (AUTO_CREATE_PARENT && sku){
          // создание головного товара (catalog.product.sku.add)
          const addResp = await bitrixCall(webhook, 'catalog.product.sku.add', {
            fields: { 
              iblockId: 15,
              name: name,
              iblockSectionId: 23,   
              detailText: detailText,
              property111: sku,
              property113: brandId,
              property_121: row.NAME_EN
            }
          });

          parent = addResp && addResp.result ? { ID: addResp.result } : null;
          parentId = getParentId(parent);
          results.push({ row: rowNum, action: 'created_parent', parent });
        }
        else
        {
          results.push({ row: rowNum, action: 'parent_missing', message: 'parent product not found' });
          continue; // пропускаем создание вариации
        }
      }
      console.log(parent);
      // Проверяем и добавляем значения списков 
      const supplierId = await ensureEnumValue(supplierPropertyId, row.SUPPLIER, supplierEnums);
      const paymentId = await ensureEnumValue(paymentPropertyId, row.PAYMENT_TERMS, paymentEnums);
      const canonicalUnit = normalizeUnit(row.MEASURE);
      const unitId = canonicalUnit ? getUnitId(canonicalUnit) : null;
      // Проверка существующего оффера по всем критическим полям
        const offerFilter = {
        iblockId: 17,
        parentId: getParentId(parent), // ID родителя
        ...(supplierId && { property117: supplierId }), // Поставщик
        ...(paymentId && { property129: paymentId }),  // Условия оплаты
        ...(row.DELIVERY_TIME && { property_133: row.DELIVERY_TIME }),
        ...(purchasePrice && { property293: `${ Number(parseFloat(purchasePrice).toFixed(2)) }|${currency}`  })
      };
      
      

      const offerListResp = await bitrixCall(webhook, 'catalog.product.offer.list', {
        filter: offerFilter,
        select: ['id', 'iblockId', 'name', 'parentId'] //, 'property117', 'property129', 'property293'
      });

      const offers = offerListResp?.result?.offers || [];
      if (offers.length > 0) { // вариация уже есть 
        results.push({ row: rowNum, action: 'offer_exists'}); //, existingOffers: offers 
        continue;
      }

      const offerFields = {
        iblockId: 17,
        iblockSectionId: 23,
        name: name,
        measure: unitId,
        quantity: row.QUANTITY,
        parentId: getParentId(parent),
        property_117: supplierId, // Поставщик
        property_123: new Date().toISOString().split('T')[0], // Дата расценивания (текущая)
        property_129: paymentId,  // Условия платежа
        property_133: row.DELIVERY_TIME || '', // Длительность поставки
        property_293: purchasePrice ? `${ Number(parseFloat(purchasePrice).toFixed(2)) }|${currency}` : undefined // Закупочная цена
      };

      // Создание вариации
      try{
        const addOfferResp = await bitrixCall(webhook, 'catalog.product.offer.add', { fields: offerFields });
        const offerId = addOfferResp?.result || null;
        console.log('\n[BITRIX CALL]');
        console.log('BODY:', JSON.stringify({ fields: offerFields }, null, 2));

        results.push({ row: rowNum, action: 'offer_created', offerId, parentId: parent.ID });

      }catch(e){
        console.error(`[ROW ${rowNum}] create offer error:`, e.response ? e.response.data : e.message);
        results.push({ row: rowNum, action: 'error', message: e && e.message ? e.message : JSON.stringify(e), detail: e.response ? e.response.data : e.message});
      }
    }

    return res.json({ results });
  }catch(err){
    
  console.error('[IMPORT ERROR]', err.response ? err.response.data : err);

    const errorDetail = {
      message: err.message,
      stack: err.stack,
      url: err.config?.url || null,       
      method: err.config?.method || null, 
      params: err.config?.data || null,  
      response: err.response?.data || null
    };
    console.log(errorDetail); 
    return res.status(500).json({
      error: 'import_error',
      detail: errorDetail
    });
  };
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log('Server started on port', PORT));
