const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');
const cors = require('cors');
require('dotenv').config();

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

const upload = multer({ dest: path.join(__dirname, 'tmp') });

// Конфигурация
const BITRIX_WEBHOOK_URL = process.env.BITRIX_WEBHOOK_URL || null;
const AUTO_CREATE_PARENT = (process.env.AUTO_CREATE_PARENT || 'false').toLowerCase() === 'true';

// Функция нормализации заголовков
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
  MANUFACTURER: ["Производитель", "Производитель/Бренд/Торговая марка", "Бренд", "ТМ"],
  BRAND: ["Бренд", "Марка"],
  QUANTITY: ["Кол-во", "Количество"],
  UNIT: ["Ед. изм.", "Единица измерения"],
  WEIGHT: ["Вес, кг", "Вес"],
  SUPPLIER: ["Поставщик"],
  PURCHASE_PRICE: ["Закупочная стоимость", "Цена закупки", "Цена закуп"],
  PAYMENT_TERMS: ["Условия платежа"],
  DELIVERY_TIME: ["Длительность поставки, недель", "Срок поставки", "Поставка (недели)"]
};

const REQUIRED_COLUMNS = ["NAME", "SKU", "PURCHASE_PRICE"];

// Находим индекс колонки по списку синонимов
function findColumnIndex(headers, names) {
  const normalizedHeaders = headers.map(h => h?.toString().trim().toLowerCase());
  for (const n of names) {
    const idx = normalizedHeaders.indexOf(n.toLowerCase());
    if (idx !== -1) return idx;
  }
  return -1;
}

// Предпросмотр Excel
app.post('/api/preview', upload.single('file'), async (req, res) => {
  console.log('\n[PREVIEW] Получен файл:', req.file?.originalname);
  if (!req.file) return res.status(400).json({ error: 'Файл не передан' });

  const filePath = req.file.path;

  try {
    const workbook = xlsx.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: '' });

    if (!rows || rows.length < 2)
      return res.status(400).json({ error: 'Пустой файл или нет данных' });

    let headerRowIndex = 0;
    if (rows[0].filter(Boolean).length < 3 && rows.length > 1) {
      console.log('[PREVIEW] Первая строка не похожа на заголовок, пропускаем');
      headerRowIndex = 1;
    }

    const headers = rows[headerRowIndex].map(h => (h || '').trim());
    console.log('[PREVIEW] Заголовки:', headers);

    const mapped = {};
    for (const key of Object.keys(COLUMN_SYNONYMS)) {
      const idx = findColumnIndex(headers, COLUMN_SYNONYMS[key]);
      mapped[key] = idx;
    }

    const missing = REQUIRED_COLUMNS.filter(k => mapped[k] === -1);
    if (missing.length) {
      console.warn('[PREVIEW] Отсутствуют обязательные колонки:', missing);
      return res.status(400).json({ error: 'missing required columns', missing });
    }

    const data = [];
    const issues = [];
    for (let i = headerRowIndex + 1; i < rows.length; i++) {
      const row = rows[i];
      const item = {};
      for (const key of Object.keys(mapped)) {
        const idx = mapped[key];
        item[key] = idx >= 0 ? (row[idx] || '').toString().trim() : '';
      }

      const rowMissing = REQUIRED_COLUMNS.filter(k => !item[k]);
      if (rowMissing.length) {
        issues.push({ row: i + 1, error: 'missing required fields', fields: rowMissing, data: item });
      }

      data.push(item);
    }

    console.log(`[PREVIEW] Найдено строк: ${data.length}. Ошибок: ${issues.length}`);
    res.json({ headers, mapped, data, issues });

  } catch (err) {
    console.error('[PREVIEW] Ошибка при обработке Excel:', err);
    res.status(500).json({ error: 'parse_error', detail: err.message });
  } finally {
    try { fs.unlinkSync(filePath); } catch {}
  }
});

// Заглушка вызова Bitrix (выводим параметры в консоль)
async function bitrixCall(webhookBase, method, params){
  console.log('[BITRIX CALL] Метод:', method, 'Параметры:', JSON.stringify(params, null, 2));
  return { result: [] }; // возвращаем пустой результат для теста
}

// Основной импорт
app.post('/api/import', async (req, res) => {
  try{
    const { rows,  matchBy } = req.body;
    const webhookUrl = "test";
    if (!rows || !Array.isArray(rows)) return res.status(400).json({ error: 'Нет данных для импорта' });

    console.log(`\n[IMPORT] Запущен импорт. Строк: ${rows.length}, webhookUrl: ${!!webhookUrl}, matchBy: ${matchBy || 'sku'}`);
    
    const webhook = webhookUrl || BITRIX_WEBHOOK_URL;
    // кеширование справочников
    const supplierPropertyId = 117;
    const paymentPropertyId = 129;

    // получаем значения списков
    async function getAllEnums(propertyId) {
      let items = [];
      let start = 0;
      while (true) {
        const resp = await bitrixCall(webhook, 'catalog.productPropertyEnum.list', { filter: { propertyId }, start });
        if (resp.result && resp.result.productPropertyEnums) {
          items = items.concat(resp.result.productPropertyEnums);
        }
        if (!resp.next) break;
        start = resp.next;
      }
      return items;
    }

    console.log('[ENUMS] Загружаем списки поставщиков и условий платежа...');
    supplierEnums = await getAllEnums(supplierPropertyId);
    paymentEnums = await getAllEnums(paymentPropertyId);
    console.log(`[ENUMS] Поставщики: ${supplierEnums.length}, Условия платежа: ${paymentEnums.length}`);

    supplierEnums = ["NPOKLAPAN", "miebo", "MIEBO", ""];

    // функция проверки/добавления значения
    async function ensureEnumValue(propertyId, value, cacheArr) {
      if (!value) return null;
      const found = cacheArr.find(e => e.value.toLowerCase().trim() === value.toLowerCase().trim());
      if (found) return found.id;

      console.log(`[ENUMS] Добавляем новое значение для property ${propertyId}: ${value}`);
      const addResp = await bitrixCall(webhook, 'catalog.productPropertyEnum.add', {
        fields: { propertyId, value, sort: 5000 }
      });
      const newId = addResp.result;
      cacheArr.push({ id: newId, propertyId, value });
      return newId;
    }

    const results = [];
    for (let i=0;i<rows.length;i++){
      const row = rows[i];
      const rowNum = i+1;
      const sku = row.SKU;
      const name = row.NAME;
      const purchasePrice = row.PURCHASE_PRICE;

      // Находим головной товар по артикулу или имени
      let parent = null;
      if ((matchBy||'sku') === 'sku' && sku){
        const params = { filter: { 'property_111': sku }, select: ['ID','NAME'] };
        
        console.log(`[ROW ${rowNum}] Start: sku='${sku}', name='${name}'`);

        try {
          const caller = webhook ? { webhookUrl: webhook } : { oauthDomain }; // oauthDomain может быть из req.body
          const findResp = await bitrixCall({ method: 'catalog.product.list', params: filter, ...caller });

          console.log(`[ROW ${rowNum}] find parent resp:`, findResp && findResp.result ? findResp.result.length : 0);
        } catch(e) {
          console.error(`[ROW ${rowNum}] error searching parent:`, e.response ? e.response.data : e.message);
        }

        if (findResp && findResp.result && Array.isArray(findResp.result) && findResp.result.length>0){
          parent = findResp.result[0];
        }
      }
      if(!parent && (matchBy||'sku') === 'name'){
        const findResp = await bitrixCall(webhook, 'catalog.product.list', { filter: { "NAME": name }, select: ["ID","NAME","XML_ID"] });
        if (findResp && findResp.result && Array.isArray(findResp.result) && findResp.result.length>0) parent = findResp.result[0];
      }

      if (!parent){
        if (AUTO_CREATE_PARENT){
          // создание головного товара (catalog.product.sku.add)
          const addResp = await bitrixCall({
            method: 'catalog.product.add',
            params: { fields: { NAME: name, property_111: sku || '' } },
            ...caller
          });
          parent = addResp && addResp.result ? { ID: addResp.result } : null;
          results.push({ row: rowNum, action: 'created_parent', parent });
        }else{
          results.push({ row: rowNum, action: 'parent_missing', message: 'parent product not found' });
          continue; // пропускаем создание вариации
        }
      }

      // Проверка существующего оффера по всем критическим полям
        const offerFilter = {
        PRODUCT_ID: parent.ID,
        property_111: sku,          // артикул
        property_117: supplierId,   // Поставщик
        property_129: paymentId,    // Условия оплаты
        property_293: purchasePrice ? { VALUE: purchasePrice, CURRENCY: 'EUR' } : undefined
      };

      const offerListResp = await bitrixCall(webhook, 'catalog.product.offer.list', {
        filter: offerFilter,
        select: ['ID', 'NAME', 'property_111', 'property_117', 'property_129', 'property_293']
      });

      if (offerListResp?.result?.length > 0) {
        // Оффер с такими полями уже существует - не создаём дубликат
        results.push({ row: rowNum, action: 'offer_exists', existingOffers: offerListResp.result });
        continue;
      }

      // Проверяем и добавляем значения списков 
      const supplierId = await ensureEnumValue(supplierPropertyId, row.SUPPLIER, supplierEnums);
      const paymentId = await ensureEnumValue(paymentPropertyId, row.PAYMENT_TERMS, paymentEnums);


      const offerFields = {
        PRODUCT_ID: parent.ID,
        name: name,
        property_111: sku,
        property_117: supplierId, // Поставщик
        property_123: new Date().toISOString().split('T')[0], // Дата расценивания (текущая)
        property_129: paymentId,  // Условия платежа
        property_121: row.NAME_EN || '',
        property_133: row.DELIVERY_WEEKS || '', // Длительность поставки
        property_293: purchasePrice ? { VALUE: purchasePrice, CURRENCY: 'EUR' } : undefined // Закупочная цена
      };

      // Создание вариации
      try{
        const addOfferResp = await bitrixCall({ method: 'catalog.product.offer.add', params: { fields: offerFields }, ...caller });
        const offerId = addOfferResp?.result || null;
      
        results.push({ row: rowNum, action: 'offer_created', offerId, parentId: parent.ID });

      }catch(e){
        console.error(`[ROW ${rowNum}] create offer error:`, e.response ? e.response.data : e.message);
        results.push({ row: rowNum, action: 'error', message: e && e.message ? e.message : JSON.stringify(e) });
      }
    }

    res.json({ results });

  }catch(err){
    console.error(err);
    res.status(500).json({ error: 'import_error', detail: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log('Сервер запущен на порту', PORT));
