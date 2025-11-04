#!/usr/bin/env node
/**
 * Utilities for exporting selected Emir.ua products to an Excel spreadsheet.
 *
 * The script performs the following high-level steps:
 *
 * 1. For every brand name passed on the command line, build a search URL
 *    (by default `https://emir.ua/ua/search/?q=<brand>`) and download the
 *    resulting listing page.
 * 2. Collect product detail links from the listing's JSON-LD `ItemList`
 *    metadata and follow pagination automatically when available.
 * 3. Visit every product page, parse its JSON-LD `Product` block and keep
 *    only the items that match the requested brand name(s) and have
 *    `InStock` availability.
 * 4. Save the accumulated dataset (article/SKU, name, price, description and
 *    image URLs) to an `.xlsx` file without relying on third-party packages.
 *
 * The implementation relies exclusively on structured data provided in the
 * HTML, so it should remain resilient to front-end redesigns as long as the
 * schema.org markup is kept.
 *
 * Example usage:
 *
 *     node scrape_emir.js Bosch Makita --output emir.xlsx --max-pages 3
 */

const fs = require('node:fs');
const path = require('node:path');
const { URL } = require('node:url');

const DEFAULT_SEARCH_TEMPLATE = 'https://emir.ua/ua/search/?q={query}';
const REQUEST_HEADERS = {
  'User-Agent':
    'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 ' +
    '(KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36',
  Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
  'Accept-Language': 'uk-UA,uk;q=0.9,en;q=0.8',
};

const LOG_LEVELS = {
  error: 0,
  warn: 1,
  info: 2,
  debug: 3,
};

class Logger {
  constructor(levelName = 'info') {
    this.level = LOG_LEVELS[levelName] ?? LOG_LEVELS.info;
  }

  error(message, ...rest) {
    console.error(`[ERROR] ${message}`, ...rest);
  }

  warn(message, ...rest) {
    if (this.level >= LOG_LEVELS.warn) {
      console.warn(`[WARN] ${message}`, ...rest);
    }
  }

  info(message, ...rest) {
    if (this.level >= LOG_LEVELS.info) {
      console.log(`[INFO] ${message}`, ...rest);
    }
  }

  debug(message, ...rest) {
    if (this.level >= LOG_LEVELS.debug) {
      console.log(`[DEBUG] ${message}`, ...rest);
    }
  }
}

class Product {
  constructor({
    url,
    brand,
    sku,
    name,
    price,
    currency,
    availability,
    description,
    images,
  }) {
    this.url = url;
    this.brand = brand;
    this.sku = sku;
    this.name = name;
    this.price = price;
    this.currency = currency;
    this.availability = availability;
    this.description = description;
    this.images = images;
  }

  toRow() {
    return {
      URL: this.url,
      'Бренд': this.brand,
      'Артикул': this.sku,
      'Назва': this.name,
      'Ціна': this.price,
      'Валюта': this.currency,
      'Наявність': this.availability,
      'Опис': this.description,
      'Фото': this.images.join(', '),
    };
  }
}

class EmirScraper {
  constructor({ brands, searchTemplate, delayMs, maxPages, logger }) {
    this.brands = Array.from(new Set(brands.map(normalizeBrandName))).sort();
    this.searchTemplate = searchTemplate;
    this.delayMs = delayMs;
    this.maxPages = maxPages;
    this.logger = logger;
    this.seenProductUrls = new Set();
  }

  async collect() {
    const products = [];
    for (const brand of this.brands) {
      this.logger.info(`Collecting products for brand '${brand}'`);
      const searchUrl = buildSearchUrl(this.searchTemplate, brand);
      const subset = await this.collectFromSearch(searchUrl, brand);
      products.push(...subset);
    }
    return products;
  }

  async collectFromSearch(startUrl, brand) {
    const collected = [];
    let nextUrl = startUrl;
    let pageNumber = 1;

    while (nextUrl) {
      if (this.maxPages != null && pageNumber > this.maxPages) {
        this.logger.info(
          `Reached max page limit (${this.maxPages}) for ${brand}`,
        );
        break;
      }

      this.logger.info(`Fetching listing page ${pageNumber} for ${brand}`);
      let html;
      try {
        html = await fetchHtml(nextUrl);
      } catch (error) {
        this.logger.warn(`Failed to fetch ${nextUrl}: ${error.message}`);
        break;
      }
      const productUrls = extractListingProductUrls(html, nextUrl);
      this.logger.debug(
        `Found ${productUrls.length} candidate products on page ${pageNumber}`,
      );
      for (const productUrl of productUrls) {
        if (this.seenProductUrls.has(productUrl)) {
          continue;
        }
        this.seenProductUrls.add(productUrl);
        const product = await this.parseProductPage(productUrl);
        if (!product) {
          continue;
        }
        const normalizedBrand = normalizeBrandName(product.brand);
        if (normalizedBrand !== brand) {
          continue;
        }
        if (!isInStock(product.availability)) {
          continue;
        }
        collected.push(product);
      }
      nextUrl = findNextPageUrl(html, nextUrl);
      pageNumber += 1;
      if (nextUrl) {
        await sleep(this.delayMs);
      }
    }

    return collected;
  }

  async parseProductPage(url) {
    this.logger.info(`Parsing product ${url}`);
    try {
      const html = await fetchHtml(url);
      const data = extractProductJsonLd(html);
      if (!data) {
        this.logger.warn(`No JSON-LD product data found for ${url}`);
        return null;
      }
      const offers = normalizeOffers(data.offers);
      const product = new Product({
        url,
        brand: extractBrand(data),
        sku: cleanText(data.sku) || cleanText(data.mpn) || '',
        name: cleanText(data.name) || '',
        price: offers.price,
        currency: offers.priceCurrency,
        availability: offers.availability,
        description: cleanText(data.description) || '',
        images: normalizeImages(data.image),
      });
      return product;
    } catch (error) {
      this.logger.warn(`Failed to parse ${url}: ${error.message}`);
      return null;
    }
  }
}

async function fetchHtml(url) {
  const response = await fetch(url, {
    headers: REQUEST_HEADERS,
  });
  if (!response.ok) {
    throw new Error(`Request failed with status ${response.status}`);
  }
  return await response.text();
}

function buildSearchUrl(template, brand) {
  const encoded = encodeURIComponent(brand);
  return template.replace('{query}', encoded);
}

function extractListingProductUrls(html, baseUrl) {
  const urls = [];
  for (const data of iterJsonLdBlocks(html)) {
    for (const item of extractItemList(data)) {
      const url = item.url || item['@id'];
      if (typeof url !== 'string') {
        continue;
      }
      const normalized = normalizeUrl(url, baseUrl);
      if (!normalized) {
        continue;
      }
      if (isCandidateProductUrl(normalized) && !urls.includes(normalized)) {
        urls.push(normalized);
      }
    }
  }

  if (urls.length > 0) {
    return urls;
  }

  const anchorRegex = /<a\s+[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  const seen = new Set();
  let match;
  while ((match = anchorRegex.exec(html))) {
    const href = match[1];
    const normalized = normalizeUrl(href, baseUrl);
    if (!normalized || seen.has(normalized)) {
      continue;
    }
    seen.add(normalized);
    if (isCandidateProductUrl(normalized)) {
      urls.push(normalized);
    }
  }

  return urls;
}

function findNextPageUrl(html, currentUrl) {
  const linkRegex = /<link[^>]+rel=["']next["'][^>]*href=["']([^"']+)["'][^>]*>/i;
  const linkMatch = linkRegex.exec(html);
  if (linkMatch) {
    const normalized = normalizeUrl(linkMatch[1], currentUrl);
    if (normalized) {
      return normalized;
    }
  }

  const anchorRelRegex = /<a[^>]+rel=["']next["'][^>]*href=["']([^"']+)["'][^>]*>/i;
  const anchorRelMatch = anchorRelRegex.exec(html);
  if (anchorRelMatch) {
    const normalized = normalizeUrl(anchorRelMatch[1], currentUrl);
    if (normalized) {
      return normalized;
    }
  }

  const anchorRegex = /<a\s+[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let match;
  while ((match = anchorRegex.exec(html))) {
    const text = stripHtml(match[2]).toLowerCase();
    if (!text.includes('next')) {
      continue;
    }
    const normalized = normalizeUrl(match[1], currentUrl);
    if (normalized) {
      return normalized;
    }
  }

  return null;
}

function extractProductJsonLd(html) {
  for (const data of iterJsonLdBlocks(html)) {
    const product = findProductBlock(data);
    if (product) {
      return product;
    }
  }
  return null;
}

function* iterJsonLdBlocks(html) {
  const scriptRegex = /<script[^>]+type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  let match;
  while ((match = scriptRegex.exec(html))) {
    const raw = decodeHtmlEntities(match[1]).trim();
    if (!raw) {
      continue;
    }
    const parsed = safeJsonParse(raw);
    if (!parsed) {
      continue;
    }
    if (Array.isArray(parsed)) {
      for (const item of parsed) {
        if (item && typeof item === 'object') {
          yield item;
        }
      }
    } else if (parsed && typeof parsed === 'object') {
      yield parsed;
    }
  }
}

function* extractItemList(data) {
  if (!data || typeof data !== 'object') {
    return;
  }
  if (data['@type'] === 'ItemList') {
    const elements = Array.isArray(data.itemListElement)
      ? data.itemListElement
      : [];
    for (const element of elements) {
      if (element && typeof element === 'object') {
        const item =
          (element.item && typeof element.item === 'object'
            ? element.item
            : element);
        if (item && typeof item === 'object') {
          yield item;
        }
      }
    }
  }
  if (Array.isArray(data['@graph'])) {
    for (const node of data['@graph']) {
      yield* extractItemList(node);
    }
  }
}

function findProductBlock(data) {
  if (data && typeof data === 'object') {
    if (data['@type'] === 'Product') {
      return data;
    }
    if (Array.isArray(data['@graph'])) {
      for (const node of data['@graph']) {
        if (node && typeof node === 'object' && node['@type'] === 'Product') {
          return node;
        }
      }
    }
  }
  return null;
}

function normalizeOffers(offers) {
  if (offers && typeof offers === 'object' && !Array.isArray(offers)) {
    return {
      price: offers.price != null ? String(offers.price) : null,
      priceCurrency:
        typeof offers.priceCurrency === 'string'
          ? offers.priceCurrency
          : null,
      availability:
        typeof offers.availability === 'string'
          ? offers.availability
          : null,
    };
  }
  if (Array.isArray(offers) && offers.length > 0) {
    return normalizeOffers(offers[0]);
  }
  return { price: null, priceCurrency: null, availability: null };
}

function normalizeImages(images) {
  if (typeof images === 'string') {
    return [images];
  }
  if (Array.isArray(images)) {
    return images
      .filter((value) =>
        ['string', 'number', 'boolean'].includes(typeof value),
      )
      .map((value) => String(value));
  }
  return [];
}

function extractBrand(data) {
  const brandField = data ? data.brand : null;
  if (brandField && typeof brandField === 'object') {
    if (typeof brandField.name === 'string') {
      return brandField.name;
    }
  }
  if (typeof brandField === 'string') {
    return brandField;
  }
  return '';
}

function cleanText(value) {
  if (typeof value !== 'string') {
    return null;
  }
  const text = value.trim();
  return text.length > 0 ? text : null;
}

function normalizeBrandName(value) {
  return value.trim().toLowerCase();
}

function isInStock(availability) {
  if (!availability || typeof availability !== 'string') {
    return false;
  }
  const normalized = availability.toLowerCase();
  return normalized.includes('instock') || normalized.includes('in_stock');
}

function isCandidateProductUrl(url) {
  try {
    const parsed = new URL(url);
    if (!parsed.hostname.endsWith('emir.ua')) {
      return false;
    }
    const parts = parsed.pathname
      .split('/')
      .filter((part) => part && part.trim().length > 0);
    return parts.length > 0;
  } catch (error) {
    return false;
  }
}

function normalizeUrl(input, base) {
  try {
    if (!input) {
      return null;
    }
    const resolved = new URL(input, base);
    return resolved.toString();
  } catch (error) {
    return null;
  }
}

function stripHtml(html) {
  return html.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
}

function decodeHtmlEntities(text) {
  return text
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&')
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&#(\d+);/g, (_, value) => String.fromCharCode(Number(value)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, value) =>
      String.fromCharCode(parseInt(value, 16)),
    );
}

function safeJsonParse(text) {
  try {
    return JSON.parse(text);
  } catch (error) {
    return null;
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function columnToLetter(index) {
  let num = index + 1;
  let letters = '';
  while (num > 0) {
    const remainder = (num - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    num = Math.floor((num - 1) / 26);
  }
  return letters;
}

function escapeXml(value) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function buildWorksheetXml(rows, columns) {
  let xml =
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
  xml += '<sheetData>';

  const allRows = [
    columns.map((column) => column.header),
    ...rows.map((row) => columns.map((column) => row[column.key] ?? '')),
  ];

  allRows.forEach((cells, rowIndex) => {
    const excelRow = rowIndex + 1;
    xml += `<row r="${excelRow}">`;
    cells.forEach((value, columnIndex) => {
      const letter = columnToLetter(columnIndex);
      const cellRef = `${letter}${excelRow}`;
      const text = escapeXml(String(value));
      xml += `<c r="${cellRef}" t="inlineStr"><is><t>${text}</t></is></c>`;
    });
    xml += '</row>';
  });

  xml += '</sheetData></worksheet>';
  return xml;
}

function buildWorkbookXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Products" sheetId="1" r:id="rId1"/></sheets></workbook>'
  );
}

function buildWorkbookRelsXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>'
  );
}

function buildRelsRootXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>'
  );
}

function buildStylesXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>'
  );
}

function buildContentTypesXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '</Types>'
  );
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      if (c & 1) {
        c = 0xedb88320 ^ (c >>> 1);
      } else {
        c >>>= 1;
      }
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buffer) {
  let crc = -1;
  for (let i = 0; i < buffer.length; i += 1) {
    const byte = buffer[i];
    crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ -1) >>> 0;
}

function createZipFile(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBuffer = Buffer.from(file.path, 'utf8');
    const dataBuffer = Buffer.isBuffer(file.data)
      ? file.data
      : Buffer.from(file.data, 'utf8');
    const crc = crc32(dataBuffer);
    const size = dataBuffer.length;
    const localHeader = Buffer.alloc(30 + nameBuffer.length);
    localHeader.writeUInt32LE(0x04034b50, 0); // Local file header signature
    localHeader.writeUInt16LE(20, 4); // Version needed to extract
    localHeader.writeUInt16LE(0, 6); // General purpose bit flag
    localHeader.writeUInt16LE(0, 8); // Compression method (store)
    localHeader.writeUInt16LE(0, 10); // Last mod file time
    localHeader.writeUInt16LE(0, 12); // Last mod file date
    localHeader.writeUInt32LE(crc, 14); // CRC-32
    localHeader.writeUInt32LE(size, 18); // Compressed size
    localHeader.writeUInt32LE(size, 22); // Uncompressed size
    localHeader.writeUInt16LE(nameBuffer.length, 26); // File name length
    localHeader.writeUInt16LE(0, 28); // Extra field length
    nameBuffer.copy(localHeader, 30);

    localParts.push(localHeader, dataBuffer);

    const centralHeader = Buffer.alloc(46 + nameBuffer.length);
    centralHeader.writeUInt32LE(0x02014b50, 0); // Central file header signature
    centralHeader.writeUInt16LE(20, 4); // Version made by
    centralHeader.writeUInt16LE(20, 6); // Version needed to extract
    centralHeader.writeUInt16LE(0, 8); // General purpose bit flag
    centralHeader.writeUInt16LE(0, 10); // Compression method
    centralHeader.writeUInt16LE(0, 12); // Last mod file time
    centralHeader.writeUInt16LE(0, 14); // Last mod file date
    centralHeader.writeUInt32LE(crc, 16); // CRC-32
    centralHeader.writeUInt32LE(size, 20); // Compressed size
    centralHeader.writeUInt32LE(size, 24); // Uncompressed size
    centralHeader.writeUInt16LE(nameBuffer.length, 28); // File name length
    centralHeader.writeUInt16LE(0, 30); // Extra field length
    centralHeader.writeUInt16LE(0, 32); // File comment length
    centralHeader.writeUInt16LE(0, 34); // Disk number start
    centralHeader.writeUInt16LE(0, 36); // Internal file attributes
    centralHeader.writeUInt32LE(0, 38); // External file attributes
    centralHeader.writeUInt32LE(offset, 42); // Relative offset of local header
    nameBuffer.copy(centralHeader, 46);

    centralParts.push(centralHeader);

    offset += localHeader.length + dataBuffer.length;
  }

  const centralDirectory = Buffer.concat(centralParts);
  const centralSize = centralDirectory.length;
  const endRecord = Buffer.alloc(22);
  endRecord.writeUInt32LE(0x06054b50, 0); // End of central dir signature
  endRecord.writeUInt16LE(0, 4); // Number of this disk
  endRecord.writeUInt16LE(0, 6); // Number of the disk with the start of the central directory
  endRecord.writeUInt16LE(files.length, 8); // Total entries on this disk
  endRecord.writeUInt16LE(files.length, 10); // Total entries overall
  endRecord.writeUInt32LE(centralSize, 12); // Size of central directory
  endRecord.writeUInt32LE(offset, 16); // Offset of central directory
  endRecord.writeUInt16LE(0, 20); // Comment length

  return Buffer.concat([...localParts, centralDirectory, endRecord]);
}

function exportToXlsx(rows, outputPath) {
  const dir = path.dirname(path.resolve(outputPath));
  fs.mkdirSync(dir, { recursive: true });
  const columns = [
    { header: 'URL', key: 'URL' },
    { header: 'Бренд', key: 'Бренд' },
    { header: 'Артикул', key: 'Артикул' },
    { header: 'Назва', key: 'Назва' },
    { header: 'Ціна', key: 'Ціна' },
    { header: 'Валюта', key: 'Валюта' },
    { header: 'Наявність', key: 'Наявність' },
    { header: 'Опис', key: 'Опис' },
    { header: 'Фото', key: 'Фото' },
  ];

  const worksheetXml = buildWorksheetXml(rows, columns);
  const workbookXml = buildWorkbookXml();
  const workbookRelsXml = buildWorkbookRelsXml();
  const relsRootXml = buildRelsRootXml();
  const stylesXml = buildStylesXml();
  const contentTypesXml = buildContentTypesXml();

  const files = [
    { path: '[Content_Types].xml', data: contentTypesXml },
    { path: '_rels/.rels', data: relsRootXml },
    { path: 'xl/workbook.xml', data: workbookXml },
    { path: 'xl/_rels/workbook.xml.rels', data: workbookRelsXml },
    { path: 'xl/styles.xml', data: stylesXml },
    { path: 'xl/worksheets/sheet1.xml', data: worksheetXml },
  ];

  const buffer = createZipFile(files);
  fs.writeFileSync(outputPath, buffer);
}

function parseArgs(argv) {
  const args = { brands: [], output: 'emir_products.xlsx', searchTemplate: DEFAULT_SEARCH_TEMPLATE, delay: 0.75, maxPages: null, logLevel: 'info' };

  const tokens = [...argv];
  while (tokens.length > 0) {
    const token = tokens.shift();
    if (token === '--help' || token === '-h') {
      args.help = true;
      continue;
    }
    if (token === '--output') {
      if (tokens.length === 0) {
        throw new Error('--output requires a value');
      }
      args.output = tokens.shift();
      continue;
    }
    if (token === '--search-template') {
      if (tokens.length === 0) {
        throw new Error('--search-template requires a value');
      }
      args.searchTemplate = tokens.shift();
      continue;
    }
    if (token === '--delay') {
      if (tokens.length === 0) {
        throw new Error('--delay requires a value');
      }
      const value = Number(tokens.shift());
      if (!Number.isFinite(value) || value < 0) {
        throw new Error('--delay must be a positive number');
      }
      args.delay = value;
      continue;
    }
    if (token === '--max-pages') {
      if (tokens.length === 0) {
        throw new Error('--max-pages requires a value');
      }
      const value = Number(tokens.shift());
      if (!Number.isInteger(value) || value <= 0) {
        throw new Error('--max-pages must be a positive integer');
      }
      args.maxPages = value;
      continue;
    }
    if (token === '--log-level') {
      if (tokens.length === 0) {
        throw new Error('--log-level requires a value');
      }
      const value = tokens.shift().toLowerCase();
      if (!Object.prototype.hasOwnProperty.call(LOG_LEVELS, value)) {
        throw new Error('--log-level must be one of error, warn, info, debug');
      }
      args.logLevel = value;
      continue;
    }
    if (token.startsWith('--')) {
      throw new Error(`Unknown option ${token}`);
    }
    args.brands.push(token);
  }

  return args;
}

function showHelp() {
  const scriptName = path.basename(process.argv[1] || 'scrape_emir.js');
  console.log(`Usage: node ${scriptName} [options] <brand> [brand...]

Options:
  --output <path>           Where to store the resulting Excel file (default: emir_products.xlsx)
  --search-template <url>   URL template used to build listing pages (must contain {query})
  --delay <seconds>         Delay between HTTP requests (default: 0.75)
  --max-pages <number>      Optional limit for listing pages per brand
  --log-level <level>       One of error, warn, info, debug (default: info)
  -h, --help                Show this help message
`);
}

async function main(argv) {
  let args;
  try {
    args = parseArgs(argv);
  } catch (error) {
    console.error(`Argument error: ${error.message}`);
    showHelp();
    process.exitCode = 1;
    return;
  }

  if (args.help) {
    showHelp();
    return;
  }

  if (args.brands.length === 0) {
    console.error('At least one brand must be provided.');
    showHelp();
    process.exitCode = 1;
    return;
  }

  const logger = new Logger(args.logLevel);
  const scraper = new EmirScraper({
    brands: args.brands,
    searchTemplate: args.searchTemplate,
    delayMs: Math.max(0, args.delay * 1000),
    maxPages: args.maxPages,
    logger,
  });

  try {
    const products = await scraper.collect();
    const rows = products.map((product) => product.toRow());
    if (rows.length === 0) {
      logger.warn('No products matched the requested filters');
    }
    exportToXlsx(rows, args.output);
    logger.info(`Saved ${rows.length} products to ${args.output}`);
  } catch (error) {
    logger.error(error.message);
    process.exitCode = 1;
  }
}

if (require.main === module) {
  main(process.argv.slice(2));
}

module.exports = {
  EmirScraper,
  exportToXlsx,
  parseArgs,
  normalizeBrandName,
  isInStock,
};
