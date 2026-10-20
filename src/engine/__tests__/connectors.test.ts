import { describe, it, expect } from 'vitest';
import { flattenRecords, recordsToGrid, jsonRecords, parseJsonText, parseXml, xmlRecords, odataPage, odataEntitySets, cleanODataRecord, dataLinkUrl, sniffFormat, formatFromName } from '../../io/connectors';
import { bytesToFrame, linkToFrame } from '../../io/connectorSources';
import { describeSource, SOURCE_LABEL } from '../queries';

const enc = (s: string) => new TextEncoder().encode(s);

describe('nested JSON', () => {
  const orders = [
    { id: 1, customer: { name: 'Asha', address: { city: 'Pune' } }, tags: ['new', 'vip'], lines: [{ sku: 'A', qty: 2 }, { sku: 'B', qty: 1 }] },
    { id: 2, customer: { name: 'Ben', address: { city: 'Leeds' } }, tags: [], lines: [{ sku: 'C', qty: 5, extra: { note: 'gift' } }] },
    { id: 3, customer: null, lines: [] },
  ];

  it('flattens objects into dotted columns and lists of records into rows', () => {
    const rows = flattenRecords(orders);
    expect(rows).toHaveLength(4);
    expect(rows[0]).toEqual({ id: 1, 'customer.name': 'Asha', 'customer.address.city': 'Pune', tags: 'new, vip', 'lines.sku': 'A', 'lines.qty': 2 });
    expect(rows[1]['lines.sku']).toBe('B');
    expect(rows[1]['customer.name']).toBe('Asha');
    expect(rows[2]['lines.extra.note']).toBe('gift');
    expect(rows[3]).toEqual({ id: 3, customer: null });
  });

  it('keeps one row per record when expanding is off', () => {
    const rows = flattenRecords(orders, { expand: false });
    expect(rows).toHaveLength(3);
    expect(JSON.parse(rows[0].lines as string)).toHaveLength(2);
  });

  it('expands lists inside lists one level at a time', () => {
    const rows = flattenRecords([{ region: 'N', stores: [{ name: 's1', staff: [{ who: 'a' }, { who: 'b' }] }, { name: 's2', staff: [] }] }]);
    expect(rows.map(r => [r['stores.name'], r['stores.staff.who'] ?? null])).toEqual([['s1', 'a'], ['s1', 'b'], ['s2', null]]);
  });

  it('turns rows into a grid with every column', () => {
    expect(recordsToGrid([{ a: 1 }, { b: 'x', a: 2 }])).toEqual([['a', 'b'], ['1', ''], ['2', 'x']]);
  });

  it('finds the records and reads JSON Lines', () => {
    expect(jsonRecords({ meta: { n: 2 }, data: { items: [{ a: 1 }, { a: 2 }] } })).toEqual([{ a: 1 }, { a: 2 }]);
    expect(jsonRecords({ meta: { n: 2 }, data: { items: [{ a: 1 }] } }, 'data.items')).toEqual([{ a: 1 }]);
    expect(() => jsonRecords({}, 'nope')).toThrow(/not found/);
    expect(jsonRecords({ just: 'one' })).toEqual([{ just: 'one' }]);
    expect(parseJsonText('{"a":1}\n{"a":2}\n')).toEqual([{ a: 1 }, { a: 2 }]);
    expect(() => parseJsonText('{bad')).toThrow(/not valid JSON/);
  });

  it('types numbers and dates through the usual pipeline', async () => {
    const f = await bytesToFrame(enc(JSON.stringify({ rows: [{ day: '2024-03-05', amount: '12.5' }, { day: '2024-03-06', amount: 7 }] })), 'json', {}, 'dmy');
    expect(f.headers).toEqual(['day', 'amount']);
    expect(typeof f.rows[0][0]).toBe('number');
    expect(f.rows.map(r => r[1])).toEqual([12.5, 7]);
  });
});

describe('XML', () => {
  const xml = `<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE catalog [ <!ENTITY x "y"> ]>
<!-- books -->
<ns:catalog xmlns:ns="urn:x">
  <ns:book id="b1" lang="en"><title>R &amp; D</title><price currency="EUR">10.50</price><author>A</author><author>B</author></ns:book>
  <ns:book id="b2"><title><![CDATA[<Less> & more]]></title><price>7</price></ns:book>
  <ns:book id="b3"/>
</ns:catalog>`;

  it('parses elements, attributes, entities and CDATA', () => {
    const doc = parseXml(xml);
    const cat = doc.children[0];
    expect(cat.name).toBe('catalog');
    expect(cat.children.map(c => c.attrs.id)).toEqual(['b1', 'b2', 'b3']);
    expect(cat.children[0].children[0].text).toBe('R & D');
    expect(cat.children[1].children[0].text).toBe('<Less> & more');
  });

  it('finds the repeating element and makes rows', () => {
    const rows = flattenRecords(xmlRecords(parseXml(xml)));
    expect(rows).toHaveLength(3);
    expect(rows[0]).toMatchObject({ id: 'b1', lang: 'en', title: 'R & D', 'price.currency': 'EUR', 'price.value': '10.50', author: 'A, B' });
    expect(rows[1]).toMatchObject({ id: 'b2', title: '<Less> & more', price: '7' });
    expect(rows[2]).toEqual({ id: 'b3' });
  });

  it('uses a named element when asked', () => {
    expect(xmlRecords(parseXml(xml), 'catalog/book')).toHaveLength(3);
    expect(() => xmlRecords(parseXml(xml), 'movie')).toThrow(/No <movie>/);
  });

  it('reports broken XML plainly', () => {
    expect(() => parseXml('<a><b></a>')).toThrow(/does not match/);
    expect(() => parseXml('<a>')).toThrow(/never closed/);
    expect(() => parseXml('just text')).toThrow(/no elements/);
  });

  it('becomes a typed frame', async () => {
    const f = await bytesToFrame(enc(xml), 'xml', {}, 'dmy');
    expect(f.headers.slice(0, 3)).toEqual(['id', 'lang', 'title']);
    expect(f.rows.length).toBe(3);
  });
});

describe('OData', () => {
  it('reads v4 pages and follows nextLink', () => {
    const p = odataPage({ '@odata.context': 'x/$metadata#Products', value: [{ '@odata.etag': 'W/1', ID: 1, Name: 'Milk', Supplier: { Name: 'Cow Co' } }], '@odata.nextLink': 'Products?$skip=1' });
    expect(p.records).toEqual([{ ID: 1, Name: 'Milk', Supplier: { Name: 'Cow Co' } }]);
    expect(p.next).toBe('Products?$skip=1');
  });

  it('reads v2 verbose JSON with dates and deferred links', () => {
    const p = odataPage({ d: { results: [{ __metadata: { uri: 'u' }, ID: 1, Released: '/Date(1704067200000)/', Category: { __deferred: { uri: 'c' } }, Lines: { results: [{ __metadata: {}, Qty: 2 }] } }], __next: 'next-page' } });
    expect(p.records[0]).toEqual({ ID: 1, Released: '2024-01-01T00:00:00', Lines: [{ Qty: 2 }] });
    expect(p.next).toBe('next-page');
    expect(cleanODataRecord({ When: '/Date(0+0000)/' })).toEqual({ When: '1970-01-01T00:00:00' });
  });

  it('recognises a service root and errors', () => {
    expect(odataEntitySets({ '@odata.context': 'https://x/svc/$metadata', value: [{ name: 'Products', kind: 'EntitySet', url: 'Products' }, { name: 'Top', kind: 'FunctionImport', url: 'Top' }] })).toEqual(['Products']);
    expect(odataEntitySets({ d: { EntitySets: ['A', 'B'] } })).toEqual(['A', 'B']);
    expect(odataEntitySets({ value: [] })).toBeNull();
    expect(() => odataPage({ error: { code: '1', message: 'Bad filter' } })).toThrow('The feed said: Bad filter');
    expect(() => odataPage({ error: { message: { lang: 'en', value: 'No access' } } })).toThrow('No access');
  });
});

describe('links and formats', () => {
  it('turns share links into download links', () => {
    expect(dataLinkUrl('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pubhtml')).toBe('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pub?output=csv');
    expect(dataLinkUrl('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pubhtml?gid=7')).toBe('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pub?gid=7&output=csv&single=true');
    expect(dataLinkUrl('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pub?gid=0&single=true&output=csv')).toBe('https://docs.google.com/spreadsheets/d/e/2PACX-abc/pub?gid=0&single=true&output=csv');
    expect(dataLinkUrl('https://docs.google.com/spreadsheets/d/abc_123/edit#gid=42')).toBe('https://docs.google.com/spreadsheets/d/abc_123/export?format=csv&gid=42');
    expect(dataLinkUrl('https://1drv.ms/x/s!AbCd')).toBe('https://api.onedrive.com/v1.0/shares/u!aHR0cHM6Ly8xZHJ2Lm1zL3gvcyFBYkNk/root/content');
    expect(dataLinkUrl('https://contoso.sharepoint.com/:x:/g/personal/ana/EAbc?e=xyz')).toBe('https://contoso.sharepoint.com/:x:/g/personal/ana/EAbc?e=xyz&download=1');
    expect(dataLinkUrl('https://contoso.sharepoint.com/sites/f/_layouts/15/Doc.aspx?sourcedoc=%7B1%7D&action=default')).toBe('https://contoso.sharepoint.com/sites/f/_layouts/15/download.aspx?sourcedoc=%7B1%7D');
    expect(dataLinkUrl('example.com/data.xml')).toBe('https://example.com/data.xml');
  });

  it('tells formats apart by their first bytes, type and name', () => {
    expect(sniffFormat(enc('PAR1....'))).toBe('parquet');
    expect(sniffFormat(enc('SQLite format 3\u0000'))).toBe('sqlite');
    expect(sniffFormat(new Uint8Array([0x50, 0x4b, 3, 4]))).toBe('excel');
    expect(sniffFormat(enc('[{"a":1}]'))).toBe('json');
    expect(sniffFormat(enc('<?xml version="1.0"?><a/>'))).toBe('xml');
    expect(sniffFormat(enc('a,b\n1,2'), 'text/csv')).toBe('csv');
    expect(sniffFormat(enc('x'), 'application/json')).toBe('json');
    expect(formatFromName('Sales.NDJSON')).toBe('json');
    expect(formatFromName('shop.sqlite3')).toBe('sqlite');
    expect(formatFromName('notes.docx')).toBeNull();
  });

  it('reads a link (fetch stubbed) and refuses web pages', async () => {
    const real = globalThis.fetch;
    try {
      globalThis.fetch = (async () => new Response('Region,Sales\nNorth,10\nSouth,20\n', { headers: { 'content-type': 'text/csv' } })) as typeof fetch;
      const f = await linkToFrame({ kind: 'link', url: 'example.com/s.csv', format: 'auto' }, 'dmy');
      expect(f.headers).toEqual(['Region', 'Sales']);
      expect(f.rows).toEqual([['North', 10], ['South', 20]]);
      globalThis.fetch = (async () => new Response('<!doctype html><html></html>', { headers: { 'content-type': 'text/html' } })) as typeof fetch;
      await expect(linkToFrame({ kind: 'link', url: 'example.com/s', format: 'auto' }, 'dmy')).rejects.toThrow(/web page/);
      globalThis.fetch = (async () => new Response('nope', { status: 403 })) as typeof fetch;
      await expect(linkToFrame({ kind: 'link', url: 'example.com/s', format: 'auto' }, 'dmy')).rejects.toThrow(/403/);
    } finally { globalThis.fetch = real; }
  });

  it('describes the new sources', () => {
    expect(SOURCE_LABEL.odata).toBe('OData feed');
    expect(describeSource({ kind: 'file', fileName: 'shop.db', format: 'sqlite', table: 'orders' })).toBe('shop.db, orders');
    expect(describeSource({ kind: 'link', url: 'https://x/a.xml', format: 'xml' })).toBe('https://x/a.xml');
  });
});
