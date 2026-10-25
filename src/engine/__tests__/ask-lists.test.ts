import { describe, it, expect, beforeAll } from 'vitest';
import { useStore } from '../../store/store';
import { sampleOf } from '../../io/samples';
import { converse, type Turn, type Reply } from '../assistant';
import type { Model } from '../model';

let model: Model;
beforeAll(() => { useStore.getState().openWorkbook(sampleOf('sales')); model = useStore.getState().model; });

/** Asks each question in turn, carrying the conversation on. */
function chat(...qs: string[]): Reply[] {
  const history: Turn[] = [];
  return qs.map(q => { const r = converse(q, model, { history })!; if (r) history.push({ question: q, reply: r }); return r; });
}

describe('Ask: names only, then a chart on request', () => {
  it.each(['name the products in a list', 'what are the products', 'which products do we sell', 'just the names of products please', 'enumerate products', 'list all the different products'])('"%s" lists the names with no chart', q => {
    const [r] = chat(q);
    expect(r.text).toBe('There are 8 products: Chair, Desk, Headset, Keyboard, Laptop, Monitor, Mouse and Printer.');
    expect(r.visual).toBeUndefined();
    expect(r.followUps[0]).toBe('Give graphical representation');
  });

  it('lists other columns, and keeps a filter', () => {
    expect(chat('list the regions')[0].text).toBe('There are 4 regions: East, North, South and West.');
    expect(chat('which regions are there')[0].text).toBe('There are 4 regions: East, North, South and West.');
    expect(chat('tell me the segments')[0].text).toMatch(/^There are 3 segments: /);
    expect(chat('what are the categories?')[0].text).toBe('There are 3 categories: Accessories, Electronics and Furniture.');
    const north = chat('list customers in the north region')[0];
    expect(north.text).toMatch(/^There are 12 customers in North: /);
  });

  it('says when there is nothing to list, and what can be listed', () => {
    const [r] = chat('name the countries in list');
    expect(r.text).toBe("There is no country column in this data, so I can't list countries.");
    expect(r.points[0]).toMatch(/Product, Customer, Region, Segment and Category/);
    expect(r.visual).toBeUndefined();
  });

  it('draws the list when asked, in the kind asked for', () => {
    const [, g, pie] = chat('name the products in a list', 'give graphical representation', 'show it as a pie chart');
    expect(g.visual?.type).toBe('column');
    expect(g.visual?.category[0].column).toBe('Product');
    expect(g.text).toMatch(/^Here is total revenue by product as a chart\. Printer has the highest/i);
    expect(pie.visual?.type).toBe('pie');
    expect(pie.visual?.category[0].column).toBe('Product');
    const [, c] = chat('list the customers', 'graph it');
    expect(c.visual?.category[0].column).toBe('Customer');
    const [, t] = chat('how many orders', 'show this as a chart');
    expect(t.visual?.category[0].dateLevel).toBe('yearMonth');
  });

  it('still ranks when numbers are asked for', () => {
    expect(chat('list the top 5 customers by revenue')[0].visual?.type).toBe('bar');
    expect(chat('name the customer with the highest revenue')[0].text).toMatch(/^Vikram Traders has the highest/);
  });

  it('makes the heat map asked for, and says when a thing is not in the data', () => {
    const [r] = chat('make a heat map showcasing the sales of mobile');
    expect(r.visual?.type).toBe('heatmap');
    expect(r.visual?.values[0].column).toBe('Revenue');
    expect(r.points[0]).toBe('I could not find "mobile" in this data, so this covers all of it.');
    const [h] = chat('make a heat map of revenue by product and month');
    expect(h.visual?.type).toBe('heatmap');
    expect(h.points.join(' ')).not.toMatch(/could not find/);
  });
});
