// A workbook shaped like an Indian e-commerce delivery dataset: one Orders fact table, its line
// items, payments, shipments and events, plus lookup tables (customers, products, sellers,
// couriers, campaigns) and a Calendar date dimension. Used to test Autopilot on many sheets.
import { createWorkbook, createSheet, createTable } from '../../workbook';
import type { Workbook } from '../../types';

let seed = 7;
const rnd = () => { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; };
const pick = <T,>(a: readonly T[]) => a[Math.floor(rnd() * a.length)];
const int = (a: number, b: number) => a + Math.floor(rnd() * (b - a + 1));
const day = (n: number) => { const d = new Date(Date.UTC(2024, 0, 1) + n * 86400000); return d.toISOString().slice(0, 10); };

const STATES = ['Maharashtra', 'Karnataka', 'Tamil Nadu', 'Delhi', 'Uttar Pradesh', 'Gujarat', 'West Bengal', 'Telangana', 'Rajasthan', 'Kerala'];
const CITIES = ['Mumbai', 'Pune', 'Bengaluru', 'Chennai', 'New Delhi', 'Lucknow', 'Ahmedabad', 'Kolkata', 'Hyderabad', 'Jaipur', 'Kochi'];
const REGIONS = ['North', 'South', 'East', 'West'];
const TIERS = ['Metro', 'Tier 2', 'Tier 3'];
const ZONES = ['Metro', 'Urban', 'Outer city', 'Remote'];
const CATS = ['Electronics', 'Fashion', 'Home', 'Beauty', 'Grocery', 'Sports'];
const PLATFORMS = ['App', 'Web', 'mWeb'];
const CHANNELS = ['Organic', 'Paid search', 'Social', 'Email', 'Referral'];

export interface Shape { orders: number; extraSheets?: number; /** extra sheets get their own column names (not copies) */ distinct?: boolean }

export function ecommerceWorkbook({ orders, extraSheets = 0, distinct = false }: Shape): Workbook {
  seed = 7;
  const nCust = Math.max(50, Math.round(orders / 4)), nProd = 300, nSeller = 80, nCourier = 8, nCamp = 20;
  const sheets: { name: string; rows: (string | number | null)[][] }[] = [];
  sheets.push({ name: 'Orders', rows: [['Order_ID', 'Customer_ID', 'Order_Date', 'Promised_Delivery_Date', 'City', 'State', 'Region', 'City_Tier', 'Delivery_Zone', 'Platform', 'Traffic_Channel', 'Gross_Item_Value_INR', 'Delivery_Lead_Days', 'Is_Express'],
    ...Array.from({ length: orders }, (_, i) => { const d = int(0, 600); const st = pick(STATES); return [`ORD${100000 + i}`, `CUS${int(1, nCust)}`, day(d), day(d + int(2, 9)), pick(CITIES), st, pick(REGIONS), pick(TIERS), pick(ZONES), pick(PLATFORMS), pick(CHANNELS), int(200, 40000), int(1, 12), rnd() < 0.2 ? 'Yes' : 'No']; })] });
  sheets.push({ name: 'Order_Items', rows: [['Order_Item_ID', 'Order_ID', 'Product_ID', 'Seller_ID', 'Quantity', 'Unit_Price_INR', 'Discount_INR'],
    ...Array.from({ length: Math.round(orders * 1.8) }, (_, i) => [`OI${i + 1}`, `ORD${100000 + int(0, orders - 1)}`, `PRD${int(1, nProd)}`, `SEL${int(1, nSeller)}`, int(1, 4), int(100, 20000), int(0, 500)])] });
  sheets.push({ name: 'Customers', rows: [['Customer_ID', 'Customer_Name', 'Gender', 'Age_Band', 'Signup_Date', 'Home_State', 'Segment'],
    ...Array.from({ length: nCust }, (_, i) => [`CUS${i + 1}`, `Customer ${i + 1}`, pick(['F', 'M']), pick(['18-24', '25-34', '35-44', '45+']), day(int(-400, 500)), pick(STATES), pick(['New', 'Regular', 'Loyal'])])] });
  sheets.push({ name: 'Products', rows: [['Product_ID', 'Product_Name', 'Category', 'Brand', 'List_Price_INR'],
    ...Array.from({ length: nProd }, (_, i) => [`PRD${i + 1}`, `Product ${i + 1}`, pick(CATS), `Brand ${int(1, 30)}`, int(100, 30000)])] });
  sheets.push({ name: 'Sellers', rows: [['Seller_ID', 'Seller_Name', 'Seller_State', 'Seller_Rating'],
    ...Array.from({ length: nSeller }, (_, i) => [`SEL${i + 1}`, `Seller ${i + 1}`, pick(STATES), Math.round((3 + rnd() * 2) * 10) / 10])] });
  sheets.push({ name: 'Payments', rows: [['Payment_ID', 'Order_ID', 'Payment_Method', 'Amount_INR', 'Payment_Status'],
    ...Array.from({ length: orders }, (_, i) => [`PAY${i + 1}`, `ORD${100000 + i}`, pick(['UPI', 'Card', 'COD', 'Wallet', 'Net banking']), int(200, 40000), pick(['Paid', 'Paid', 'Paid', 'Failed', 'Refunded'])])] });
  sheets.push({ name: 'Shipments', rows: [['Shipment_ID', 'Order_ID', 'Courier_ID', 'Ship_Date', 'Delivered_Date', 'Delay_Days', 'Delay_Band'],
    ...Array.from({ length: orders }, (_, i) => { const d = int(0, 600); const dl = int(0, 6); return [`SHP${i + 1}`, `ORD${100000 + i}`, `COU${int(1, nCourier)}`, day(d), day(d + int(1, 8) + dl), dl, dl === 0 ? 'On time' : dl < 3 ? '1-2 days' : '3+ days']; })] });
  sheets.push({ name: 'Tracking_Events', rows: [['Event_ID', 'Shipment_ID', 'Event_Time', 'Event_Type', 'Hub_City'],
    ...Array.from({ length: orders * 3 }, (_, i) => [`EV${i + 1}`, `SHP${int(1, orders)}`, day(int(0, 600)), pick(['Picked', 'In transit', 'Out for delivery', 'Delivered', 'Failed attempt']), pick(CITIES)])] });
  sheets.push({ name: 'Reviews', rows: [['Review_ID', 'Order_ID', 'Review_Date', 'Rating', 'CSAT_Score', 'NPS_Bucket'],
    ...Array.from({ length: Math.round(orders * 0.6) }, (_, i) => [`REV${i + 1}`, `ORD${100000 + int(0, orders - 1)}`, day(int(0, 600)), int(1, 5), int(1, 10), pick(['Promoter', 'Passive', 'Detractor'])])] });
  sheets.push({ name: 'Returns_Refunds', rows: [['Return_ID', 'Order_ID', 'Return_Date', 'Return_Reason', 'Refund_Amount_INR'],
    ...Array.from({ length: Math.round(orders * 0.1) }, (_, i) => [`RET${i + 1}`, `ORD${100000 + int(0, orders - 1)}`, day(int(0, 600)), pick(['Damaged', 'Wrong item', 'Late', 'Not needed']), int(100, 20000)])] });
  sheets.push({ name: 'Support_Tickets', rows: [['Ticket_ID', 'Order_ID', 'Opened_Date', 'Issue_Type', 'Priority', 'Resolution_Hours'],
    ...Array.from({ length: Math.round(orders * 0.15) }, (_, i) => [`TKT${i + 1}`, `ORD${100000 + int(0, orders - 1)}`, day(int(0, 600)), pick(['Delay', 'Refund', 'Damage', 'Payment']), pick(['Low', 'Medium', 'High']), int(1, 96)])] });
  sheets.push({ name: 'Fulfillment_Hubs', rows: [['Hub_ID', 'Hub_City', 'Hub_State', 'Capacity_Per_Day'],
    ...Array.from({ length: 25 }, (_, i) => [`HUB${i + 1}`, pick(CITIES), pick(STATES), int(500, 5000)])] });
  sheets.push({ name: 'Couriers', rows: [['Courier_ID', 'Courier_Name', 'Courier_Type'],
    ...Array.from({ length: nCourier }, (_, i) => [`COU${i + 1}`, `Courier ${i + 1}`, pick(['Own fleet', '3PL'])])] });
  sheets.push({ name: 'Campaigns', rows: [['Campaign_ID', 'Campaign_Name', 'Channel', 'Start_Date', 'Budget_INR'],
    ...Array.from({ length: nCamp }, (_, i) => [`CMP${i + 1}`, `Campaign ${i + 1}`, pick(CHANNELS), day(int(0, 600)), int(10000, 500000)])] });
  sheets.push({ name: 'Marketing_Daily', rows: [['Date', 'Campaign_ID', 'Spend_INR', 'Clicks', 'Conversions'],
    ...Array.from({ length: 600 }, (_, i) => [day(i), `CMP${int(1, nCamp)}`, int(1000, 50000), int(100, 5000), int(1, 200)])] });
  sheets.push({ name: 'Calendar', rows: [['Date', 'Year', 'Month', 'Month_Name', 'Quarter', 'Weekday', 'Is_Weekend'],
    ...Array.from({ length: 731 }, (_, i) => { const d = new Date(Date.UTC(2024, 0, 1) + i * 86400000); return [day(i), d.getUTCFullYear(), d.getUTCMonth() + 1, d.toLocaleString('en', { month: 'short', timeZone: 'UTC' }), `Q${Math.floor(d.getUTCMonth() / 3) + 1}`, d.toLocaleString('en', { weekday: 'short', timeZone: 'UTC' }), d.getUTCDay() % 6 === 0 ? 'Yes' : 'No']; })] });
  // more sheets of the same shapes (regional copies, monthly extracts) for the 40-sheet case
  for (let k = 0; k < extraSheets; k++) {
    const base = sheets[k % 11 === 0 ? 0 : k % 11];
    const head = distinct ? base.rows[0].map((h, j) => (j === 0 || /_ID$/.test(String(h)) ? h : `${h}_${k + 2}`)) : base.rows[0];
    sheets.push({ name: `${base.name}_${k + 2}`, rows: [head, ...base.rows.slice(1, 1 + Math.min(base.rows.length - 1, 2000))] });
  }
  let wb = createWorkbook('Indian_Ecommerce_Delivery_Customer_Satisfaction');
  wb = { ...wb, sheets: sheets.map(s => createSheet(s.name, s.rows)) };
  for (const s of sheets) {
    const sh = wb.sheets.find(x => x.name === s.name)!;
    wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: s.rows.length - 1, c2: s.rows[0].length - 1 }, s.name).wb;
  }
  return wb;
}
