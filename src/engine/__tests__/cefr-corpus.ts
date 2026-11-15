// Questions about one sales table said at every level of English, from A1 (short, simple words) to C2
// (long, formal, hedged, nested). Each list holds ways of asking the question named by its key; Ask must
// give the same answer to each as to the key itself.
export const PARAPHRASES: Record<string, string[]> = {
  'total sales': [
    'sales total?', 'how much we sell', 'what is all the sales', 'how much money did we make from selling stuff',
    'Could you let me know what our overall sales figure comes to?',
    'I would be grateful if you could tell me the aggregate value of all sales recorded in this dataset.',
    'Taking every order into account, what does the sum of sales amount to?',
    'In total, how much revenue has been generated across all the orders we have on record?',
  ],
  'total profit by region': [
    'profit each region', 'how much profit every region make', 'show me profit for all regions',
    'Can you break down the profit by region for me?',
    'I\'d like to see how profit is distributed across the different regions.',
    'Would it be possible to see the total profit, split out region by region?',
    'For each of the regions, what is the total profit that has been earned?',
    'How does profit compare from one region to another?',
  ],
  'which region has the highest sales': [
    'best region sales', 'which region sell most', 'top region by sales', 'what region is number one for sales',
    'Which of our regions brings in the most sales?',
    'Out of all the regions, which one has generated the greatest volume of sales?',
    'If you had to name the region that leads on sales, which would it be?',
    'I\'m curious which region turns out to be the strongest performer in terms of sales.',
    'Which region contributes the largest share of our sales revenue?',
  ],
  'which product has the lowest profit': [
    'worst product profit', 'product with least profit', 'which product make least money',
    'Which product is the least profitable?',
    'Among all the products, which one has delivered the smallest profit?',
    'Could you identify the product that performs worst when it comes to profit?',
    'What product is dragging profit down the most?',
  ],
  'monthly sales trend': [
    'sales every month', 'sales over time', 'how sales go month by month', 'show sales by month',
    'How have sales developed over the months?',
    'I want to understand how our sales have evolved on a month-to-month basis.',
    'Could you show me the trajectory of sales across the months covered by the data?',
  ],
  'average discount by category': [
    'avg discount each category', 'discount average for categories', 'what discount on average per category',
    'On average, how much discount is given in each category?',
    'What is the typical discount offered within each product category?',
    'Could you tell me the mean discount for every category we sell in?',
  ],
  'how many orders are there': [
    'number of orders', 'how many order', 'count orders', 'orders count?',
    'How many orders do we have in total?',
    'What is the total number of orders that have been placed?',
    'Could you tell me how many individual orders appear in this data?',
  ],
  'top 5 customers by sales': [
    'best 5 customers', '5 biggest customers', 'top five customers sales',
    'Who are our five largest customers by sales?',
    'Which five customers have spent the most with us?',
    'Could you list the five customers responsible for the highest sales?',
    'I\'d like to know who our top five customers are in terms of revenue.',
  ],
  'sales by category as a pie chart': [
    'pie of sales by category', 'make pie chart sales category', 'category sales pie',
    'Can you draw a pie chart showing sales for each category?',
    'Please create a pie chart that breaks sales down by category.',
    'I would like a pie chart illustrating how sales are split across the categories.',
  ],
  'profit by region as a bar chart': [
    'bar chart profit region', 'make bar chart of profit per region', 'region profit bars',
    'Could you plot profit by region in a bar chart?',
    'Please visualise the profit of each region using bars.',
    'Draw me a bar graph comparing profit across regions.',
  ],
  'sales in 2024': [
    'sales 2024', '2024 sales', 'how much we sold in 2024', 'what were sales in 2024',
    'How much did we sell during 2024?',
    'What was the total value of sales for the year 2024?',
    'Looking only at 2024, what do sales add up to?',
  ],
  'total sales for technology': [
    'technology sales', 'sales of technology', 'how much technology sold',
    'How much have we sold in the Technology category?',
    'What is the sales figure for Technology alone?',
    'If we only consider the Technology category, what do total sales come to?',
  ],
  'sales 2023 vs 2024': [
    'compare sales 2023 2024', '2023 vs 2024 sales', 'sales this year compared to last year',
    'How do sales in 2024 compare with 2023?',
    'Did we sell more in 2024 than we did in 2023?',
    'What is the difference in sales between 2023 and 2024?',
  ],
};
