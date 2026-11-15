// A second set of questions, written after the sentence reader was built and never used to tune it:
// it measures how well Ask reads ways of asking it has not seen.
export const HELD_OUT: Record<string, string[]> = {
  'total sales': [
    'whats our total sales', 'sum of all sales please', 'how much revenue do we have',
    'Can you work out the grand total of sales for me?',
    'I need the combined sales figure for the whole dataset.',
    'What does revenue come to when you add everything up?',
  ],
  'total profit by region': [
    'profit per region', 'regions and their profit', 'give profit split by region',
    'Could you show me how much profit each region made?',
    'Please break the total profit down region by region.',
  ],
  'which region has the highest sales': [
    'region with most sales', 'which region sells the most', 'biggest region by revenue',
    'Which region is leading in terms of revenue?',
    'Can you tell me which region brought in the highest sales?',
  ],
  'which product has the lowest profit': [
    'product with lowest profit', 'which product earns least profit', 'weakest product on profit',
    'Which product brought in the smallest profit overall?',
    'Out of all our products, which one made the least profit?',
  ],
  'monthly sales trend': [
    'sales trend', 'monthly sales', 'sales month by month please',
    'Can you show me how sales moved over time?',
    'What has the trend in sales looked like across the months?',
  ],
  'average discount by category': [
    'average discount per category', 'mean discount by category', 'typical discount for each category',
    'What discount do we give on average in each category?',
  ],
  'how many orders are there': [
    'total orders', 'total number of orders', 'how many orders we have',
    'Could you count how many orders there are?',
  ],
  'top 5 customers by sales': [
    'top five customers', 'top 5 customers by revenue', 'five best customers by sales',
    'Who are the top five customers when it comes to sales?',
  ],
  'sales by category as a pie chart': [
    'pie chart of sales by category', 'sales by category pie chart',
    'Could you make a pie chart of sales for every category?',
  ],
  'sales in 2024': [
    'total sales in 2024', 'revenue in 2024', 'sales for the year 2024',
    'Can you tell me what our sales were in 2024?',
  ],
  'total sales for technology': [
    'sales for technology', 'technology revenue', 'total technology sales',
    'What did the Technology category bring in?',
  ],
  'sales 2023 vs 2024': [
    'sales 2023 versus 2024', '2024 vs 2023 sales', 'compare 2023 and 2024 sales',
    'How did 2024 sales compare to 2023 sales?',
  ],
};
