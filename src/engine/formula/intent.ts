// Plain-English formula help, fully offline.
//
// suggestFunctions("biggestvalue") → MAX, ("weighted average") → SUMPRODUCT/SUM,
// ("vlokup") → VLOOKUP. fixFormula() looks at a formula that fails to parse or
// returns an error and proposes corrected formulas ("use this instead"), plus
// tips that swap an older pattern for a better one (VLOOKUP → XLOOKUP,
// A1+A2+A3 → SUM, IF(ISERROR(x),…) → IFERROR).

import { CellError, isError, type Value } from '../types';
import { parse, tokenize, type Token } from './parser';
import { registry, allFunctionNames } from './functions';
import { MORE_INTENTS } from './intent-words';
import { FUNCTION_HELP } from './help';

export interface FunctionIdea {
  fn: string;
  /** text to insert after "=" in place of the typed words */
  insert: string;
  /** one line: what it does for the words typed */
  why: string;
  example?: string;
  score: number;
}

interface Intent { fn: string; words: string[]; why: string; example?: string; insert?: string }

// Each phrase is something a person might type instead of the function name.
const BASE_INTENTS: Intent[] = [
  // totals and averages
  { fn: 'SUM', words: ['sum', 'total', 'add', 'add up', 'addition', 'grand total', 'summation', 'plus', 'overall'], why: 'Adds numbers together', example: '=SUM(B2:B100)' },
  { fn: 'AVERAGE', words: ['average', 'mean', 'avg', 'typical', 'arithmetic mean'], why: 'Average (mean) of numbers', example: '=AVERAGE(B2:B100)' },
  { fn: 'SUMPRODUCT', words: ['weighted average', 'weighted mean', 'weighted avg', 'weight average', 'weighted'], why: 'Weighted average: values × weights ÷ total weight', example: '=SUMPRODUCT(B2:B10, C2:C10)/SUM(C2:C10)' },
  { fn: 'SUMPRODUCT', words: ['sumproduct', 'multiply and add', 'dot product', 'multiply then sum', 'price times quantity'], why: 'Multiplies matching items and adds the results', example: '=SUMPRODUCT(B2:B10, C2:C10)' },
  { fn: 'PRODUCT', words: ['multiply', 'product', 'times', 'multiplication'], why: 'Multiplies numbers together', example: '=PRODUCT(B2:B5)' },
  { fn: 'SUBTOTAL', words: ['subtotal', 'visible only', 'filtered total', 'total of visible', 'sum visible'], why: 'Total that ignores rows hidden by a filter', example: '=SUBTOTAL(109, B2:B100)' },
  // biggest / smallest
  { fn: 'MAX', words: ['biggest', 'largest', 'highest', 'maximum', 'max', 'greatest', 'top value', 'peak', 'most', 'best', 'max value', 'highest value', 'biggest number', 'largest number'], why: 'Largest value', example: '=MAX(B2:B100)' },
  { fn: 'MIN', words: ['smallest', 'lowest', 'minimum', 'min', 'least', 'bottom value', 'cheapest', 'worst', 'min value', 'lowest value', 'smallest number'], why: 'Smallest value', example: '=MIN(B2:B100)' },
  { fn: 'LARGE', words: ['second largest', 'second biggest', 'second highest', 'nth largest', 'kth largest', 'top n', 'top 3', 'top 5', 'third largest', '2nd largest', '2nd highest'], why: 'The k-th largest value', example: '=LARGE(B2:B100, 2)' },
  { fn: 'SMALL', words: ['second smallest', 'second lowest', 'nth smallest', 'kth smallest', 'bottom n', '2nd smallest', '2nd lowest'], why: 'The k-th smallest value', example: '=SMALL(B2:B100, 2)' },
  { fn: 'MAXIFS', words: ['max if', 'largest where', 'highest where', 'biggest where', 'max where', 'maximum if'], why: 'Largest value among rows that match a condition', example: '=MAXIFS(C2:C100, A2:A100, "North")' },
  { fn: 'MINIFS', words: ['min if', 'smallest where', 'lowest where', 'min where', 'minimum if'], why: 'Smallest value among rows that match a condition', example: '=MINIFS(C2:C100, A2:A100, "North")' },
  // counting
  { fn: 'COUNTA', words: ['count', 'how many', 'number of', 'count items', 'count entries', 'count rows', 'count non empty', 'count filled', 'count all', 'count names', 'count text'], why: 'Counts cells that are not empty', example: '=COUNTA(A2:A100)' },
  { fn: 'COUNT', words: ['count numbers', 'how many numbers', 'count numeric', 'number count'], why: 'Counts cells that contain numbers', example: '=COUNT(B2:B100)' },
  { fn: 'COUNTBLANK', words: ['count blank', 'count empty', 'how many empty', 'how many blank', 'missing count', 'count missing', 'empty cells'], why: 'Counts empty cells', example: '=COUNTBLANK(A2:A100)' },
  { fn: 'COUNTIF', words: ['count if', 'count where', 'count matching', 'how many where', 'count condition', 'frequency', 'occurrences', 'how many times', 'count occurrences', 'count of each'], why: 'Counts cells that meet a condition', example: '=COUNTIF(A2:A100, "Raju")' },
  { fn: 'COUNTIFS', words: ['count ifs', 'count multiple conditions', 'count where and', 'count with two conditions'], why: 'Counts rows that meet several conditions', example: '=COUNTIFS(A2:A100, "North", C2:C100, ">100")' },
  { fn: 'SUMIF', words: ['sum if', 'sum where', 'total where', 'conditional sum', 'sum matching', 'total for', 'total if', 'add if'], why: 'Adds the cells that meet a condition', example: '=SUMIF(A2:A100, "North", C2:C100)' },
  { fn: 'SUMIFS', words: ['sum ifs', 'sum multiple conditions', 'total with conditions', 'sum where and', 'sum with two conditions'], why: 'Adds the cells that meet several conditions', example: '=SUMIFS(C2:C100, A2:A100, "North", B2:B100, "Pens")' },
  { fn: 'AVERAGEIF', words: ['average if', 'average where', 'mean where', 'conditional average'], why: 'Average of cells that meet a condition', example: '=AVERAGEIF(A2:A100, "North", C2:C100)' },
  { fn: 'AVERAGEIFS', words: ['average ifs', 'average multiple conditions'], why: 'Average of cells that meet several conditions', example: '=AVERAGEIFS(C2:C100, A2:A100, "North", B2:B100, "Pens")' },
  // statistics
  { fn: 'MEDIAN', words: ['median', 'middle value', 'middle number', 'midpoint'], why: 'The middle value', example: '=MEDIAN(B2:B100)' },
  { fn: 'MODE', words: ['mode', 'most common', 'most frequent', 'repeated most', 'most repeated', 'most often'], why: 'Most frequent number', example: '=MODE(B2:B100)' },
  { fn: 'STDEV', words: ['standard deviation', 'std dev', 'stdev', 'spread', 'volatility', 'deviation', 'sd'], why: 'Standard deviation (spread) of a sample', example: '=STDEV(B2:B100)' },
  { fn: 'VAR', words: ['variance'], why: 'Variance of a sample', example: '=VAR(B2:B100)' },
  { fn: 'RANK', words: ['rank', 'ranking', 'position in list', 'standing', 'leaderboard', 'place'], why: 'Rank of a number in a list', example: '=RANK(B2, $B$2:$B$100)' },
  { fn: 'PERCENTILE', words: ['percentile', '90th percentile', 'p90', 'p95'], why: 'Value at a percentile', example: '=PERCENTILE(B2:B100, 0.9)' },
  { fn: 'QUARTILE', words: ['quartile', 'quarter split'], why: 'Quartile of a data set', example: '=QUARTILE(B2:B100, 1)' },
  { fn: 'CORREL', words: ['correlation', 'correlate', 'relationship between', 'relation'], why: 'Correlation between two columns', example: '=CORREL(B2:B100, C2:C100)' },
  { fn: 'FORECAST.LINEAR', words: ['forecast', 'predict', 'prediction', 'projection', 'project', 'estimate future', 'future value of trend', 'extrapolate'], why: 'Predicts a value along a straight-line trend', example: '=FORECAST.LINEAR(13, B2:B13, A2:A13)' },
  { fn: 'SLOPE', words: ['slope', 'rate of change', 'gradient'], why: 'Slope of the trend line', example: '=SLOPE(B2:B13, A2:A13)' },
  // rounding and maths
  { fn: 'ROUND', words: ['round', 'round off', 'nearest', 'round to', 'two decimals', '2 decimals'], why: 'Rounds to a number of decimals', example: '=ROUND(B2, 2)' },
  { fn: 'ROUNDUP', words: ['round up', 'ceiling up', 'always up'], why: 'Rounds up, away from zero', example: '=ROUNDUP(B2, 0)' },
  { fn: 'ROUNDDOWN', words: ['round down', 'always down'], why: 'Rounds down, toward zero', example: '=ROUNDDOWN(B2, 0)' },
  { fn: 'MROUND', words: ['round to multiple', 'nearest 5', 'nearest 10', 'nearest multiple'], why: 'Rounds to the nearest multiple', example: '=MROUND(B2, 5)' },
  { fn: 'INT', words: ['whole number', 'integer', 'integer part', 'remove decimals', 'drop decimals'], why: 'Whole-number part', example: '=INT(B2)' },
  { fn: 'ABS', words: ['absolute', 'absolute value', 'positive', 'remove minus', 'without sign', 'make positive'], why: 'Value without its sign', example: '=ABS(B2)' },
  { fn: 'MOD', words: ['remainder', 'modulo', 'modulus', 'left over', 'even or odd'], why: 'Remainder after division', example: '=MOD(B2, 2)' },
  { fn: 'POWER', words: ['power', 'exponent', 'raise to', 'squared', 'cubed', 'to the power'], why: 'A number raised to a power', example: '=POWER(B2, 2)' },
  { fn: 'SQRT', words: ['square root', 'root', 'sqrt'], why: 'Square root', example: '=SQRT(B2)' },
  { fn: 'RANDBETWEEN', words: ['random between', 'random number', 'random integer', 'dice', 'random whole'], why: 'Random whole number between two numbers', example: '=RANDBETWEEN(1, 100)' },
  { fn: 'RAND', words: ['random', 'random decimal'], why: 'Random number between 0 and 1', example: '=RAND()' },
  { fn: 'RRI', words: ['cagr', 'compound annual growth', 'growth rate', 'annual growth', 'compound growth'], why: 'Compound annual growth rate (CAGR)', example: '=RRI(5, B2, B7)' },
  // logic
  { fn: 'IF', words: ['if', 'if then', 'condition', 'check whether', 'check if', 'when', 'otherwise', 'either or', 'pass fail', 'yes or no'], why: 'One result when a test is true, another when false', example: '=IF(B2>=50, "Pass", "Fail")' },
  { fn: 'IFS', words: ['multiple conditions', 'many ifs', 'nested if', 'several conditions', 'grade', 'grades', 'bands', 'slab', 'slabs'], why: 'Checks conditions in order; no nesting needed', example: '=IFS(B2>=90, "A", B2>=75, "B", TRUE, "C")' },
  { fn: 'IFERROR', words: ['if error', 'hide error', 'replace error', 'catch error', 'ignore error', 'error handling', 'no error', 'avoid error', 'remove error', 'div 0', 'divide by zero'], why: 'Shows something else instead of an error', example: '=IFERROR(B2/C2, 0)' },
  { fn: 'AND', words: ['and', 'all true', 'both', 'all conditions'], why: 'TRUE when every condition is true', example: '=AND(B2>0, C2>0)' },
  { fn: 'OR', words: ['or', 'any true', 'either', 'any condition'], why: 'TRUE when any condition is true', example: '=OR(B2="A", B2="B")' },
  { fn: 'NOT', words: ['not', 'opposite', 'reverse'], why: 'Flips TRUE and FALSE', example: '=NOT(ISBLANK(A2))' },
  { fn: 'SWITCH', words: ['switch', 'map values', 'case', 'translate codes', 'code to name'], why: 'Picks a result by matching a value', example: '=SWITCH(A2, "N", "North", "S", "South", "Other")' },
  { fn: 'CHOOSE', words: ['choose', 'pick nth', 'select by number'], why: 'Picks a value by its position', example: '=CHOOSE(2, "Low", "Mid", "High")' },
  // lookup and reference
  { fn: 'XLOOKUP', words: ['lookup', 'look up', 'find value', 'search value', 'fetch', 'get value from', 'find matching', 'match value', 'pull', 'pull value', 'bring value', 'map', 'price of', 'find price', 'lookup value', 'find in table', 'retrieve'], why: 'Finds a value and returns the matching item from another column', example: '=XLOOKUP(E2, A2:A100, C2:C100, "Not found")' },
  { fn: 'VLOOKUP', words: ['vertical lookup', 'vlookup'], why: 'Looks down the first column of a table', example: '=VLOOKUP(E2, A2:C100, 3, FALSE)' },
  { fn: 'HLOOKUP', words: ['horizontal lookup', 'hlookup'], why: 'Looks across the first row of a table', example: '=HLOOKUP(E1, A1:M3, 2, FALSE)' },
  { fn: 'INDEX', words: ['index', 'value at position', 'nth item', 'item at'], why: 'Value at a row/column position', example: '=INDEX(C2:C100, 5)' },
  { fn: 'MATCH', words: ['position of', 'where is', 'find position', 'locate', 'which row'], why: 'Position of a value in a list', example: '=MATCH("Raju", A2:A100, 0)' },
  { fn: 'FILTER', words: ['filter', 'rows where', 'only rows', 'extract matching', 'keep where', 'subset', 'show only', 'all rows for', 'list where'], why: 'Returns only the rows that meet a condition', example: '=FILTER(A2:C100, A2:A100="Raju")' },
  { fn: 'UNIQUE', words: ['unique', 'distinct', 'remove duplicates', 'dedupe', 'no duplicates', 'different values', 'list of unique', 'without duplicates'], why: 'List of distinct values', example: '=UNIQUE(A2:A100)' },
  { fn: 'SORT', words: ['sort', 'order', 'arrange', 'ascending', 'descending', 'alphabetical', 'a to z', 'z to a'], why: 'Sorts a range', example: '=SORT(A2:C100, 3, -1)' },
  { fn: 'SORTBY', words: ['sort by', 'order by', 'sort using'], why: 'Sorts a range by another range', example: '=SORTBY(A2:A100, C2:C100, -1)' },
  { fn: 'TRANSPOSE', words: ['transpose', 'flip', 'swap rows and columns', 'rotate', 'rows to columns', 'columns to rows'], why: 'Turns rows into columns', example: '=TRANSPOSE(A1:D5)' },
  { fn: 'SEQUENCE', words: ['sequence', 'series', 'serial numbers', 'numbers 1 to', 'list of numbers', 'number list', 'auto number', 'row numbers'], why: 'A list of consecutive numbers', example: '=SEQUENCE(10)' },
  { fn: 'TOCOL', words: ['flatten', 'to one column', 'stack into column'], why: 'Puts a range into one column', example: '=TOCOL(A1:D5)' },
  { fn: 'VSTACK', words: ['stack', 'append tables', 'combine tables', 'append rows', 'union'], why: 'Stacks ranges on top of each other', example: '=VSTACK(Sheet1!A2:C10, Sheet2!A2:C10)' },
  // text
  { fn: 'CONCAT', words: ['join', 'combine', 'merge text', 'concatenate', 'append text', 'stitch', 'full name', 'join text', 'combine text', 'first and last name'], why: 'Joins text together', example: '=CONCAT(A2, " ", B2)' },
  { fn: 'TEXTJOIN', words: ['join with comma', 'join with separator', 'combine with delimiter', 'comma separated', 'join list'], why: 'Joins text with a separator', example: '=TEXTJOIN(", ", TRUE, A2:A10)' },
  { fn: 'LEFT', words: ['first characters', 'left part', 'first letters', 'first letter', 'initials', 'starting characters', 'prefix'], why: 'Characters from the start of text', example: '=LEFT(A2, 3)' },
  { fn: 'RIGHT', words: ['last characters', 'right part', 'last letters', 'ending characters', 'suffix', 'last digits'], why: 'Characters from the end of text', example: '=RIGHT(A2, 4)' },
  { fn: 'MID', words: ['middle characters', 'substring', 'extract text', 'part of text', 'characters from'], why: 'Characters from the middle of text', example: '=MID(A2, 2, 3)' },
  { fn: 'LEN', words: ['length', 'number of characters', 'character count', 'how long', 'count characters', 'text length'], why: 'Number of characters', example: '=LEN(A2)' },
  { fn: 'TRIM', words: ['remove spaces', 'extra spaces', 'clean spaces', 'trim', 'strip spaces', 'trailing spaces'], why: 'Removes extra spaces', example: '=TRIM(A2)' },
  { fn: 'CLEAN', words: ['clean', 'remove line breaks', 'non printable'], why: 'Removes non-printable characters', example: '=CLEAN(A2)' },
  { fn: 'UPPER', words: ['uppercase', 'upper case', 'capital letters', 'caps', 'all caps', 'capitals'], why: 'Converts text to UPPER CASE', example: '=UPPER(A2)' },
  { fn: 'LOWER', words: ['lowercase', 'lower case', 'small letters'], why: 'Converts text to lower case', example: '=LOWER(A2)' },
  { fn: 'PROPER', words: ['title case', 'capitalize', 'capitalise', 'proper case', 'name case', 'first letter capital'], why: 'Capitalises Each Word', example: '=PROPER(A2)' },
  { fn: 'SUBSTITUTE', words: ['replace text', 'swap text', 'change text', 'substitute', 'replace word', 'find and replace', 'remove character'], why: 'Replaces text inside text', example: '=SUBSTITUTE(A2, "-", "")' },
  { fn: 'SEARCH', words: ['find text', 'position of text', 'contains', 'includes', 'has text', 'search text'], why: 'Position of text inside text (not case-sensitive)', example: '=ISNUMBER(SEARCH("raju", A2))' },
  { fn: 'TEXT', words: ['format as text', 'format number', 'format date', 'date to text', 'number to text', 'month name', 'day name'], why: 'Formats a number or date as text', example: '=TEXT(A2, "mmm yyyy")' },
  { fn: 'VALUE', words: ['text to number', 'convert to number', 'number from text', 'make number', 'to number'], why: 'Turns number-looking text into a number', example: '=VALUE(A2)' },
  { fn: 'TEXTSPLIT', words: ['split', 'split text', 'separate', 'break apart', 'split by comma', 'text to columns'], why: 'Splits text into cells', example: '=TEXTSPLIT(A2, ",")' },
  { fn: 'TEXTBEFORE', words: ['text before', 'before comma', 'first name', 'before space', 'username from email'], why: 'Text before a delimiter', example: '=TEXTBEFORE(A2, " ")' },
  { fn: 'TEXTAFTER', words: ['text after', 'after comma', 'last name', 'after space', 'domain from email'], why: 'Text after a delimiter', example: '=TEXTAFTER(A2, "@")' },
  { fn: 'REPT', words: ['repeat', 'repeat text', 'in cell bar'], why: 'Repeats text', example: '=REPT("■", B2/10)' },
  { fn: 'EXACT', words: ['exact match', 'case sensitive compare', 'same text'], why: 'Case-sensitive comparison', example: '=EXACT(A2, B2)' },
  // dates
  { fn: 'TODAY', words: ['today', 'current date', 'todays date', 'date today', 'date now'], why: "Today's date", example: '=TODAY()' },
  { fn: 'NOW', words: ['now', 'current time', 'timestamp', 'date and time now', 'time now'], why: 'Current date and time', example: '=NOW()' },
  { fn: 'DATE', words: ['make date', 'build date', 'create date', 'date from parts'], why: 'Builds a date from year, month and day', example: '=DATE(2026, 3, 31)' },
  { fn: 'YEAR', words: ['year of', 'which year', 'extract year', 'get year', 'year from date'], why: 'Year of a date', example: '=YEAR(A2)' },
  { fn: 'MONTH', words: ['month of', 'which month', 'extract month', 'get month', 'month number'], why: 'Month number of a date', example: '=MONTH(A2)' },
  { fn: 'DAY', words: ['day of month', 'extract day', 'get day', 'day number'], why: 'Day of the month', example: '=DAY(A2)' },
  { fn: 'WEEKDAY', words: ['day of week', 'weekday', 'which day', 'weekend'], why: 'Day of the week as a number', example: '=WEEKDAY(A2, 2)' },
  { fn: 'WEEKNUM', words: ['week number', 'which week', 'week of year'], why: 'Week number of the year', example: '=WEEKNUM(A2)' },
  { fn: 'EDATE', words: ['add months', 'months later', 'months from', 'months before', 'plus months', 'due date'], why: 'Date a number of months away', example: '=EDATE(A2, 3)' },
  { fn: 'EOMONTH', words: ['end of month', 'last day of month', 'month end', 'eom'], why: 'Last day of a month', example: '=EOMONTH(A2, 0)' },
  { fn: 'DATEDIF', words: ['age', 'years between', 'difference between dates', 'months between', 'date difference', 'how old', 'tenure', 'experience', 'years of service', 'time between'], why: 'Years, months or days between two dates', example: '=DATEDIF(A2, TODAY(), "Y")' },
  { fn: 'DAYS', words: ['days between', 'number of days', 'days left', 'days until', 'days since', 'day difference'], why: 'Days between two dates', example: '=DAYS(B2, A2)' },
  { fn: 'NETWORKDAYS', words: ['working days', 'business days', 'workdays between', 'weekdays between', 'work days'], why: 'Working days between two dates', example: '=NETWORKDAYS(A2, B2)' },
  { fn: 'WORKDAY', words: ['add working days', 'business day after', 'add business days', 'deadline'], why: 'Date after a number of working days', example: '=WORKDAY(A2, 10)' },
  { fn: 'YEARFRAC', words: ['fraction of year', 'years as decimal', 'part of year'], why: 'Fraction of a year between two dates', example: '=YEARFRAC(A2, B2)' },
  { fn: 'HOUR', words: ['hour of', 'extract hour', 'get hour'], why: 'Hour of a time', example: '=HOUR(A2)' },
  { fn: 'MINUTE', words: ['minute of', 'extract minute', 'get minute'], why: 'Minute of a time', example: '=MINUTE(A2)' },
  // finance
  { fn: 'PMT', words: ['loan payment', 'emi', 'installment', 'instalment', 'monthly payment', 'mortgage', 'loan emi', 'repayment'], why: 'Payment per period for a loan', example: '=PMT(9%/12, 60, -500000)' },
  { fn: 'FV', words: ['future value', 'maturity amount', 'compound interest', 'savings growth', 'sip value', 'investment value'], why: 'Future value of an investment', example: '=FV(8%/12, 120, -5000)' },
  { fn: 'PV', words: ['present value', 'current worth', 'discounted value'], why: 'Present value of future payments', example: '=PV(8%/12, 120, -5000)' },
  { fn: 'NPV', words: ['net present value', 'npv', 'discounted cash flow', 'dcf'], why: 'Net present value of cash flows', example: '=NPV(10%, B2:B6)' },
  { fn: 'IRR', words: ['internal rate of return', 'irr', 'return rate', 'rate of return'], why: 'Internal rate of return', example: '=IRR(B2:B7)' },
  { fn: 'XIRR', words: ['xirr', 'irregular returns', 'return with dates', 'mutual fund return'], why: 'Rate of return for dated cash flows', example: '=XIRR(B2:B7, A2:A7)' },
  { fn: 'RATE', words: ['interest rate', 'rate per period', 'what rate'], why: 'Interest rate per period', example: '=RATE(60, -10000, 500000)' },
  { fn: 'NPER', words: ['number of periods', 'how many payments', 'how many months to pay'], why: 'Number of payment periods', example: '=NPER(9%/12, -10000, 500000)' },
  { fn: 'SLN', words: ['depreciation', 'straight line', 'straight line depreciation'], why: 'Straight-line depreciation', example: '=SLN(100000, 10000, 5)' },
  // currency (MeeBI)
  { fn: 'FXCONVERT', words: ['dollar to rupee', 'convert currency', 'currency conversion', 'euro to dollar', 'forex', 'exchange', 'convert money', 'in dollars', 'in rupees', 'currency'], why: 'Converts an amount between currencies (rates refresh when you ask)', example: '=EXCHANGERATE(B2, "Dollar", "Rupee")' },
  { fn: 'EXCHANGERATE', words: ['exchange rate', 'exhcange rate', 'exchangerate', 'currency rate', 'rupee to dollar', 'fx rate', 'conversion rate', 'convert currency', 'forex rate', 'rate of dollar', 'inr to usd', 'usd to inr'], why: 'Exchange rate between currencies (e.g. Rupee, Dollar) or converts an amount', example: '=EXCHANGERATE("Rupee", "Dollar")' },
  { fn: 'FXRATE', words: ['fx rate', 'conversion rate', 'currency rate', 'forex rate'], why: 'Exchange rate between two currencies', example: '=EXCHANGERATE("USD", "INR")' },
  // information
  { fn: 'ISBLANK', words: ['is empty', 'is blank', 'blank check', 'empty check', 'check empty'], why: 'TRUE if the cell is empty', example: '=ISBLANK(A2)' },
  { fn: 'ISNUMBER', words: ['is number', 'is numeric', 'check number'], why: 'TRUE if the value is a number', example: '=ISNUMBER(A2)' },
  { fn: 'ISTEXT', words: ['is text', 'check text'], why: 'TRUE if the value is text', example: '=ISTEXT(A2)' },
  { fn: 'HYPERLINK', words: ['link', 'url', 'hyperlink', 'clickable link', 'web link'], why: 'A clickable link', example: '=HYPERLINK("https://example.com", "Open")' },
  { fn: 'LET', words: ['variable', 'name a value', 'reuse calculation'], why: 'Names parts of a formula so they are calculated once', example: '=LET(x, B2*C2, IF(x>100, x*0.9, x))' },
  { fn: 'LAMBDA', words: ['custom function', 'my own function', 'reusable formula'], why: 'Builds your own function', example: '=LAMBDA(x, x*1.18)(B2)' },
];

const INTENTS: Intent[] = [...BASE_INTENTS, ...MORE_INTENTS];

// Words that carry no meaning for picking a function.
const FILLER = new Set(['the', 'a', 'an', 'of', 'value', 'values', 'number', 'numbers', 'find', 'get', 'calculate', 'calc', 'give', 'me', 'what', 'is', 'in', 'column', 'columns', 'cell', 'cells', 'all', 'show', 'please', 'for', 'to', 'from', 'my', 'data', 'list', 'range', 'formula', 'function', 'want', 'i', 'need', 'do', 'make', 'compute', 'return', 'which', 'this', 'that', 'these']);

const norm = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9.]+/g, ' ').trim();

/** Levenshtein distance, capped for speed. */
export function editDistance(a: string, b: string, cap = 4): number {
  if (Math.abs(a.length - b.length) > cap) return cap + 1;
  let prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    let best = i;
    for (let j = 1; j <= b.length; j++) {
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1] && i > 1 && j > 1) cur[j] = Math.min(cur[j], prev[j - 2 < 0 ? 0 : j - 2] + 1); // transposition (approx.)
      if (cur[j] < best) best = cur[j];
    }
    if (best > cap) return cap + 1;
    prev = cur;
  }
  return prev[b.length];
}

let FN_NAMES: string[] | null = null;
const fnNames = () => (FN_NAMES ??= allFunctionNames());

/** Function names close to a misspelt one ("VLOKUP" → VLOOKUP). */
export function nearestFunctions(name: string, limit = 3): string[] {
  const up = name.toUpperCase();
  if (up.length < 2) return [];
  const cap = up.length <= 4 ? 1 : up.length <= 7 ? 2 : 3;
  return fnNames()
    .map(n => ({ n, d: editDistance(up, n, cap) }))
    .filter(x => x.d <= cap && x.n !== up)
    .sort((a, b) => a.d - b.d || Math.abs(a.n.length - up.length) - Math.abs(b.n.length - up.length) || a.n.length - b.n.length)
    .slice(0, limit)
    .map(x => x.n);
}

/**
 * Functions for words typed in plain English ("biggestvalue", "weighted average",
 * "count blank", "vlokup"), best first.
 */
export function suggestFunctions(query: string, limit = 6): FunctionIdea[] {
  const q = norm(query);
  if (q.replace(/ /g, '').length < 2) return [];
  const tokens = q.split(' ').filter(Boolean);
  const meaningful = tokens.filter(t => !FILLER.has(t));
  const joined = tokens.join('');
  const joinedMeaningful = meaningful.join('');
  const best = new Map<string, FunctionIdea>();
  const add = (idea: FunctionIdea) => {
    const cur = best.get(idea.fn);
    if (!cur || cur.score < idea.score) best.set(idea.fn, idea);
  };
  for (const it of INTENTS) {
    let score = 0;
    for (const w of it.words) {
      const pj = w.replace(/ /g, '');
      const pw = w.split(' ');
      let s = 0;
      if (joined === pj || joinedMeaningful === pj) s = 100;
      else if (pj.length >= 3 && (joined.startsWith(pj) || joinedMeaningful.startsWith(pj))) s = 80 + Math.min(10, pj.length);
      else if (joined.length >= 3 && pj.startsWith(joined)) s = 70 + Math.min(10, joined.length);
      else if (pj.length >= 4 && joined.includes(pj)) s = 72 + Math.min(10, pj.length);
      else if (pw.length > 1 && pw.every(p => tokens.includes(p))) s = 85;
      else if (pw.length === 1 && pj.length >= 3 && meaningful.includes(pj)) s = 78;
      else if (pj.length >= 5 && joinedMeaningful.length >= 5 && editDistance(joinedMeaningful, pj, 2) <= (pj.length >= 8 ? 2 : 1)) s = 66;
      if (s > score) score = s;
    }
    if (score > 0) add({ fn: it.fn, insert: it.insert ?? it.fn + '(', why: it.why, example: it.example, score });
  }
  // every other function is found through the words of its description
  if (meaningful.length && best.size < limit) {
    const stem = (w: string) => w.replace(/(ing|ies|es|s|ed)$/, '');
    const want = meaningful.filter(w => w.length >= 3).map(stem);
    if (want.length) {
      for (const h of Object.values(FUNCTION_HELP)) {
        if (best.has(h.name) || /not available|not possible|older name/i.test(h.desc)) continue;
        const words = new Set(norm(h.desc + ' ' + h.name).replace(/\./g, ' ').split(' ').filter(Boolean).map(stem));
        const hit = want.filter(w => words.has(w)).length;
        if (!hit) continue;
        const share = hit / want.length;
        if (share < 0.5) continue;
        // every word found ("hyperbolic sine" → SINH) beats a looser phrase match; shorter descriptions first
        const full = share === 1 && (hit >= 2 || want[0].length >= 6);
        const score = (full ? 85 : 40 + Math.round(share * 20)) - Math.min(6, Math.floor((words.size - hit) / 2));
        add({ fn: h.name, insert: h.name + '(', why: h.desc.replace(/\.$/, ''), example: undefined, score });
      }
    }
  }
  // the words may simply be a misspelt function name
  if (/^[a-z][a-z0-9.]*$/.test(joined)) {
    const up = joined.toUpperCase();
    if (!registry.has(up)) {
      nearestFunctions(up).forEach((n, i) => add({ fn: n, insert: n + '(', why: `Did you mean ${n}?`, score: 90 - i * 5 - editDistance(up, n) * 3 }));
    }
  }
  return [...best.values()].sort((a, b) => b.score - a.score).slice(0, limit);
}

// ── fixing formulas ──────────────────────────────────────────────────────

export interface FormulaFix {
  /** short headline: "Close the bracket", "Did you mean XLOOKUP?" */
  title: string;
  /** why, in one sentence */
  detail: string;
  /** corrected formula, when there is one to apply */
  formula?: string;
  kind: 'fix' | 'tip';
}

const parses = (f: string) => { try { parse(f.slice(1)); return true; } catch { return false; } };

function outsideQuotes(s: string, fn: (ch: string, i: number) => void) {
  let q = false;
  for (let i = 0; i < s.length; i++) { const ch = s[i]; if (ch === '"') q = !q; else if (!q) fn(ch, i); }
}

/** Candidate repairs for a formula that does not parse. */
function syntaxRepairs(f: string): FormulaFix[] {
  const out: FormulaFix[] = [];
  const push = (title: string, detail: string, formula: string) => {
    if (formula !== f && parses(formula) && !out.some(o => o.formula === formula)) out.push({ title, detail, formula, kind: 'fix' });
  };
  let body = f.slice(1);
  // Excel's = typed twice, maths symbols from other apps
  if (body.startsWith('=')) push('Remove the extra =', 'A formula starts with a single =.', '=' + body.replace(/^=+/, ''));
  if (/[×÷–−]/.test(body)) push('Use * and / for maths', 'Spreadsheets use * to multiply and / to divide.', '=' + body.replace(/×/g, '*').replace(/÷/g, '/').replace(/[–−]/g, '-'));
  // quotes
  const quotes = (body.match(/"/g) ?? []).length;
  if (quotes % 2) push('Close the quote', 'Text in a formula needs a closing ".', '=' + body + '"');
  if (/[“”‘’]/.test(body)) push('Use straight quotes', 'Curly quotes “ ” are not understood in formulas; use " instead.', '=' + body.replace(/[“”]/g, '"').replace(/[‘’]/g, "'"));
  // brackets
  let open = 0, extra = 0;
  outsideQuotes(body, ch => { if (ch === '(') open++; else if (ch === ')') { if (open) open--; else extra++; } });
  if (open > 0) push(`Close ${open === 1 ? 'the bracket' : `${open} brackets`}`, 'Every ( needs a matching ).', '=' + body + ')'.repeat(open));
  if (extra > 0) {
    let fixed = body;
    for (let k = 0; k < extra; k++) { const i = fixed.lastIndexOf(')'); fixed = fixed.slice(0, i) + fixed.slice(i + 1); }
    push('Remove the extra bracket', 'There is a ) without a matching (.', '=' + fixed);
  }
  // semicolons as separators (European Excel)
  let semis = 0;
  outsideQuotes(body, ch => { if (ch === ';') semis++; });
  if (semis) {
    let s = '';
    let q = false;
    for (const ch of body) { if (ch === '"') q = !q; s += !q && ch === ';' ? ',' : ch; }
    push('Use commas between arguments', 'Arguments are separated with commas: SUM(A1, B1).', '=' + s);
  }
  // trailing operator / comma
  if (/[+\-*/^&,=<>]\s*$/.test(body)) push('Remove the dangling operator', 'The formula ends with an operator that has nothing after it.', '=' + body.replace(/[+\-*/^&,=<>]+\s*$/, ''));
  // "SUM A1:A5" → SUM(A1:A5)
  const m = /^([A-Za-z][A-Za-z0-9.]*)\s+(\S.*)$/.exec(body);
  if (m && registry.has(m[1].toUpperCase())) push(`Put brackets around the ${m[1].toUpperCase()} arguments`, 'Functions take their inputs in brackets.', `=${m[1].toUpperCase()}(${m[2]})`);
  // two refs side by side "A1 B1" → most likely a missing operator
  if (/\b([A-Z]{1,3}\d+)\s+([A-Z]{1,3}\d+)\b/i.test(body)) push('Add the missing operator', 'Two references side by side need an operator such as + between them.', '=' + body.replace(/\b([A-Z]{1,3}\d+)\s+([A-Z]{1,3}\d+)\b/gi, '$1+$2'));
  // combinations: close brackets and quotes together
  if (!out.length) {
    let fixed = body.replace(/[“”]/g, '"').replace(/;/g, ',').replace(/[+\-*/^&,]+\s*$/, '');
    if ((fixed.match(/"/g) ?? []).length % 2) fixed += '"';
    let o = 0; outsideQuotes(fixed, ch => { if (ch === '(') o++; else if (ch === ')') o--; });
    if (o > 0) fixed += ')'.repeat(o);
    push('Repair the formula', 'Closes brackets and quotes and removes stray operators.', '=' + fixed);
  }
  return out;
}

function safeTokens(body: string): Token[] | null { try { return tokenize(body); } catch { return null; } }

/** Rewrites every call of `from(` to `to(` (outside quotes). */
function renameFunction(formula: string, from: string, to: string): string {
  const toks = safeTokens(formula.slice(1));
  if (!toks) return formula;
  return '=' + toks.map(t => (t.t === 'func' && t.v === from ? to + '(' : t.t === 'name' && t.v.toUpperCase() === from ? to : t.s)).join('');
}

/** Tips that turn a working-but-clumsy formula into a better one. */
function improvementTips(f: string): FormulaFix[] {
  const out: FormulaFix[] = [];
  const body = f.slice(1);
  // VLOOKUP(x, B2:E100, 3, FALSE) → XLOOKUP(x, B2:B100, D2:D100)
  const v = /^VLOOKUP\(\s*([^,]+?)\s*,\s*(\$?)([A-Z]{1,3})(\$?)(\d+)\s*:\s*(\$?)([A-Z]{1,3})(\$?)(\d+)\s*,\s*(\d+)\s*(?:,\s*(FALSE|0|TRUE|1)\s*)?\)$/i.exec(body);
  if (v) {
    const [, key, d1, c1, d2, r1, d3, , d4, r2, idx, exact] = v;
    const colNum = (s: string) => s.toUpperCase().split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
    const letters = (n: number) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
    const ret = letters(colNum(c1) + Number(idx) - 1);
    const approx = exact && /^(TRUE|1)$/i.test(exact) || exact === undefined;
    out.push({
      kind: 'tip', title: 'Use XLOOKUP instead of VLOOKUP',
      detail: `XLOOKUP keeps working when columns are inserted and can say "Not found" instead of #N/A.${approx ? ' Your VLOOKUP uses approximate match; this uses exact match.' : ''}`,
      formula: `=XLOOKUP(${key}, ${d1}${c1.toUpperCase()}${d2}${r1}:${d3}${c1.toUpperCase()}${d4}${r2}, ${d1}${ret}${d2}${r1}:${d3}${ret}${d4}${r2}, "Not found")`,
    });
  } else if (/\bVLOOKUP\(/i.test(body)) {
    out.push({ kind: 'tip', title: 'XLOOKUP is easier than VLOOKUP', detail: 'XLOOKUP(lookup, look_in, return_from, "Not found") needs no column number and never breaks when columns move.' });
  }
  // IF(ISERROR(x), y, x) → IFERROR(x, y)
  const ie = /^IF\(\s*ISERROR\((.+)\)\s*,\s*(.+?)\s*,\s*(.+)\)$/i.exec(body);
  if (ie && ie[1].replace(/\s/g, '') === ie[3].replace(/\s/g, '')) out.push({ kind: 'tip', title: 'Use IFERROR', detail: 'IFERROR does the same thing and calculates the expression only once.', formula: `=IFERROR(${ie[1]}, ${ie[2]})` });
  // A1+A2+A3+A4 → SUM(A1:A4)
  const plus = /^(\$?[A-Z]{1,3}\$?\d+)(\s*\+\s*\$?[A-Z]{1,3}\$?\d+){2,}$/i.exec(body.trim());
  if (plus) {
    const refs = body.split('+').map(s => s.trim().toUpperCase().replace(/\$/g, ''));
    const parts = refs.map(r => /^([A-Z]+)(\d+)$/.exec(r)!);
    const sameCol = parts.every(p => p[1] === parts[0][1]) && parts.every((p, i) => +p[2] === +parts[0][2] + i);
    const sameRow = parts.every(p => p[2] === parts[0][2]);
    out.push({ kind: 'tip', title: 'Use SUM', detail: 'SUM is shorter, and it skips text instead of returning #VALUE!.', formula: sameCol || sameRow && refs.length > 2 && isRun(parts.map(p => p[1])) ? `=SUM(${refs[0]}:${refs[refs.length - 1]})` : `=SUM(${refs.join(', ')})` });
  }
  // nested IFs → IFS
  const ifs = (body.match(/\bIF\(/gi) ?? []).length;
  if (ifs >= 3) out.push({ kind: 'tip', title: 'Use IFS for many conditions', detail: 'IFS(test1, result1, test2, result2, …, TRUE, other) replaces nested IFs and is easier to read.' });
  // CONCATENATE → CONCAT
  if (/\bCONCATENATE\(/i.test(body)) out.push({ kind: 'tip', title: 'Use CONCAT or TEXTJOIN', detail: 'CONCAT accepts whole ranges; TEXTJOIN adds a separator for you.', formula: renameFunction(f, 'CONCATENATE', 'CONCAT') });
  // SUM(A1:A10)/COUNT(A1:A10) → AVERAGE
  const avg = /^SUM\(([^()]+)\)\s*\/\s*COUNTA?\(([^()]+)\)$/i.exec(body);
  if (avg && avg[1].replace(/\s/g, '') === avg[2].replace(/\s/g, '')) out.push({ kind: 'tip', title: 'Use AVERAGE', detail: 'AVERAGE does the same thing in one step.', formula: `=AVERAGE(${avg[1]})` });
  return out;
}

const isRun = (cols: string[]) => {
  const n = (s: string) => s.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  return cols.every((c, i) => n(c) === n(cols[0]) + i);
};

/**
 * Ways to fix a formula. `parseError` is set when the formula does not parse;
 * `value` is its current result (an error value triggers error-specific fixes).
 */
export function fixFormula(formula: string, value?: Value, parseError?: string | null): FormulaFix[] {
  if (!formula.startsWith('=')) return [];
  const f = formula.trim();
  if (parseError) return syntaxRepairs(f).slice(0, 4);
  const out: FormulaFix[] = [];
  const body = f.slice(1);
  const toks = safeTokens(body) ?? [];
  const err = isError(value) ? (value as CellError) : null;

  // unknown function names → closest real functions / plain-English match
  for (const t of toks) {
    if (t.t !== 'func' || registry.has(t.v)) continue;
    const near = nearestFunctions(t.v, 2);
    const ideas = near.length ? [] : suggestFunctions(t.v, 3).filter(i => i.score >= 75);
    for (const n of near) out.push({ kind: 'fix', title: `Did you mean ${n}?`, detail: `There's no function called ${t.v}.`, formula: renameFunction(f, t.v, n) });
    for (const i of ideas.slice(0, 2)) out.push({ kind: 'fix', title: `Use ${i.fn}`, detail: `${i.why}. There's no function called ${t.v}.`, formula: renameFunction(f, t.v, i.fn) });
  }
  // a bare unknown word: plain English typed as a formula (=biggestvalue) or text missing quotes
  if (err?.code === '#NAME?') {
    const words = toks.filter(t => t.t === 'name');
    if (words.length === 1 && toks.filter(t => t.t !== 'ws').length === 1) {
      const w = words[0].v;
      for (const i of suggestFunctions(w, 3)) out.push({ kind: 'fix', title: `Use ${i.fn}`, detail: `${i.why}. Pick the cells to use inside the brackets.`, formula: `=${i.fn}()` });
      out.push({ kind: 'fix', title: 'Treat it as text', detail: 'Text inside a formula needs quotes.', formula: `="${w}"` });
    } else {
      for (const t of words) {
        if (/^[a-z]/i.test(t.v)) out.push({ kind: 'fix', title: `Put "${t.v}" in quotes`, detail: `${t.v} isn't a known name, table or function. If you meant the text ${t.v}, it needs quotes.`, formula: '=' + toks.map(x => (x === t ? `"${t.v}"` : x.s)).join('') });
      }
    }
  }
  if (err) {
    switch (err.code) {
      case '#DIV/0!':
        out.push({ kind: 'fix', title: 'Show 0 instead of the error', detail: 'Something is divided by zero or by an empty cell.', formula: `=IFERROR(${body}, 0)` });
        out.push({ kind: 'fix', title: 'Leave the cell blank instead', detail: 'Handy while the input cells are still empty.', formula: `=IFERROR(${body}, "")` });
        break;
      case '#N/A': {
        if (/\b(VLOOKUP|HLOOKUP|MATCH|XLOOKUP|XMATCH|INDEX)\(/i.test(body)) {
          out.push({ kind: 'fix', title: 'Say "Not found" instead of #N/A', detail: 'The lookup value is not in the list (check spelling and extra spaces).', formula: `=IFNA(${body}, "Not found")` });
          const v3 = /^VLOOKUP\(([^,]+),([^,]+),([^,)]+)\)$/i.exec(body);
          if (v3) out.push({ kind: 'fix', title: 'Use exact match', detail: 'Without FALSE, VLOOKUP expects a sorted list and does an approximate match.', formula: `=VLOOKUP(${v3[1]},${v3[2]},${v3[3]}, FALSE)` });
          if (/\b(VLOOKUP|XLOOKUP|MATCH)\(\s*([A-Z]{1,3}\d+)/i.test(body)) {
            const ref = /\b(?:VLOOKUP|XLOOKUP|MATCH)\(\s*([A-Z]{1,3}\d+)/i.exec(body)![1];
            out.push({ kind: 'fix', title: 'Ignore extra spaces in the lookup value', detail: 'Stray spaces are the most common reason a lookup fails.', formula: '=' + body.replace(new RegExp(`\\b(VLOOKUP|XLOOKUP|MATCH)\\(\\s*${ref}\\b`, 'i'), (_m, fn) => `${fn}(TRIM(${ref})`) });
          }
        } else out.push({ kind: 'fix', title: 'Replace #N/A with a message', detail: 'A value is not available.', formula: `=IFNA(${body}, "")` });
        break;
      }
      case '#VALUE!':
        if (/\+/.test(body) && /^[A-Z$0-9:+\s]+$/i.test(body)) out.push({ kind: 'fix', title: 'Use SUM to skip text', detail: 'One of the cells holds text. SUM ignores text; + does not.', formula: `=SUM(${body.split('+').map(s => s.trim()).join(', ')})` });
        out.push({ kind: 'fix', title: 'Hide the error', detail: 'An input has the wrong type, often text that looks like a number. Fix the input, or show a blank until it is fixed.', formula: `=IFERROR(${body}, "")` });
        break;
      case '#NUM!':
        out.push({ kind: 'fix', title: 'Hide the error', detail: 'The result is not a valid number (for example the square root of a negative).', formula: `=IFERROR(${body}, "")` });
        break;
      case '#REF!':
        out.push({ kind: 'fix', title: 'Point the formula at existing cells', detail: 'It refers to a cell, sheet or column that was deleted. Undo the delete (Ctrl+Z) or retype the reference.' });
        break;
      case '#SPILL!':
        out.push({ kind: 'fix', title: 'Clear the cells in the way', detail: 'This formula returns several cells; empty the cells below/right of it so the result can spill.' });
        break;
      case '#CIRC!':
        out.push({ kind: 'fix', title: 'Remove the self-reference', detail: 'The formula uses its own cell, directly or through other cells.' });
        break;
      default:
        break;
    }
  }
  if (!err) out.push(...improvementTips(f));
  const seen = new Set<string>();
  return out.filter(x => { const k = x.title + (x.formula ?? ''); if (seen.has(k)) return false; seen.add(k); return true; }).slice(0, 5);
}
