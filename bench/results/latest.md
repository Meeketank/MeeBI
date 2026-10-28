Measured 2026-10-28 on Intel(R) Xeon(R) Processor @ 2.80GHz, 4 cores, 17 GB, Node v22.22.0. Times are for one run in Node; memory is the JavaScript heap held after the step.

| Step | Rows | Time | Heap after | Note |
| --- | ---: | ---: | ---: | --- |
| Open CSV (8 columns) | 10,000 | 120 ms | 46 MB | 0 MB of text, 10,001 rows read |
| Open CSV (8 columns) | 100,000 | 363 ms | 64 MB | 4 MB of text, 100,001 rows read |
| Open CSV (8 columns) | 500,000 | 1.2 s | 144 MB | 19 MB of text, 500,001 rows read |
| Open CSV (8 columns) | 1,000,000 | 2.3 s | 249 MB | 38 MB of text, 1,000,001 rows read |
| Calculate a formula column (first time) | 10,000 | 242 ms | 61 MB |  |
| Recalculate after one edit | 10,000 | 2 ms | 61 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 10,000 | 29 ms | 62 MB | SUM = 1,343,540 |
| Recalculate after one edit (with totals) | 10,000 | 26 ms | 62 MB |  |
| Calculate a formula column (first time) | 100,000 | 2.3 s | 181 MB |  |
| Recalculate after one edit | 100,000 | 16 ms | 181 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 100,000 | 220 ms | 190 MB | SUM = 13,431,665 |
| Recalculate after one edit (with totals) | 100,000 | 182 ms | 191 MB |  |
| Calculate a formula column (first time) | 500,000 | 14.3 s | 778 MB |  |
| Recalculate after one edit | 500,000 | 101 ms | 778 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 500,000 | 1.5 s | 802 MB | SUM = 67,156,388 |
| Recalculate after one edit (with totals) | 500,000 | 1.6 s | 806 MB |  |
| Calculate a formula column (first time) | 1,000,000 | 34.1 s | 1597 MB |  |
| Recalculate after one edit | 1,000,000 | 85 ms | 1597 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 1,000,000 | 4.4 s | 1516 MB | SUM = 134,312,915 |
| Recalculate after one edit (with totals) | 1,000,000 | 4.0 s | 1524 MB |  |
| XLOOKUP per row into a 500-row table | 10,000 | 499 ms | 82 MB |  |
| XLOOKUP per row into a 500-row table | 50,000 | 2.2 s | 176 MB |  |
| XLOOKUP per row into a 500-row table | 100,000 | 4.6 s | 246 MB |  |
| Save as .xlsx (with a formula column) | 10,000 | 1.2 s | 84 MB | 0.5 MB file |
| Open .xlsx (full reader) | 10,000 | 852 ms | 93 MB |  |
| Open .xlsx (big-file reader) | 10,000 | 91 ms | 90 MB |  |
| Save as .xlsx (with a formula column) | 100,000 | 11.8 s | 235 MB | 5.3 MB file |
| Open .xlsx (full reader) | 100,000 | 7.4 s | 307 MB |  |
| Open .xlsx (big-file reader) | 100,000 | 408 ms | 279 MB |  |
| Save as .xlsx (with a formula column) | 250,000 | 36.9 s | 436 MB | 13.2 MB file |
| Open .xlsx (full reader) | 250,000 | 19.2 s | 602 MB |  |
| Open .xlsx (big-file reader) | 250,000 | 982 ms | 539 MB |  |
