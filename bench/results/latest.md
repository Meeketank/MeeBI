Measured 2026-10-28 on Intel(R) Xeon(R) Processor @ 2.80GHz, 4 cores, 17 GB, Node v22.22.0. Times are for one run in Node; memory is the JavaScript heap held after the step.

| Step | Rows | Time | Heap after | Note |
| --- | ---: | ---: | ---: | --- |
| Open CSV (8 columns) | 10,000 | 124 ms | 46 MB | 0 MB of text, 10,001 rows read |
| Open CSV (8 columns) | 100,000 | 414 ms | 64 MB | 4 MB of text, 100,001 rows read |
| Open CSV (8 columns) | 500,000 | 1.0 s | 144 MB | 19 MB of text, 500,001 rows read |
| Open CSV (8 columns) | 1,000,000 | 2.0 s | 249 MB | 38 MB of text, 1,000,001 rows read |
| Calculate a formula column (first time) | 10,000 | 338 ms | 61 MB |  |
| Recalculate after one edit | 10,000 | 2 ms | 61 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 10,000 | 22 ms | 61 MB | SUM = 1,343,540 |
| Recalculate after one edit (with totals) | 10,000 | 19 ms | 61 MB |  |
| Calculate a formula column (first time) | 100,000 | 2.4 s | 181 MB |  |
| Recalculate after one edit | 100,000 | 8 ms | 181 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 100,000 | 255 ms | 177 MB | SUM = 13,431,665 |
| Recalculate after one edit (with totals) | 100,000 | 228 ms | 178 MB |  |
| Calculate a formula column (first time) | 500,000 | 13.3 s | 778 MB |  |
| Recalculate after one edit | 500,000 | 95 ms | 778 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 500,000 | 1.8 s | 737 MB | SUM = 67,156,388 |
| Recalculate after one edit (with totals) | 500,000 | 2.3 s | 741 MB |  |
| Calculate a formula column (first time) | 1,000,000 | 43.9 s | 1597 MB |  |
| Recalculate after one edit | 1,000,000 | 69 ms | 1597 MB |  |
| Add SUM, SUMIFS and COUNTIFS over the column | 1,000,000 | 4.8 s | 1383 MB | SUM = 134,312,915 |
| Recalculate after one edit (with totals) | 1,000,000 | 4.5 s | 1391 MB |  |
| XLOOKUP per row into a 500-row table | 10,000 | 2.4 s | 82 MB |  |
| XLOOKUP per row into a 500-row table | 50,000 | 11.7 s | 176 MB |  |
| XLOOKUP per row into a 500-row table | 100,000 | 23.5 s | 246 MB |  |
| Save as .xlsx (with a formula column) | 10,000 | 1.2 s | 84 MB | 0.5 MB file |
| Open .xlsx (full reader) | 10,000 | 693 ms | 93 MB |  |
| Open .xlsx (big-file reader) | 10,000 | 93 ms | 90 MB |  |
| Save as .xlsx (with a formula column) | 100,000 | 9.5 s | 235 MB | 5.3 MB file |
| Open .xlsx (full reader) | 100,000 | 7.2 s | 307 MB |  |
| Open .xlsx (big-file reader) | 100,000 | 408 ms | 279 MB |  |
| Save as .xlsx (with a formula column) | 250,000 | 34.8 s | 436 MB | 13.2 MB file |
| Open .xlsx (full reader) | 250,000 | 20.2 s | 602 MB |  |
| Open .xlsx (big-file reader) | 250,000 | 1.1 s | 539 MB |  |
