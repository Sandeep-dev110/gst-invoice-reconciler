| Status | Documents | Tax in books | Tax in 2B |
|---|---|---|---|
| MATCHED | 5 | 58454.52 | 58454.50 |
| VALUE_MISMATCH | 1 | 5850.00 | 6336.00 |
| PROBABLE_MATCH | 1 | 3200.00 | 3200.00 |
| GSTIN_MISMATCH | 1 | 900.00 | 900.00 |
| ONLY_IN_BOOKS | 1 | 17640.00 | 0 |
| ONLY_IN_2B | 1 | 0 | 4860.00 |

| Status | Supplier | Books | 2B | What differs |
|---|---|---|---|---|
| MATCHED | Sample Paver Works | SPW/118 | SPW/118 | booked more than once (purchase_register.csv row 5, purchase_register.csv row 6); remove the duplicate |
| MATCHED | Dummy Hardware | DH-560 | DH-560 | date: books 16-11-2026, 2B 18-11-2026 |
| VALUE_MISMATCH | Sample Paver Works | SPW/125 | SPW/125 | taxable value: books 32500.00, 2B 35200.00; CGST: books 2925.00, 2B 3168.00; SGST: books 2925.00, 2B 3168.00 |
| PROBABLE_MATCH | Demo Stone Crusher | 27 | DSC/26-27/27 | invoice number: books 27, 2B DSC/26-27/27 |
| GSTIN_MISMATCH | Mock Transport Co | MT/77 | MT/77 | GSTIN: books 06DDDDD0000D1Z0, 2B 06DDDDD0000D1Z9 |
| ONLY_IN_BOOKS | Test Cement Traders | TCT-2114 |  |  |
| ONLY_IN_2B | PLACEHOLDER DIESEL |  | PD/903 |  |

Rows to check: 
- books, purchase_register.csv row 12: no GSTIN or invoice number, not reconciled: Total | 7,31,350.50 | 55440.00 | 19352.26 | 19352.26
