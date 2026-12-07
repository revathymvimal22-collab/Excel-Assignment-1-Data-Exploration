# Excel-Assignment-1-Data-Exploration
Excel Assignment 1 - Data Exploration using SUM, COUNT, AVERAGE, MIN, MAX, IF, SUMIF, COUNTIF, LEFT, RIGHT, MID on 34 products dataset.
## About This Project
This repository contains my Excel Assignment. In this assignment, I used Excel formulas to analyse a Product Dataset with 34 products.

## Files in This Repository
- [Excel Assignment 1 - Data Exploration 1.xlsx](./Excel%20Assignment%201%20-%20Data%20Exploration%201.xlsx) - Main Excel file with all data and formulas.
- [Excel-Assignment 1 - Data Exploration - Explanation.docx](./Excel-Assignment%201%20-%20Data%20Exploration%20-%20Explanation.docx) - Step-by-step explanation in Word document.

## Dataset Details
- Total Products: 34
- Columns: Product ID, Product Name, Brand Name, Price, Quantity, Category

## Formulas Used
1. `=SUM(D2:D35)` - Total Price = 10100
2. `=COUNT(D2:D35)` - Number of Products = 34
3. `=AVERAGE(D2:D35)` - Average Price = 297.06
4. `=MIN(D2:D35)` - Minimum Price = 30
5. `=MAX(D2:D35)` - Maximum Price = 1000
6. `=IF(D2>=500,"High Price","Standard Price")` - Price Range
7. `=SUMIF(F2:F35,"Electronics",D2:D35)` - Total Electronics Price = 8050
8. `=COUNTIF(D2:D35,"<100")` - Products below $100 = 11
9. `=LEFT(A2,2)` - Day from Product ID
10. `=RIGHT(A2,2)` - Country Code from Product ID
11. `=MID(A2,4,3)` - Month from Product ID

## What I Learned
- How to use SUM, COUNT, AVERAGE, MIN, MAX
- How to use IF, SUMIF, COUNTIF for conditions
- How to use LEFT, RIGHT, MID for text

## Author
- Name: Revathy M
