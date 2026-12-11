# Expense Reporting

1. Initial Comment
2. AI Prompt History
3. Budget
4. Large Bill Resolution

## Initial Comment
Initially I used to dump all my banking statements to .CSV files then use Excel (through a series of Excel macros) to organize my banking information. This got to be very tedious and time consuming when I had to try and organize by the "Merchants" in my bank statements.
One day I would get a bank statement from "ABC Tools" the next time it might be "Tools-ABC" even though they're really the same company.
But after checking out some AI prompts, I was able to create a couple of python scripts which could parse the spreadsheets, normalize all the vendor information, and even search the internet to find a category for each vendor and add all that information back into my spreadsheets.
The end result is whenever I now download my monthly statements all I have to do is run one python script `merchants_normalizer.py` and the new normalized spreadsheet is updated in a matter of seconds (much faster than the excel macros were).

## AI Prompt History
So the original AI prompt history is listed in the `bank_transaction_normalizer_conversation.md` markdown file and the python process is listed below.
I want to eventually improve this process even further to add other features (like charting and setting goals via scripts), but this at least gives me a start.

## The Code Basics
Some python scripts (which were partially developed through the use of GitHub Copilot) for taking Banking Spreadsheets and normalizing all the merchants and categories in them for better reporting of expenses.
Full details of the process of creating the python scripts is available in the [[bank_transaction_normalizer_conversation]] markdown document which was saved at the end of the initial process.
Additional work was done after the above detailed process was completed mostly to work on adjusting categories based on the Merchant column from the initial spreadsheet.

When a .XLSX spreadsheet for bank statements becomes available, the following script can be run in the folder which contains the scripts and spreadsheet:
Given a folder which contains a banking spreadsheet in XLSX format, copy the following files to the same folder:
    * merchants_normalizer.py
    * merchants.json

Then run the following script
```bash
$ py merchants_normalizer.py 2026-12-07.xlsx	
```
The script generates a report detailing the results:
```
Loaded 432 merchant rules from 'merchants.json'.                                     
Cleaned merchant names for 2 'Uncategorized' rows.                                   
Success! Saved 1940 rows with 'Normalized Merchant' and 'Category' to: 2026-12-07_normalized.xlsx 
Review needed: Logged 2 unique unknown/fuzzy merchants to 'unmatched_review.csv'.    
```

When the list of entries in the `unmatched_review.csv` file, changes can be made to incorporate them into the main "merchants.json" file

```
Match Type,Suggested Keyword,Assigned Clean Name,Assigned Category,Occurrences,Sample_Description
New / Unmatched,check #318 cashed,Check #318 Cashed,Uncategorized,1,Check #318 Cashed
New / Unmatched,newark,Newark,Uncategorized,1,Debit Card Purchase - PY 1243 NEWARK NEWARK NJ
```
Modified `unmatched_review.csv` changes can be merged back into the initial file via:
   `python merchants_normalizer.py --sync`
   
then running the initials normalizer script on the spreadsheet once again
`$ py merchants_normalizer.py 2026-12-07.xlsx`

## Budget

## Large Bill Resolution
1. Car Loan
2. Lending Company Loan
3. Raymour & Flanigan
4. Chase
5. Quicksilver
Given the following list of monthly bills, consisting of:
Balance, APR, Monthly Payment
Assuming that $12000 cash is available, What is an optimal payment plan to get the most use out of the available funds

1. Chase - $18,232.08, 26.74%, $552.00
2. Raymour - $2,441.00, 0%, $200.00
3. Lending Club - $6017.00, 35.54%, $370
4. Car - $13,763.00, 6.85%, $400.00
5. Quicksilver -  $7,613.00, 26.65%, $229.00

--
To get the most mathematical and financial value out of your $12,000.00, I recommend the Debt Avalanche + Quick-Win Hybrid: pay off Lending Club ($6,017.00) in full and put the remaining $5,983.00 toward Quicksilver.
While Chase's APR (26.74%) is 0.09% higher than Quicksilver's (26.65%), targeting Quicksilver gives you nearly identical interest savings (within $12.05 over the entire payoff timeline) while leaving a small $1,630.00 balance you can wipe out in just a few months to free up an extra $229.00/month in required minimums.