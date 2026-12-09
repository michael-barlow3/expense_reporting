# Expense Reporting
Initially I used to dump all my banking statements to .CSV files then use Excel (through a series of Excel macros) to organize my banking information. This got to be very tedious and time consuming when I had to try and organize by the "Merchants" in my bank statements.
One day I would get a bank statement from "ABC Tools" the next time it might be "Tools-ABC" even though they're really the same company.
But after checking out some AI prompts, I was able to create a couple of python scripts which could parse the spreadsheets, normalize all the vendor information, and even search the internet to find a category for each vendor and add all that information back into my spreadsheets.
The end result is whenever I now download my monthly statements all I have to do is run one python script `merchants_normalizer.py` and the new normalized spreadsheet is updated in a matter of seconds (much faster than the excel macros were).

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
