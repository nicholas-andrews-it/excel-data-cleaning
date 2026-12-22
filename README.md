# Excel Data Cleaning: Contact List

Cleaning a messy 12-row contact list into a clean, consistent 10-row list ready to import into a CRM. All names, phones and emails are made up.

- `contacts_messy.csv`: the original list
- `contacts_clean.csv`: the cleaned list

## Problems found
| Problem | Example |
|---|---|
| Extra spaces | `"  john SMITH "` |
| Mixed capitals | `LAURA KIM`, `houston`, `HOUSTON` |
| Duplicate people | John Smith and Maria Lopez each appear twice |
| Phone numbers in 6 formats | `7135550142`, `713.555.0142`, `(214)555-0120` |
| Dates in 5 formats | `1/5/2026`, `Jan 7 2026`, `1/16/26` |
| Invalid or missing data | `david.chen@example`, blank phone, blank email |

## Steps (Excel)
1. **Trim and fix capitals:** `=PROPER(TRIM(A2))` for names and cities; `=LOWER(TRIM(D2))` for emails.
2. **Split names:** Data → Text to Columns (space), or Flash Fill (Ctrl+E), into First Name and Last Name.
3. **Standardize phones:** strip symbols, then format as `(###) ###-####`:
   `=TEXT(--SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(C2,"(",""),")",""),"-",""),".","")," ",""),"(000) 000-0000")`
4. **Standardize dates:** convert every date to `YYYY-MM-DD`.
5. **Remove duplicates:** Data → Remove Duplicates on Email (after step 1, so case and spaces no longer hide matches).
6. **Flag problems instead of guessing:** a Note column marks the invalid email, the missing phone and the missing email.

## Result
- 12 rows in, 10 unique contacts out (2 duplicates removed)
- Every phone and date in one format
- 3 records flagged for follow-up rather than filled in with guesses
