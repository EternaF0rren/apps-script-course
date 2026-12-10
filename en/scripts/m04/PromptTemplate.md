# AI prompt template for a Google Sheets script

Copy the template, fill in the fields in square brackets, and send it to an AI assistant
that the company allows you to use. Don't paste real data: only
column names and 2–3 sample rows with fictional values.

```
Write a Google Apps Script function for a Google Sheets spreadsheet.

Where the data is: sheet "[sheet name]", header in row 1, data from row 2.
Columns: A — [name], B — [name], C — [name], ...
Sample rows (fictional data):
[ORD-1 | 20.08.2026 10:00 | In Progress | D-004]
[ORD-2 | 21.08.2026 15:30 | Done        | D-011]

What to do: [describe the result in words, as you would to a colleague].
Where to put the result: [the same sheet / a new sheet "..." / a message / an email].
How to run it: [from a menu / with a button / every morning on a schedule / on edit].

Constraints:
- read and write data in bulk with getValues/setValues, not one cell at a time;
- don't delete anything without the user's confirmation;
- don't send data anywhere except [specify, if needed];
- add comments in English for each step;
- if something is missing for the solution, ask me questions first.
```

## If the code doesn't work

Send the AI three things: the code you ran, the exact error text from the execution
log, and the line number. "It doesn't work" without an error almost never helps.
