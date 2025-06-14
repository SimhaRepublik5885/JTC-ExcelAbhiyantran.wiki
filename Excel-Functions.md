<details>
<summary>Logical Functions</summary>

| FUNCTION | DESCRIPTION | SYNTAX |
|-----|-----|-----|
IF	 | 	Use it to make logical comparisons between a value & what is expected. So an IF statement can have 2 results. The first result is if the comparison is TRUE, the second if the comparison is FALSE. <br/> **TIP**: If you are going to use text in formulas, you need to wrap the text in quotes (e.g. “Text”). The only exception to that is using TRUE or FALSE, which Excel automatically understands.	 | 	=IF(logical_test, value_if_true, [value_if_false])
OR	 | 	Returns TRUE if any argument is TRUE.	 | 	=OR(logical1, [logical2], ...)
AND	 | 	Returns TRUE if all of its arguments are TRUE.	 | 	=AND(logical1, [logical2], ...)
IFERROR	 | 	Use it to handle errors in a formula. It returns a value specified if a formula evaluates to an error; otherwise, it returns the result of the formula.	 | 	=IFERROR(value, value_if_error)
LAMBDA	 | 	Use it to create custom, reusable functions & call them by a friendly name. The new function is available throughout the workbook and called like native Excel functions. <br/> You can create a function for a commonly used formula, eliminate the need to copy-paste this formula & add your own functions to the native Excel function library. Since it doesn't require VBA, macros or JavaScript, anyone can use it.	 | 	=LAMBDA([parameter1, parameter2, …,] calculation)
</details>

<details>
<summary>Reference Functions</summary>

| FUNCTION | DESCRIPTION | SYNTAX |
|-----|-----|-----|
INDEX	 | 	Returns the value of an element in a table or an array, selected by the row & column number indexes. Use the array form if the first argument to INDEX is an array constant.	 | 	=INDEX(array, row_num, [column_num])
MATCH	 | 	Searches for a specified item in a range of cells & then returns the relative position of that item in the range. <br/> Example... if the range A1:A3 contains the values 5, 25, and 38, then the formula =MATCH(25,A1:A3,0) returns the number 2, because 25 is the second item in the range.	 | 	=MATCH(lookup_value, lookup_array, [match_type])
XMATCH	 | 	Searches for a specified item in an array or range of cells & then returns the item's relative position.	 | 	=XMATCH(lookup_value, lookup_array, [match_mode], [search_mode]) 
VLOOKUP	 | 	Use it to find things in a table or a range by row. In its simplest form, the VLOOKUP function says: <br/> =VLOOKUP(What you want to look up, where you want to look for it, the column number in the range containing the value to return, return an Approximate or Exact match – indicated as 1/TRUE, or 0/FALSE). <br/> ****TIP****: The secret to VLOOKUP is to organize your data so that the value you look up (Fruit) is to the left of the return value (Amount) you want to find.	 | 	=VLOOKUP (lookup_value, table_array, col_index_num, [range_lookup])
HLOOKUP	 | 	Searches for a value in the top row of a table or an array of values & then returns a value in the same column from a row specified in the table or array. <br/> Use it when comparison values are located in a row across the top of a table of data & want to look down a specified number of rows.	 | 	=HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])
XLOOKUP	 | 	Use it to find things in a table or range by row. <br/> Example... look up the price of an automotive part by the part number, or find an employee name based on their employee ID. <br/> With XLOOKUP, you can look in one column for a search term and return a result from the same row in another column, regardless of which side the return column is on.	 | 	=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
</details>

<details>
<summary>Mathematical & Trigonometry Functions</summary>

| FUNCTION | DESCRIPTION | SYNTAX |
|-----|-----|-----|
SUM	 | 	Adds values like individual values or cell references or ranges or a mix of all these.	 | 	=SUM(number1,[number2],...)
AVERAGE	 | 	Returns the average (arithmetic mean) of the arguments.	 | 	=AVERAGE(number1, [number2], ...)
ROUND	 | 	Rounds a number to a specified number of digits.	 | 	=ROUND(number, num_digits)
SUMIF	 | 	Use it to sum the values in a range that meet criteria that is specified.	 | 	=SUMIF(range, criteria, [sum_range])
SUMIFS	 | 	Add cells that meet multiple condition.	 | 	=SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)
</details>

<details>
<summary>Statistical Functions</summary>

| FUNCTION | DESCRIPTION | SYNTAX |
|-----|-----|-----|
COUNT	 | 	Count the number of cells that contain numbers & counts numbers within the list of arguments. Use it to get the number of entries in a number field that is in a range or array of numbers. 	 | 	=COUNT(value1, [value2], ...)
COUNTA	 | 	Count the number of cells that are not empty in a range.	 | 	=COUNTA(value1, [value2], ...)
COUNTBLANK	 | 	Count the number of empty cells in a range of cells.	 | 	=COUNTBLANK(range)
COUNTIF	 | 	Count the number of cells that meet a criterion.	 | 	=COUNTIF(range, criteria)
COUNTIFS	 | 	Applies criteria to cells across multiple ranges & counts the number of times all criteria are met.	 | 	=COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2]…)
MIN	 | 	Returns the smallest number in a set of values.	 | 	=MIN(number1, [number2], ...)
MAX	 | 	Returns the largest value in a set of values.	 | 	=MAX(number1, [number2], ...)
LARGE	 | 	Returns the k-th largest value in a data set. Use this to select a value based on its relative standing (like highest, runner-up, or third-place score).	 | 	=LARGE(array, k)
AVERAGEIF	 | 	Returns the average (arithmetic mean) of all the cells in a range that meet a given criteria.	 | 	=AVERAGEIF(range, criteria, [average_range])
AVERAGEIFS	 | 	Returns the average (arithmetic mean) of all cells that meet multiple criteria.	 | 	=AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)
</details>

<details>
<summary>Text Functions</summary>

| FUNCTION | DESCRIPTION | SYNTAX |
|-----|-----|-----|
TEXT	 | 	Lets you change the way a number appears by applying formatting to it with format codes. It's useful in situations where you want to display numbers in a more readable format or you want to combine numbers with text or symbols. In its simplest form, the TEXT function says: <br/> =TEXT(Value you want to format, ""Format code you want to apply"")	 | 	=TEXT(value, format_text)
LEFT	 | 	Returns the first character or characters in a text string based on the number of characters specified.	 | 	=LEFT(text, [num_chars])
RIGHT	 | 	Returns the last character or characters in a text string based on the number of characters specified.	 | 	=RIGHT(text,[num_chars])
MID	 | 	Returns a specific number of characters from a text string, starting at the position specified, based on the number of characters specified.	 | 	=MID(text, start_num, num_chars)
CONCAT	 | 	Use it to join two or more text strings into one string.	 | 	=CONCAT(text1, [text2], ...)
</details>