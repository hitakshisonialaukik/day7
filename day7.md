# DAY 7 - LOOKUP & DATA PREPARATION | DATA ANALYST LEARNING JOURNEY

## 1. Introduction

Lookup and data preparation functions in Excel help find information, extract text, clean messy data, and organize datasets. These functions are important for preparing accurate data before analysis.

## 2. XLOOKUP Function

XLOOKUP is used to search for a value in one range and return a corresponding value from another range.

**Syntax:**
```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])
```

**Example:**
```excel
=XLOOKUP(E2,A2:A10,B2:B10,"Not Found")
```

This searches for the value in E2 within A2:A10 and returns the matching value from B2:B10.

## 3. INDEX and MATCH Functions

INDEX and MATCH are used together to find and return specific data from a table.

**INDEX Syntax:**
```excel
=INDEX(array, row_num)
```

**MATCH Syntax:**
```excel
=MATCH(lookup_value, lookup_array, 0)
```

**Example:**
```excel
=INDEX(B2:B10,MATCH(E2,A2:A10,0))
```

MATCH finds the position of the lookup value, and INDEX returns the corresponding value.

## 4. Text Functions

Text functions help extract, modify, and clean text data in Excel.

### LEFT Function

Extracts characters from the beginning of a text string.

```excel
=LEFT(A2,3)
```

### RIGHT Function

Extracts characters from the end of a text string.

```excel
=RIGHT(A2,4)
```

### MID Function

Extracts characters from the middle of a text string.

```excel
=MID(A2,2,4)
```

### LEN Function

Counts the total number of characters in a text string, including spaces.

```excel
=LEN(A2)
```

### TRIM Function

Removes extra spaces from text, leaving single spaces between words.

```excel
=TRIM(A2)
```

### CLEAN Function

Removes non-printable characters from text.

```excel
=CLEAN(A2)
```

### CONCAT Function

Combines text from multiple cells into one string.

```excel
=CONCAT(A2,B2)
```

### TEXTJOIN Function

Combines text from multiple cells using a specified delimiter.

```excel
=TEXTJOIN(" ",TRUE,A2:C2)
```

This joins text using spaces and ignores empty cells.

## 5. Date Functions

Date functions help analyze and manage dates in Excel.

### TODAY Function

Returns the current date.

```excel
=TODAY()
```

### NOW Function

Returns the current date and time.

```excel
=NOW()
```

### DAY Function

Extracts the day from a date.

```excel
=DAY(A2)
```

### MONTH Function

Extracts the month from a date.

```excel
=MONTH(A2)
```

### YEAR Function

Extracts the year from a date.

```excel
=YEAR(A2)
```

### DATEDIF Function

Calculates the difference between two dates.

```excel
=DATEDIF(A2,B2,"Y")
```

This calculates the difference in complete years between two dates.

## 6. Error Handling

Error handling helps identify and manage errors in Excel formulas.

Common Excel errors:

| Error | Meaning |
|---|---|
| #N/A | Value not available |
| #VALUE! | Incorrect value type |
| #REF! | Invalid cell reference |
| #DIV/0! | Division by zero |
| #NAME? | Unrecognized formula or name |

**IFERROR Example:**
```excel
=IFERROR(A2/B2,"Error Found")
```

This displays a custom message when a formula returns an error.

## 7. Practical Applications in Data Analytics

- Finding employee details using employee IDs.
- Retrieving product prices from large datasets.
- Extracting specific information from text.
- Cleaning extra spaces and unwanted characters.
- Combining first names and last names.
- Extracting day, month, and year from dates.
- Identifying and handling errors in datasets.

## 8. Key Takeaways

- Learned XLOOKUP for searching and retrieving data.
- Understood INDEX and MATCH combinations.
- Practiced LEFT, RIGHT, MID, and LEN functions.
- Learned TRIM and CLEAN for data cleaning.
- Used CONCAT and TEXTJOIN to combine text.
- Practiced date functions and error handling.
- Understood the importance of data preparation before analysis.

## 9. Conclusion

Day 7 helped me understand lookup functions and data preparation techniques in Excel. These functions are useful for finding information, cleaning datasets, handling dates, and preparing accurate data for further analysis.

#Excel #DataAnalytics #XLOOKUP #INDEXMATCH #DataCleaning #ExcelFunctions #DataPreparation #DataAnalyst #LearningJourney #Day7
