# Excess

[日本語](README.md) | English

Excess is a tool for building Microsoft Access databases (`.accdb`) from Excel.
It uses ADO / ADOX from Excel VBA, and lets you design tables, enter data, build queries and lay out entry forms, all from Excel sheets.

> The user interface (sheet names, buttons and messages) is in Japanese. In this document, UI labels are shown in Japanese, followed by an English gloss in parentheses, for example ［実行］ (Run).

## Try it first

Open `dist\Excess.xlsm`, enable macros, and press ［案件管理サンプルDBを作る］ (Create the case-management sample DB) on the 「DB」 sheet.
This creates a sample database in one step:
- tables (customers, staff, cases, activity history and statuses) with data,
- four queries,
- two forms (cases and customers).

- Double-click a row on the 「Q_案件一覧」 (case list) sheet to open the form for that case (a UserForm).
- Double-click a table name on the 「一覧」 (list) sheet to open a sheet that shows the table's column definitions and its data together.
- Move or resize the shapes on the 「L_案件」 sheet, and the form layout changes to match.

## How the sheets fit together

As in Access, you open a database, pick an object from the list, and then open tables (or queries) one at a time.

| Sheet | What it does |
| --- | --- |
| DB | Opens an existing database, or creates a new one (Tool 1 only). After opening, Excess moves to the 一覧 sheet |
| 一覧 (list) | Lists the database's tables (row count, column count, whether a form exists, link target) and queries (where each is stored, last result). From here you can add, rename and delete tables; add links and change link targets; import CSV files; and add, rename and delete queries. Double-click a name to open it |
| T_*table* | Manages one table. Column definitions are at the top and data is below. There is one sheet for each table you open |
| Q_*query* | One query. The left side holds the tables that build the SQL: columns, conditions (grouped with AND / OR, NOT and nesting), sorts and joins. The right side shows the results. Double-click a result row to open the form for that data |
| R_*query* | Query results written out by ［結果を別シートに］ (Results to a separate sheet), as an Excel table that you can filter. ［再実行］ (Run again) fetches the results again |
| L_*table* | Form layout. Excess builds a UserForm from the shapes on this sheet and opens it |
| SQL | Runs any single SQL statement. A SELECT writes its result to the sheet. ［DBに保存］ (Save to DB) saves a SELECT statement as a query in the database, exactly as written. Opening it from the list runs that SQL. Before saving, Excess runs the SQL once as a test, and does not save SQL that fails or that is not a SELECT |
| ログ (log) | A record of the SQL that was run, the number of rows saved, and errors |
| ツール作成 (create tools) | Writes out the Tool 2 and Tool 3 workbooks (Tool 1 only) |

There are also three hidden sheets. Excess rebuilds all of them, so you never need to edit them by hand.

| Sheet | Contents |
| --- | --- |
| _リスト | Choices for the 「列」 (column) drop-downs in a query's ［列］, ［条件］ and ［並べ替え］ tables |
| _参照候補 | Choices for the drop-downs of columns that reference another table on table sheets (a copy of data from the database) |
| _クエリ情報 | For each Q_ and R_ sheet: the SQL that was last run, and the source (table.column) of each result column. One row per query, updated when a query is renamed or deleted |

### Table sheets (T_)

```
     A          C (column 1)    D          E
 5  データ型   オートナンバー  テキスト    日付/時刻         (data type: AutoNumber, Text, Date/Time)
 6  サイズ                     100                          (size)
 7  主キー     ○                                            (primary key)
 8  必須                       ○          ○                (required)
 9  インデックス                あり                         (index)
10  既定値                                 Now()             (default value)
11  参照先                                                   (references)
12  説明                       会社名                        (description)
13  列名       顧客ID（自動）  顧客名      登録日時          ← column names, also the data headers
14             1               山田工業    2026/04/01
15  削除       2               …                            ← choose 「削除」 (delete) in column A to delete the row
16             (leave blank)   (type here to add a row)
```

- Edit the **column definitions**, then press ［定義を反映］ (Apply definitions) to write them to the database. Changed cells turn orange.
  - Rewrite a column name → renames the column (the data is kept).
  - You can change the data type, size, required, index, default value, reference (relationship) and description.
  - Write a column name and a type in an empty column on the right (or press ［列を追加］ (Add column)) → adds a column.
  - Select a column and press ［列を削除］ (Delete column) → deletes the column, together with its relationships and indexes.
  - Select a column and press ［← 列を左へ］ / ［列を右へ →］ (Move column left / right) → changes the column order.
    - The definition and the records move together.
    - Columns whose order differs from the database have an orange name; ［定義を反映］ also changes the column order in the database.
    - You can also insert a new column in the middle.
  - An existing column cannot be changed to AutoNumber.
  - The columns marked ○ together form one primary key (mark several columns for a composite key).
  - A reference (`table.column`) must point to a single-column primary key or to a column with a unique index. Anything else is reported as an error before it is applied: a non-unique column, one column of a composite key, or a table or column that does not exist.
  - A referencing column must have the same data type as the column it references. To reference an AutoNumber column, use 「長整数」 (Long Integer). The first type that ［列を追加］ gives is Text, so change it before applying. A mismatch is also reported before it is applied.
  - Select a primary key or reference cell to see this explanation in Excel.
- Edit the **data**, then press ［データを保存］ (Save data) to write it to the database.
  - Edited rows are marked 「変更」 (changed) in column A, and rows added at the bottom are marked 「追加」 (added).
  - AutoNumber columns show 「（自動）」 (auto) in the header and are grey.
    - Leave them blank in new rows: Access assigns the number when you save, and it appears when the sheet is reloaded.
    - If you type a number, that number is used, and line 3 of the sheet tells you so.
  - A column with a reference has a ▼ drop-down of 「key : name」 pairs from the referenced table (for example `1 : 山田工業`).
    - Choosing one puts only the key in the cell. You can also type the key directly.
    - The name is the first short text column of the referenced table.
    - The list holds up to 5,000 entries and is refreshed when the sheet is opened, on ［再読込］ (Reload), and on ［データを保存］.
  - After you enter a key, selecting the cell shows 「key : name」 in the status bar.
  - When saving, Excess compares the rows with the current values in the database and UPDATEs only the columns that changed (unmarked rows are compared too).
  - Rewriting a primary key column changes that row's key (AutoNumber keys cannot be changed).
- You cannot press ［データを保存］ while definitions are being edited. First apply them with ［定義を反映］, or undo them with ［再読込］.
- Definitions and data are changed one at a time. Once you change one, the other's rows are protected (sheet protection without a password), and line 3 says so in orange.
  - After you change data (rows marked 「変更」, 「追加」 or 「削除」), the definition rows (rows 5–13) are locked until ［データを保存］ or ［再読込］. ［列を追加］ is not available either.
  - After you change definitions (orange cells), the record rows (row 14 and below) are locked until ［定義を反映］ or ［再読込］.
  - If you clear the marks or the draft columns so that nothing has changed, the lock is released. A change that touches both, such as deleting a whole column, is undone.
  - A definition cell turns orange only when it differs from the definition read from the database. Pressing Del on an empty cell or retyping the same value is not a change, and undoing a change clears the orange. If orange cells remain anyway, press ［定義を反映］: when it reports 「変わっていません」 (nothing changed), the marks and the lock are cleared.
- ［定義をたたむ］ (Collapse definitions) hides the definition rows.
- A sheet loaded from a different database cannot be saved as it is. Reopen it from the list, or press ［再読込］.

### Linked tables

［リンクを追加］ (Add link) on the 一覧 sheet lets you use a table in another Access database file (.accdb / .mdb) as if it were a table in this database. This is the same as an Access linked table.

- Choose the file, the table to link, and its name in this database. The file name appears in the 「リンク先」 (link target) column of the list.
- Viewing, editing, adding and deleting data on the table sheet works the same as for a normal table. Saved data goes to the linked database.
- Column definitions cannot be changed; the definition rows are always protected. Change them in the linked database.
- Writing a linked table's column as the 「参照先」 (reference) of another table creates an **unenforced reference**.
  - Relationships cannot span databases, so values are not checked.
  - The reference still works for reference drop-downs, form drop-downs and query joins.
  - Excess keeps a note of it in the database's `USysExcessRefs` table, which is not shown in the list.
- If you move the linked file, choose it again with ［リンク先を変更］ (Change link target). The linked file is stored as a full path.
- ［削除］ (Delete) only removes the link; the linked table and its data stay as they are.

### Importing CSV files

Press ［CSVを取り込む］ (Import CSV) on the 一覧 sheet, choose a file, and enter the name of the target table.

- **A new name** creates a table whose columns are the CSV headers, with an ID column (AutoNumber primary key) added first. If the CSV already has an ID column, the added column is named 「取込ID」.
  - Column types are guessed from the values:
    - all integers → 長整数 (Long Integer);
    - all numbers → 倍精度 (Double);
    - all values like `2026/04/01` or `2026-04-01 9:30` → 日付/時刻 (Date/Time);
    - anything else → テキスト (Text), or 長いテキスト (Long Text) if a value is longer than 255 characters.
  - Values with a leading zero, such as `007`, stay text.
  - If a type is wrong, change it on the table sheet and press ［定義を反映］.
- **An existing table's name** appends the rows, matching columns by header name. The column order may differ; columns that are not in the CSV get blank or their default value. If a header has no matching column, nothing is imported and Excess tells you which one.
- **Encoding:** the BOM if there is one; otherwise UTF-8 if the bytes are valid UTF-8; otherwise Shift_JIS.
- **Delimiter:** comma. Tab is used for .tsv files, or when the first line has tabs and no commas.
- **Quoted values:** values quoted with `"` may contain commas, line breaks and `""`.
- **Empty values and numbers:** empty values become Null. In number columns, thousands separators such as `1,200` are removed.
- **Checking:** every value is checked against its column type before anything is written. If any value does not fit, nothing is imported and Excess tells you the CSV line and column. The rows are written in one transaction; if the database returns an error, everything is rolled back.

To reorder, rename or retype the columns, build a query on the imported table and press ［結果をテーブルに］ (Results to a table) on the query sheet to save the result as a new table (see "Query sheets" below).

### Query sheets (Q_)

Create one with ［クエリを追加］ (Add query) on the 一覧 sheet. **The left side (columns A–F) holds the tables that build the SQL, and the right side (from column H) shows the results.**

The left-side tables follow the order in which SQL is written:
- ［列］ (columns) → SELECT
- ［結合］ (joins) → FROM
- ［グループ］ (groups) and ［条件］ (conditions) → WHERE / HAVING
- ［並べ替え］ (sort) → ORDER BY

Each table grows downward. When you add rows with buttons such as ［列を追加］, the tables below are pushed down, and the results on the right do not move. You can edit the tables and press ［実行］ (Run) to check the results side by side. The rows down to the buttons and result headers, and the columns of the left-side tables, are frozen. This is not a copy of Access's Design View; it lays out the SQL itself as tables.

In the ［列］ table, write the columns to show in the results, one per row, in the order you want them.

| Field | What to write |
| --- | --- |
| 表示名 (display name) | The result header (defaults to the column name) |
| 列 (column) | A 「table.column」 such as `案件.案件名` (the drop-down offers choices). A query saved in the database can be used like a table, as 「query.column」. `案件.*` gives all columns. You can also write an expression such as `[商品].[単価]*[注文].[数量]` (it needs a display name) |
| 集計 (aggregate) | Group by / Sum / Average / Count / Max / Min. If any column uses one, the columns without one are grouped |

In the ［並べ替え］ table, write the sort columns in order of priority. The direction is 昇順 (ascending) or 降順 (descending); blank means ascending. The column can be:
- a 「table.column」, **even one that is not in ［列］**;
- a display name from ［列］ (use this for aggregated columns);
- an expression.

When the query aggregates, a sort column that is not in ［列］ is also added to the grouping.

Write the conditions in the ［条件］ table, one per row.

| Field | What to write |
| --- | --- |
| グループ (group) | Blank means （全体） (the whole query). Separate parts with `-` to nest groups, as in `A`, `A-1`, `A-1-a` (the parent of `A-1` is `A`) |
| 列 (column) | A 「table.column」 or a display name from ［列］. **You can use a column of a table that is not selected** (it is added to the joins automatically). The display name of an aggregated column makes the condition a HAVING condition |
| 比べ方 (comparison) | Equal, not equal, less than, at most, greater than, at least (you can also write `=` `<>` `<` `<=` `>` `>=`); contains, does not contain, starts with, ends with; pattern (`*` `?`); range; any of, none of; empty, not empty; 式（そのまま） (expression, as written) |
| 値・値（まで） (value, value to) | The value(s) to compare. See the notes below |

Notes on 値 (value):
- **Excess turns the values into SQL according to the column's type.**
  - Text is wrapped in `'`, and a `'` inside the value is treated as part of the value.
  - Dates, numbers and Yes/No values are also written according to their type.
- 「いずれか」 (any of) and 「いずれでもない」 (none of) accept one value or several; separate several values with commas or line breaks.
- 「範囲」 (range) runs from 値 to 値（まで）.

In the ［グループ］ table, set each group's つなぎ方 (connector: AND / OR) and 否定 (negation: ○ means NOT). Inside a group, the group's own conditions and its child groups are combined with that connector. A group that is not listed in the table uses AND.

For example, "not completed AND (priority is high OR due date is before 12/15)" sets （全体） to AND and group A to OR, and is written like this (the sample's 「Q_要注意の案件」):

| グループ | 列 | 比べ方 | 値 |
| --- | --- | --- | --- |
| | 案件.ステータス | 等しくない (not equal) | 完了 |
| A | 案件.優先度 | 等しい (equal) | 高 |
| A | 案件.期限 | より小さい (less than) | 2026/12/15 |

Only 「式（そのまま）」 uses the value as SQL, exactly as written. If you also write a column, the condition is 「column value」: for example, column `注文.数量` with value `Between 1 And 5`. Use it for things the comparisons cannot express, such as subqueries.

Conditions on aggregated columns (HAVING) and conditions on non-aggregated columns (WHERE) cannot be mixed inside an OR group or a negated group.

#### Joins

Excess joins tables by following the relationships made with 「参照先」 on the table sheets. It takes the shortest path and writes each step as a `LEFT JOIN` (for example, activity history → case → customer).

- **The ［結合］ table:** on every ［実行］, Excess writes the joins it used into the ［結合］ table below ［列］. The columns are table, joined to, join type and ON. When the number of joined tables changes, the tables below are pushed up or down.
- **Choosing the ON:** when there is more than one way to join a table, the ON cell becomes a drop-down, and your choice is used from the next ［実行］. For example, activity history → staff can go through either 「対応履歴.担当者ID」 or 「案件.担当者ID」.
  - The chosen join is also kept in the design saved by ［DBに保存］.
  - If the chosen relationship no longer exists, Excess goes back to the automatic join and says so in the memo field.
- **Writing the ON yourself:** to join a table that has no relationship, or a query saved in the database, write 「table.column = table.column」 in that row's ON, for example `顧客の注文数.顧客ID = 顧客.顧客ID`.
  - If a table cannot be joined, ［実行］ adds its row and turns the ON cell red.
  - The ON you write is used from the next ［実行］, and is saved with the design.
- **Not supported:** joining the same table twice (aliases), and switching to INNER JOIN or other join types.

#### Viewing and saving the SQL

- ［SQLを見る］ (View SQL) writes the SQL that was built to the SQL sheet.
- ［DBに保存］ also saves the query as an Access query.
- ［結果をテーブルに］ (Results to a table) creates a new table from the current results.
  - The table keeps the result's columns and types.
  - An ID column (AutoNumber primary key) is added first, numbered in the sort order. If the results already have an ID column, none is added.
- Queries that exist only in the database (for example, ones made in Access) are also shown in the list. Open one to see its results.

#### Results on a separate sheet (R_)

The left and right sides of a Q_ sheet share rows, so the results have no AutoFilter. To filter the results, press ［結果を別シートに］: Excess writes only the results to an `R_query` sheet as an Excel table. You can filter with the header buttons, and the header row is frozen.

- ［再実行］ on the R_ sheet runs the query again with the Q_ sheet's current left-side tables. Filters are reapplied by header name.
- Double-clicking a row on an R_ sheet also opens the data form.
- When you rename or delete a query, its R_ sheet is renamed or deleted with it.

#### Saved designs

［DBに保存］ also stores the design in the database (the `USysExcessQueries` table, not shown in the list). So the left-side tables come back when you open the query from the list, even after the Q_ sheet is deleted or from another workbook.

Designs and sheets saved in older layouts are converted to the current layout when they are opened: the columns, sorts and conditions move to the left-side tables. The older layouts are the version with a horizontal design on the right, and the version with a 「条件」 row in the design. Columns that were hidden are kept only in ［並べ替え］.

Some queries are not restored as a design: queries made in Access, and queries whose SQL was edited in Access after saving. For these, Excess runs the database query as it is, and shows its SQL on row 5 on the right. Long SQL is shown only at the start; ［SQLを見る］ writes the full text to the SQL sheet.

### Forms (UserForm)

Select a table on the 一覧 sheet and press ［画面レイアウト］ (Form layout). Excess makes an 「L_table」 sheet with a default layout based on the database definition. ［画面を開く］ (Open form) also makes one if it does not exist. The text of each shape decides what it becomes.

| Shape text | On the form |
| --- | --- |
| `[column]` | An input field. A column with a reference becomes a 「key : name」 drop-down, Yes/No becomes a check box, and long text becomes multi-line |
| `[検索]` (search) | A drop-down that selects and shows a record of this table |
| `[一覧:child table]` (list) | A list of the child table's records that reference this record (double-click a row to open the child's form) |
| `[追加:child table]` (add) | A button that adds one record to the child table (the reference is filled in automatically) |
| `[保存]` `[新規]` `[削除]` `[前へ]` `[次へ]` `[閉じる]` | Buttons: save, new, delete, previous, next, close |
| Any other text | A label (keeps the shape's font size, bold, color and fill) |
| A filled shape with no text | Background decoration |

Move, resize, recolor, copy or delete the shapes, and ［画面を開く］ builds a form that matches. Forms are built at run time, so users do not need to turn on "Trust access to the VBA project object model". Double-clicking a primary key cell on a table sheet also opens that row's form.

### Data types

テキスト (Text) / 長いテキスト (Long Text) / 長整数 (Long Integer) / 整数 (Integer) / バイト (Byte) / 倍精度 (Double) / 単精度 (Single) / 通貨 (Currency) / 10進数 (Decimal) / 日付/時刻 (Date/Time) / Yes/No / オートナンバー (AutoNumber) / GUID

For Text, the size is the number of characters (1–255; blank means 255). For Decimal, it is 「precision,scale」 (for example `18,2`).

### Safety when saving

- Before saving, every value is checked for type, length and required fields. If there is a problem, the cell is colored red and **nothing is written to the database**.
- Saving runs in a single transaction. If the database returns an error (such as a foreign key violation), **everything from that save is rolled back**.
- When adding rows, blank columns are left out, so the database's default values apply.
- Before deleting, Excess shows the number of rows and asks for confirmation.
- Long text over 32,767 characters only partly fits in a cell, but the value in the database is kept as long as you do not edit that column.

## Three editions

`dist\Excess.xlsm` is Tool 1 (the development edition). It can write out the Tool 2 and Tool 3 workbooks.

| Edition | Create DB | Add tables / change columns | Delete tables / columns | Data | SQL sheet | For |
| --- | --- | --- | --- | --- | --- | --- |
| Tool 1 (development) | ○ | ○ | ○ | ○ | Everything | People who design and build databases |
| Tool 2 (existing DB) | × | ○ | ○ | ○ | Everything | People who grow an existing database |
| Tool 3 (distribution) | × | Configurable | Configurable | ○ | SELECT only | Handing out to users who enter data |

### Making Tool 2 and Tool 3

1. Open the database in Tool 1. Tool 2 and Tool 3 inherit the path to this database.
2. On the 「ツール作成」 sheet, set Tool 3's **テーブル作成・列の変更** (create tables / change columns) and **テーブル・列の削除** (delete tables / columns) to 「有効」 (enabled) or 「無効」 (disabled).
3. Press ［ツール2を作成］ or ［ツール3を作成］ (Create Tool 2 / Tool 3) and choose where to save it.

- If the database file is in the same folder as the new workbook (or below it), the path is written as a relative path. Distribute the workbook and the database in the same folder, and it works as it is.
- Table sheets (`T_`), the log, query results and result sheets (`R_`) are not written out. The query sheets' left-side tables and the form layouts are kept.
- If creation is disabled in Tool 3, users cannot add or rename tables, change column definitions, save queries to the database, create tables from CSV files, or save results as tables. Appending a CSV file to an existing table is still allowed.
- If deletion is disabled in Tool 3, users cannot delete tables or columns.
- Tool 3's SQL sheet runs only SELECT statements (`SELECT ... INTO` is not allowed either). There is no button to open the database in Access.
- The edition and its settings are stored in hidden names in the workbook. You cannot turn Tool 2 or Tool 3 back into Tool 1, or change Tool 3's settings; make a new one from Tool 1 instead.

Before handing it out, set a password under "Tools → VBAProject Properties → Protection" in the VBE. This stops users from editing the macros to lift the limits. If you set it on Tool 1, the workbooks you write out inherit it.

## Requirements

- Microsoft Excel for Windows (desktop)
- Microsoft Access Database Engine (ACE OLEDB 12.0 or 16.0). DAO is also used to turn off the "required" setting.
  - It is normally installed with Office.
  - If it is missing, install the "Microsoft Access Database Engine Redistributable" with the same bitness (32/64-bit) as Office.
- No references need to be set (everything uses late binding).

## Building from source

The source is in `src\*.bas` / `src\*.cls` (UTF-8). The build converts it to Shift_JIS, imports it into a new workbook, builds the sheets, and creates `dist\Excess.xlsm`.

First, in Excel, go to "File → Options → Trust Center → Trust Center Settings → Macro Settings" and turn on "Trust access to the VBA project object model". Then run:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

At the end of the build, the whole VBA project is compiled. If there is a syntax error, the build stops and shows the module name and line.

The end-to-end test runs Excel in the background and checks 292 items. It covers creating a database, adding tables, changing column definitions, saving data, the list, queries, forms, the sample, and Tools 2 and 3:

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\test.ps1
```

## Files

```
src/
  modCommon.bas   Constants, messages, logging, button creation and other shared code
  modDb.bas       Connection, creating DB files, reading the schema (columns, primary keys, foreign keys, indexes, views)
  modSchema.bas   Column definitions (checks, reading from the DB, CREATE / ALTER SQL)
  modNav.bas      The DB, list and create-tools sheets, and building the sheets
  modTable.bas    Table sheets (applying definitions, saving data, change marks)
  modData.bas     Parameterized SQL, and converting cell values to column types
  modQuery.bas    Query sheets (building JOINs from relationships) and result sheets
  modQueryCond.bas Query conditions (building WHERE / HAVING from the group tree)
  modCsv.bas      CSV import (detecting the encoding, guessing column types)
  modSql.bas      The SQL sheet
  modEdition.bas  Editions (Tool 1/2/3), which features are allowed, and writing out Tools 2 and 3
  modRecord.bas   Reading and writing one record at a time (used by forms)
  modLayout.bas   Form layout sheets (creating and reading shapes)
  modRecordForm.bas  Opening forms, and double-clicks on sheets
  modFormTest.bas Entry points for the automated tests to drive forms and double-clicks (FormTest_*)
  modSample.bas   The case-management sample
  clsRecordForm.cls  Controls one form built from shapes
  clsCtl.cls      Receives events from controls added at run time
  document/       Code for the UserForm (frmRecord) and ThisWorkbook
build.ps1         Script that builds the .xlsm
tests/test.ps1    End-to-end test
```

## Limitations

- Only single-column indexes and foreign keys can be shown on sheets (multi-column ones can be made on the SQL sheet).
- Changing a primary key, index, reference, column name or type drops the table's relationships and indexes and recreates them. If the data does not fit the new definition, they may not be recreated; the message says so.
- A table sheet loads up to 100,000 rows. In a table without a primary key, loaded rows cannot be changed (rows can only be added).
- Forms can be made only for tables with a single-column primary key. Reference drop-downs hold up to 5,000 entries, and child lists show up to 500 rows and 8 columns.
- A query cannot join the same table twice (for example, a requester and an approver from the same staff table). When there are two or more paths between two tables, the shortest one is used.
- Renaming a table does not change the 「table.column」 entries written in query designs.
- Attachment, OLE Object, Hyperlink and multi-valued fields are not supported. Such columns are left as they are and cannot be changed.
- The SQL sheet runs one statement at a time. A cell holds only 32,767 characters, so longer SQL is split across the B4 → L4 → V4 boxes and joined into one statement.
- Database passwords are not supported.

## License

[MIT](LICENSE)
