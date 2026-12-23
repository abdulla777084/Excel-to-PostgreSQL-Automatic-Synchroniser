# Excel to PostgreSQL Automatic Synchroniser

## Spreadsheets that update the database themselves

<a href="https://dev.java"><img src="docs/badge-java.svg" alt="Java"></a>
<a href="https://poi.apache.org"><img src="docs/badge-apache-poi.svg" alt="Apache POI"></a>
<a href="https://www.postgresql.org"><img src="docs/badge-postgresql.svg" alt="PostgreSQL"></a>
<a href="https://www.postgresql.org/docs/current/sql.html"><img src="docs/badge-sql.svg" alt="SQL"></a>
<a href="https://jdbc.postgresql.org"><img src="docs/badge-jdbc.svg" alt="JDBC"></a>

**Every saved spreadsheet reaches the database, with no copying by hand.**

<picture><source media="(max-width: 520px)" srcset="docs/overview-small.svg"><source media="(max-width: 1011px)" srcset="docs/overview-medium.svg"><img src="docs/overview.svg" width="100%" alt="Data automation. Problem: Copying spreadsheet figures into a database by hand is slow and invites mistakes. Solution: A Java tool that notices each saved change, checks it and updates PostgreSQL. Impact: Everyone works from the same up-to-date numbers."></picture>

## Architecture

<picture><source media="(max-width: 520px)" srcset="docs/system-small.svg"><source media="(max-width: 1011px)" srcset="docs/system-medium.svg"><img src="docs/system.svg" width="100%" alt="Architecture. Excel: Any column layout. Java, Apache POI: Spots each new file and stops bad rows. SQL: Finds only what changed. PostgreSQL: Keeps one up-to-date copy."></picture>

## Built with

| Technology | What it does here |
| --- | --- |
| **Java** | Runs the tool and watches the folder |
| **Apache POI** | Reads the Excel files |
| **PostgreSQL** | Stores the finished data |
| **SQL** | Finds and applies only the differences |
| **JDBC** | Connects Java to the database |

*Final-year university project, 2025*

---

<details>
<summary><b>For the technically curious: how it works and how to set it up</b></summary>
<br>

### How it works, step by step

One spreadsheet with three orders, from the moment it’s saved. The two complete orders reach the database, and the one with no date is kept out.

<picture><source media="(max-width: 520px)" srcset="docs/architecture-small.svg"><source media="(max-width: 1011px)" srcset="docs/architecture-medium.svg"><img src="docs/architecture.svg" width="100%" alt="One example followed through the system. 1. Spreadsheet (Excel): Order Price Date, 101 £20 3 May, 102 £35 4 May, 103 £15 blank. 2. Folder watcher (Java, FolderWatcher): File in folder, orders.xlsx opened, notes.txt ignored. 3. Row checker (Apache POI, ExcelProcessor): Order Check, 101 passed, 102 passed, 103 no date. 4. Database (PostgreSQL, DatabaseManager): Order Saved, 101 £20, added, 102 £30 to £35."></picture>

### How each row is handled

Every row gets its own fingerprint. Comparing it with the saved one shows whether to add, update or leave it.

<picture><source media="(max-width: 520px)" srcset="docs/example-small.svg"><source media="(max-width: 1011px)" srcset="docs/example-medium.svg"><img src="docs/example.svg" width="100%" alt="A new order: It isn’t in the database yet. Added. A changed price: The row no longer matches the saved copy. Updated. A missing date: A required box was left empty, so the row is held back and the reason is recorded. Stopped. No changes: It matches what is already there. Left alone. One save, and everyone sees the same numbers. "></picture>

### Before starting

- Java 17 or newer
- PostgreSQL, running on the same computer
- IntelliJ IDEA (the free version is fine)

### Set it up

1. Download the project.

   ```bash
   git clone https://github.com/abdulla777084/Excel-to-PostgreSQL-Automatic-Synchroniser.git
   cd Excel-to-PostgreSQL-Automatic-Synchroniser
   ```

2. Create an empty database.

   ```bash
   createdb excel
   ```

3. Open `src/DatabaseManager.java` and enter your own database username and password.

4. Open the folder in IntelliJ. If the libraries show as missing, add `org.apache.poi:poi-ooxml:5.4.0` and `org.postgresql:postgresql:42.7.5` under **Project Structure → Libraries**.

5. Create the folder the tool watches.

   ```bash
   mkdir -p ~/watch_folder
   ```

6. Run `FolderWatcher`, and leave it running.

7. Save a workbook into `~/watch_folder`. The table is created and filled automatically, and named after the file.


### What the workbook needs

The data goes in a sheet called `main_data`, with headings in the first row. A second sheet, `metadata`, describes each column. At least one column must be a key.

| name | type | length | precision | scale | mandatory | key |
| --- | --- | --- | --- | --- | --- | --- |
| order_id | int |  |  |  | yes | yes |
| customer | varchar | 100 |  |  | yes | no |
| price | decimal |  | 10 | 2 | no | no |
| order_date | date |  |  |  | yes | no |

### Inside the code

| File | What it does |
| --- | --- |
| `FolderWatcher` | Notices when a workbook is created or saved |
| `ExcelProcessor` | Reads the sheets and checks every row |
| `DatabaseManager` | Creates the tables and applies the differences |
| `ColumnDefinition` | Holds the rules for one column |

Changes are found by comparing a hash of each row in a staging table with the final table.

### What comes next

- Automated tests
- A trial with much larger files

</details>
