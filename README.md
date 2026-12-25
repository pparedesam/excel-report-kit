# excel-report-kit

Annotation-driven Excel export and import for Java 17 records and POJOs on Apache POI: streaming SXSSF output for million-row reports, and imports that collect every row error instead of failing on the first one.

[![CI](https://github.com/pparedesam/excel-report-kit/actions/workflows/ci.yml/badge.svg)](https://github.com/pparedesam/excel-report-kit/actions/workflows/ci.yml)
[![JitPack](https://jitpack.io/v/pparedesam/excel-report-kit.svg)](https://jitpack.io/#pparedesam/excel-report-kit)
![Java](https://img.shields.io/badge/Java-17-orange)
![Apache POI](https://img.shields.io/badge/Apache%20POI-5.4.1-blue)
![License](https://img.shields.io/badge/license-MIT-blue)

## Problem

Back-office systems in banking and finance live on Excel: regulatory extracts, collection reports, bulk uploads of payments or customers. Hand-written POI code gets copied from report to report, loads the whole workbook in memory until a month-end export dies with `OutOfMemoryError`, and upload endpoints reject a 5,000-row file at the first bad cell, so the user fixes one error per attempt.

## Key decisions

1. **Annotations describe the report, not the code.** `@ExcelSheet` and `@ExcelColumn(header, order, format, width, required, total)` on a record or POJO drive both export and import, so the file layout and the parser cannot drift apart. Mappings are resolved once per class (`ClassValue` cache) and invalid ones (unsupported type, duplicate header, `total` on text) fail at startup, not at month end.
2. **Constant memory export.** SXSSF with a 200-row window and compressed temp files; rows come from a `Stream`/`Iterator`, so a JPA stream or JDBC cursor goes straight to the file. A test exports 200k rows under `-Xmx256m` and checks that the live heap does not grow between row 100k and 200k. Past Excel's 1,048,576-row limit it rolls over to `Name (2)`, `Name (3)`...
3. **Native cell types and one style per column.** Numbers, dates and booleans are written as real Excel values with their format (`#,##0.00`, `yyyy-mm-dd`...), never as preformatted strings, so users can sort and sum them. Styles are created once per column because Excel caps a workbook at 64,000 styles.
4. **Totals with formulas and cached values.** `total = true` appends a bold `SUM(C2:Cn)` row per sheet that stays live when users edit the file, and also stores the computed value for readers that do not recalculate.
5. **Imports report everything.** Conversion problems, missing required values and custom `RowValidator` rules come back as `RowError(sheet, row, column, message)` with Excel's own row numbers; valid rows still come through. Columns are matched by header in any order, case-insensitive, and `BigDecimal` scale follows the column format.

## Architecture

```mermaid
flowchart LR
    A["@ExcelSheet / @ExcelColumn<br/>record or POJO"] --> M[SheetMapping<br/>cached reflection, MethodHandles]
    M --> E[ExcelExporter]
    M --> I[ExcelImporter]
    S["Stream&lt;T&gt;"] --> E -->|SXSSF, 200-row window| X[(.xlsx)]
    X --> I -->|convert + RowValidator| R["ImportResult&lt;T&gt;<br/>rows + RowError list"]
```

## Run it

Add JitPack and the dependency (brings `poi-ooxml` transitively):

```xml
<repositories>
    <repository>
        <id>jitpack.io</id>
        <url>https://jitpack.io</url>
    </repository>
</repositories>

<dependency>
    <groupId>com.github.pparedesam</groupId>
    <artifactId>excel-report-kit</artifactId>
    <version>v1.0.0</version>
</dependency>
```

Gradle: `implementation 'com.github.pparedesam:excel-report-kit:v1.0.0'`

```java
@ExcelSheet(name = "Payments")
public record Payment(
        @ExcelColumn(header = "ID", order = 1, required = true) long id,
        @ExcelColumn(header = "Customer", order = 2, width = 30, required = true) String customer,
        @ExcelColumn(header = "Amount", order = 3, format = "#,##0.00", total = true) BigDecimal amount,
        @ExcelColumn(header = "Due date", order = 4, format = "dd/mm/yyyy") LocalDate dueDate,
        @ExcelColumn(header = "Status", order = 5) Status status) {
}

// Export: header styling, frozen header, auto-filter and a totals row out of the box
try (Stream<Payment> rows = paymentRepository.streamAll();
     OutputStream out = Files.newOutputStream(Path.of("payments.xlsx"))) {
    ExcelExporter.forType(Payment.class).write(rows, out);
}

// Import: every problem, with row and column
ImportResult<Payment> result = ExcelImporter.forType(Payment.class)
        .validator((p, errors) -> {
            if (p.amount().signum() <= 0) errors.reject("Amount", "must be greater than zero");
        })
        .read(upload.getInputStream());

result.rows();    // valid rows, in file order
result.errors();  // [Upload!3 [ID]: Expected a whole number but found 'abc', Upload!4 [Customer]: Value is required]
```

Build and test locally:

```bash
mvn -B verify
```

## Tech stack

Java 17 · Apache POI 5.4.1 (poi-ooxml, SXSSF) · Maven · JUnit 5 · GitHub Actions · JitPack

## What I'd add next

- Streaming import with the XSSF SAX event API, so million-row uploads are read with constant memory too.
- Multi-sheet workbooks in one call (`ExcelReport.sheet(A.class, a).sheet(B.class, b)`) and CSV output from the same annotations.
- Optional Jakarta Bean Validation bridge so existing `@NotNull`/`@Positive` constraints become `RowError`s.
