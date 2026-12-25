package dev.pparedes.excelreportkit;

import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.List;

final class Fixtures {

    enum Status { PENDING, PAID, OVERDUE }

    @ExcelSheet(name = "Payments")
    record Payment(
            @ExcelColumn(header = "ID", order = 1, required = true) long id,
            @ExcelColumn(header = "Customer", order = 2, width = 30, required = true) String customer,
            @ExcelColumn(header = "Amount", order = 3, format = "#,##0.00", total = true) BigDecimal amount,
            @ExcelColumn(header = "Due date", order = 4, format = "dd/mm/yyyy") LocalDate dueDate,
            @ExcelColumn(header = "Status", order = 5) Status status,
            @ExcelColumn(header = "Paid", order = 6) boolean paid,
            @ExcelColumn(header = "Created at", order = 7) LocalDateTime createdAt,
            @ExcelColumn(header = "Rate", order = 8, format = "0.0000") Double rate,
            String internalNote) {
    }

    /** Mutable JavaBean style class, columns ordered by declaration. */
    static class Customer {
        @ExcelColumn(header = "Code")
        private String code;
        @ExcelColumn(header = "Name")
        private String name;
        @ExcelColumn(header = "Credit line")
        private BigDecimal creditLine;
        @ExcelColumn(header = "Accounts")
        private Integer accounts;
        private String ignored = "not exported";

        Customer() {
        }

        Customer(String code, String name, BigDecimal creditLine, Integer accounts) {
            this.code = code;
            this.name = name;
            this.creditLine = creditLine;
            this.accounts = accounts;
        }

        String code() {
            return code;
        }

        String name() {
            return name;
        }

        BigDecimal creditLine() {
            return creditLine;
        }

        Integer accounts() {
            return accounts;
        }
    }

    static List<Payment> payments(int count) {
        List<Payment> list = new ArrayList<>();
        for (int i = 1; i <= count; i++) {
            list.add(payment(i));
        }
        return list;
    }

    static Payment payment(long i) {
        return new Payment(
                i,
                "Customer " + i,
                BigDecimal.valueOf(i * 1234 + 50, 2),
                i % 7 == 0 ? null : LocalDate.of(2026, 1, 1).plusDays(i % 365),
                Status.values()[(int) (i % 3)],
                i % 2 == 0,
                LocalDateTime.of(2026, 3, 15, 10, 30, 0).plusMinutes(i),
                i % 5 == 0 ? null : i / 1000.0,
                null);
    }

    static <T> byte[] export(ExcelExporter<T> exporter, List<T> rows) {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        exporter.write(rows, out);
        return out.toByteArray();
    }

    private Fixtures() {
    }
}
