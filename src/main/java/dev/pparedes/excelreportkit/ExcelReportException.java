package dev.pparedes.excelreportkit;

/** Thrown for invalid mappings (unsupported types, duplicate headers) and I/O failures. */
public class ExcelReportException extends RuntimeException {

    public ExcelReportException(String message) {
        super(message);
    }

    public ExcelReportException(String message, Throwable cause) {
        super(message, cause);
    }
}
