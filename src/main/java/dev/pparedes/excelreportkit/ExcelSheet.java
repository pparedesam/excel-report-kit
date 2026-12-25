package dev.pparedes.excelreportkit;

import java.lang.annotation.Documented;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Marks a record or POJO as an Excel sheet. Optional: without it the sheet is named after the
 * simple class name and uses the defaults below.
 */
@Documented
@Retention(RetentionPolicy.RUNTIME)
@Target(ElementType.TYPE)
public @interface ExcelSheet {

    /** Sheet name; defaults to the simple class name. Sanitized and truncated to Excel's 31 characters. */
    String name() default "";

    /** Freeze the header row so it stays visible while scrolling. */
    boolean freezeHeader() default true;

    /** Add an auto-filter over the header and data rows. */
    boolean autoFilter() default true;

    /** Label written in the first column of the totals row (only when a column has {@code total = true}). */
    String totalsLabel() default "TOTAL";
}
