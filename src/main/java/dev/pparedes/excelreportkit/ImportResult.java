package dev.pparedes.excelreportkit;

import java.util.List;

/**
 * Outcome of an import: every valid row plus every problem found, so the uploader can fix the file in one go.
 *
 * @param rows   rows that converted and passed validation, in file order
 * @param errors problems found, in file order
 */
public record ImportResult<T>(List<T> rows, List<RowError> errors) {

    public ImportResult {
        rows = List.copyOf(rows);
        errors = List.copyOf(errors);
    }

    public boolean hasErrors() {
        return !errors.isEmpty();
    }
}
