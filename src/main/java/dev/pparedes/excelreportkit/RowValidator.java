package dev.pparedes.excelreportkit;

/**
 * Business validation applied to each successfully converted row during import.
 *
 * <pre>{@code
 * RowValidator<Payment> positive = (payment, errors) -> {
 *     if (payment.amount().signum() <= 0) {
 *         errors.reject("Amount", "must be greater than zero");
 *     }
 * };
 * }</pre>
 */
@FunctionalInterface
public interface RowValidator<T> {

    void validate(T row, Errors errors);

    /** Collects violations for the row being validated. */
    interface Errors {

        /** Reports a problem in the column with the given header. */
        void reject(String column, String message);

        /** Reports a problem that concerns the whole row. */
        default void reject(String message) {
            reject(null, message);
        }
    }
}
