package dev.pparedes.excelreportkit;

import dev.pparedes.excelreportkit.Fixtures.Payment;
import org.junit.jupiter.api.Test;

import java.io.OutputStream;
import java.util.concurrent.atomic.AtomicLong;
import java.util.stream.LongStream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

/**
 * Sanity check that export memory does not grow with the row count. Surefire runs with -Xmx256m; a DOM
 * (XSSF) workbook of this size would need several times that.
 */
class StreamingExportTest {

    private static final int ROWS = 200_000;
    private static final long BUDGET_BYTES = 48L * 1024 * 1024;

    @Test
    void exports200kRowsWithinMemoryBudget() {
        long baseline = usedHeapAfterGc();
        long[] measured = new long[2];

        CountingOutputStream out = new CountingOutputStream();
        long written = ExcelExporter.forType(Payment.class).write(
                LongStream.rangeClosed(1, ROWS)
                        .mapToObj(Fixtures::payment) // generated lazily, never held in a list
                        .peek(p -> {
                            if (p.id() == ROWS / 2) {
                                measured[0] = usedHeapAfterGc();
                            } else if (p.id() == ROWS) {
                                measured[1] = usedHeapAfterGc();
                            }
                        }),
                out);

        assertEquals(ROWS, written);
        assertTrue(out.count.get() > 1_000_000, "suspiciously small file: " + out.count.get());
        long atHalf = measured[0] - baseline;
        long atEnd = measured[1] - baseline;
        assertTrue(atEnd < BUDGET_BYTES, "live heap grew by " + atEnd / (1024 * 1024) + " MB");
        // constant memory: the second 100k rows must not add a comparable amount of live data
        assertTrue(atEnd - atHalf < BUDGET_BYTES / 4,
                "heap grew from " + atHalf / 1024 + " KB to " + atEnd / 1024 + " KB between 100k and 200k rows");
    }

    private static long usedHeapAfterGc() {
        Runtime rt = Runtime.getRuntime();
        for (int i = 0; i < 3; i++) {
            System.gc();
        }
        return rt.totalMemory() - rt.freeMemory();
    }

    private static final class CountingOutputStream extends OutputStream {
        final AtomicLong count = new AtomicLong();

        @Override
        public void write(int b) {
            count.incrementAndGet();
        }

        @Override
        public void write(byte[] b, int off, int len) {
            count.addAndGet(len);
        }
    }
}
