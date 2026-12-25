package dev.pparedes.excelreportkit;

import org.apache.poi.ss.util.WorkbookUtil;

import java.lang.invoke.MethodHandle;
import java.lang.invoke.MethodHandles;
import java.lang.reflect.AccessibleObject;
import java.lang.reflect.Constructor;
import java.lang.reflect.Field;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.lang.reflect.Modifier;
import java.lang.reflect.RecordComponent;
import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/**
 * Reflective description of an annotated record or POJO, resolved once per class and cached.
 */
final class SheetMapping<T> {

    private static final ClassValue<SheetMapping<?>> CACHE = new ClassValue<>() {
        @Override
        protected SheetMapping<?> computeValue(Class<?> type) {
            return new SheetMapping<>(type);
        }
    };

    private final Class<T> type;
    private final String sheetName;
    private final boolean freezeHeader;
    private final boolean autoFilter;
    private final String totalsLabel;
    private final List<ColumnMapping> columns;
    private final boolean hasTotals;

    @SuppressWarnings("unchecked")
    static <T> SheetMapping<T> of(Class<T> type) {
        if (type == null) {
            throw new NullPointerException("type must not be null");
        }
        return (SheetMapping<T>) CACHE.get(type);
    }

    private SheetMapping(Class<T> type) {
        this.type = type;
        ExcelSheet sheet = type.getAnnotation(ExcelSheet.class);
        String name = sheet != null && !sheet.name().isBlank() ? sheet.name() : type.getSimpleName();
        this.sheetName = WorkbookUtil.createSafeSheetName(name);
        this.freezeHeader = sheet == null || sheet.freezeHeader();
        this.autoFilter = sheet == null || sheet.autoFilter();
        this.totalsLabel = sheet == null ? "TOTAL" : sheet.totalsLabel();
        this.columns = resolveColumns(type);
        this.hasTotals = columns.stream().anyMatch(ColumnMapping::total);
    }

    private static List<ColumnMapping> resolveColumns(Class<?> type) {
        List<ColumnMapping> result = new ArrayList<>();
        if (type.isRecord()) {
            for (RecordComponent component : type.getRecordComponents()) {
                ExcelColumn column = component.getAnnotation(ExcelColumn.class);
                if (column != null) {
                    Method accessor = accessible(component.getAccessor());
                    result.add(column(type, component.getName(), component.getType(), column, unreflect(accessor)));
                }
            }
        } else {
            for (Class<?> c = type; c != null && c != Object.class; c = c.getSuperclass()) {
                List<ColumnMapping> declared = new ArrayList<>();
                for (Field field : c.getDeclaredFields()) {
                    ExcelColumn column = field.getAnnotation(ExcelColumn.class);
                    if (column != null && !Modifier.isStatic(field.getModifiers())) {
                        declared.add(column(type, field.getName(), field.getType(), column, unreflect(accessible(field))));
                    }
                }
                result.addAll(0, declared); // superclass columns first
            }
        }
        if (result.isEmpty()) {
            throw new ExcelReportException(type.getName() + " has no @ExcelColumn members");
        }
        result.sort(Comparator.comparingInt(ColumnMapping::order)); // stable: ties keep declaration order
        Set<String> headers = new HashSet<>();
        for (ColumnMapping c : result) {
            if (!headers.add(normalizeHeader(c.header()))) {
                throw new ExcelReportException("Duplicate header '" + c.header() + "' in " + type.getName());
            }
        }
        return List.copyOf(result);
    }

    private static ColumnMapping column(Class<?> owner, String name, Class<?> javaType, ExcelColumn column,
                                        MethodHandle getter) {
        ValueKind kind = ValueKind.of(javaType);
        if (kind == null) {
            throw new ExcelReportException("Unsupported type " + javaType.getName() + " for '" + name
                    + "' in " + owner.getName());
        }
        if (column.total() && !kind.isNumeric()) {
            throw new ExcelReportException("total = true requires a numeric type but '" + name + "' is "
                    + javaType.getSimpleName());
        }
        String header = column.header().isBlank() ? name : column.header();
        String format = column.format().isBlank() ? kind.defaultFormat : column.format();
        Integer scale = javaType == BigDecimal.class ? ColumnMapping.scaleOf(format) : null;
        return new ColumnMapping(name, javaType, kind, header, column.order(), format, column.width(),
                column.required(), column.total(), scale, getter);
    }

    private static <A extends AccessibleObject> A accessible(A member) {
        try {
            member.setAccessible(true);
        } catch (RuntimeException ignored) {
            // public members of exported packages stay usable without it
        }
        return member;
    }

    private static MethodHandle unreflect(Object member) {
        try {
            MethodHandles.Lookup lookup = MethodHandles.lookup();
            return member instanceof Method m ? lookup.unreflect(m) : lookup.unreflectGetter((Field) member);
        } catch (IllegalAccessException e) {
            throw new ExcelReportException("Cannot access " + member, e);
        }
    }

    static String normalizeHeader(String header) {
        return header == null ? "" : header.trim().toLowerCase(Locale.ROOT);
    }

    /**
     * Builds an instance from values in {@link #columns()} order. Records use the canonical constructor
     * (unmapped components get their default value); POJOs need a no-arg constructor.
     */
    T instantiate(Object[] values) {
        try {
            if (type.isRecord()) {
                RecordComponent[] components = type.getRecordComponents();
                Class<?>[] types = new Class<?>[components.length];
                Object[] args = new Object[components.length];
                for (int i = 0; i < components.length; i++) {
                    types[i] = components[i].getType();
                    args[i] = defaultValue(types[i]);
                    for (int c = 0; c < columns.size(); c++) {
                        if (columns.get(c).name().equals(components[i].getName()) && values[c] != null) {
                            args[i] = values[c];
                        }
                    }
                }
                Constructor<T> constructor = accessible(type.getDeclaredConstructor(types));
                return constructor.newInstance(args);
            }
            Constructor<T> constructor = accessible(type.getDeclaredConstructor());
            T instance = constructor.newInstance();
            for (int c = 0; c < columns.size(); c++) {
                if (values[c] != null) {
                    Field field = findField(columns.get(c).name());
                    field.set(instance, values[c]);
                }
            }
            return instance;
        } catch (NoSuchMethodException e) {
            throw new ExcelReportException(type.getName() + " needs a no-arg constructor to be imported", e);
        } catch (InvocationTargetException e) {
            Throwable cause = e.getCause();
            if (cause instanceof RuntimeException re) {
                throw re; // e.g. validation in a compact record constructor
            }
            throw new ExcelReportException("Cannot create " + type.getName(), cause);
        } catch (ReflectiveOperationException e) {
            throw new ExcelReportException("Cannot create " + type.getName(), e);
        }
    }

    private Field findField(String name) throws NoSuchFieldException {
        for (Class<?> c = type; c != null && c != Object.class; c = c.getSuperclass()) {
            try {
                return accessible(c.getDeclaredField(name));
            } catch (NoSuchFieldException ignored) {
                // keep walking up
            }
        }
        throw new NoSuchFieldException(name);
    }

    static Object defaultValue(Class<?> type) {
        if (!type.isPrimitive()) {
            return null;
        }
        if (type == boolean.class) {
            return false;
        }
        if (type == int.class) {
            return 0;
        }
        if (type == long.class) {
            return 0L;
        }
        if (type == double.class) {
            return 0d;
        }
        if (type == float.class) {
            return 0f;
        }
        if (type == short.class) {
            return (short) 0;
        }
        if (type == byte.class) {
            return (byte) 0;
        }
        return '\0';
    }

    Class<T> type() {
        return type;
    }

    String sheetName() {
        return sheetName;
    }

    boolean freezeHeader() {
        return freezeHeader;
    }

    boolean autoFilter() {
        return autoFilter;
    }

    String totalsLabel() {
        return totalsLabel;
    }

    List<ColumnMapping> columns() {
        return columns;
    }

    boolean hasTotals() {
        return hasTotals;
    }
}
