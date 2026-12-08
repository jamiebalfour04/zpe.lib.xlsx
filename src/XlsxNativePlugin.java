import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.logging.log4j.simple.SimpleLoggerContextFactory;
import org.graalvm.nativeimage.*;
import org.graalvm.nativeimage.c.function.CEntryPoint;
import org.graalvm.nativeimage.c.type.*;
import org.graalvm.word.WordFactory;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.util.*;
import java.util.regex.*;

/**
 * GraalVM native adapter for the ZPE XLSX plugin.
 */
public final class XlsxNativePlugin {
  private static final ObjectHandles HANDLES = ObjectHandles.getGlobal();
  private static final Pattern STRING = Pattern.compile("\\\"value\\\"\\s*:\\s*\\\"((?:\\\\.|[^\\\"])*)\\\"");
  private static final Pattern NUMBER = Pattern.compile("\\\"value\\\"\\s*:\\s*(-?[0-9]+(?:\\.[0-9]+)?)");
  private static final String DESCRIPTOR = "{\"abiVersion\":1,\"name\":\"libXLSX\",\"version\":\"1.0\",\"functions\":[" + "{\"name\":\"xlsx_new\",\"parameters\":[],\"returnType\":\"object\"}," + "{\"name\":\"xlsx_open\",\"parameters\":[{\"name\":\"path\",\"type\":\"string\"}],\"returnType\":\"mixed\"}],\"objects\":[" + "{\"name\":\"ZPEXLSXWorkbook\",\"constructorParameters\":[],\"properties\":[],\"methods\":[" + "{\"name\":\"new_file\",\"parameters\":[],\"returnType\":\"object\"},{\"name\":\"open\",\"parameters\":[{\"name\":\"path\",\"type\":\"string\"}],\"returnType\":\"boolean\"},{\"name\":\"save\",\"parameters\":[{\"name\":\"path\",\"type\":\"string\"}],\"returnType\":\"boolean\"},{\"name\":\"close\",\"parameters\":[],\"returnType\":\"boolean\"},{\"name\":\"add_sheet\",\"parameters\":[{\"name\":\"name\",\"type\":\"string\"}],\"returnType\":\"mixed\"},{\"name\":\"get_sheet\",\"parameters\":[{\"name\":\"name_or_index\",\"type\":\"mixed\"}],\"returnType\":\"mixed\"},{\"name\":\"get_sheet_count\",\"parameters\":[],\"returnType\":\"mixed\"}]}," + "{\"name\":\"ZPEXLSXSheet\",\"constructorParameters\":[],\"properties\":[],\"methods\":[" + "{\"name\":\"set_cell\",\"parameters\":[{\"name\":\"row\",\"type\":\"number\"},{\"name\":\"col\",\"type\":\"number\"},{\"name\":\"value\",\"type\":\"mixed\"}],\"returnType\":\"boolean\"},{\"name\":\"get_cell\",\"parameters\":[{\"name\":\"row\",\"type\":\"number\"},{\"name\":\"col\",\"type\":\"number\"}],\"returnType\":\"mixed\"},{\"name\":\"get_last_row\",\"parameters\":[],\"returnType\":\"mixed\"},{\"name\":\"get_name\",\"parameters\":[],\"returnType\":\"mixed\"}]}]}";
  private static CCharPointer descriptor = WordFactory.nullPointer();

  static {
    System.setProperty("log4j2.loggerContextFactory", SimpleLoggerContextFactory.class.getName());
  }

  public static void main(String[] ignored) {
  }

  private static CCharPointer c(String v) {
    byte[] b = v.getBytes(StandardCharsets.UTF_8);
    CCharPointer p = UnmanagedMemory.malloc(b.length + 1);
    for (int i = 0; i < b.length; i++) {
      p.write(i, b[i]);
    }
    p.write(b.length, (byte) 0);
    return p;
  }

  private static String s(CCharPointer p) {
    if (p.isNull()) {
      return "";
    }
    int n = 0;
    while (p.read(n) != 0) {
      n++;
    }
    byte[] b = new byte[n];
    for (int i = 0; i < n; i++) {
      b[i] = p.read(i);
    }
    return new String(b, StandardCharsets.UTF_8);
  }

  private static String unescape(String v) {
    return v.replace("\\n", "\n").replace("\\r", "\r").replace("\\t", "\t").replace("\\\"", "\"").replace("\\\\", "\\");
  }

  private static List<String> strings(String j) {
    ArrayList<String> r = new ArrayList<>();
    Matcher m = STRING.matcher(j);
    while (m.find()) {
      r.add(unescape(m.group(1)));
    }
    return r;
  }

  private static List<Double> numbers(String j) {
    ArrayList<Double> r = new ArrayList<>();
    Matcher m = NUMBER.matcher(j);
    while (m.find()) {
      r.add(Double.parseDouble(m.group(1)));
    }
    return r;
  }

  private static CCharPointer value(String type, String raw) {
    return c("{\"kind\":\"value\",\"value\":{\"type\":\"" + type + "\",\"value\":" + raw + "}}");
  }

  private static CCharPointer bool(boolean v) {
    return value("boolean", Boolean.toString(v));
  }

  private static CCharPointer num(double v) {
    return value("number", Double.toString(v));
  }

  private static CCharPointer text(String v) {
    String q = v.replace("\\", "\\\\").replace("\"", "\\\"");
    return value("string", "\"" + q + "\"");
  }

  private static CCharPointer object(String type, long h) {
    return c("{\"kind\":\"object\",\"objectType\":\"" + type + "\",\"handle\":" + h + "}");
  }

  private static long retain(Object v) {
    return HANDLES.create(v).rawValue();
  }

  private static <T> T handle(long h) {
    return HANDLES.get(WordFactory.pointer(h));
  }

  private static void fail(CCharPointerPointer e, Throwable t) {
    if (e.isNonNull()) {
      e.write(c(t.getMessage() == null ? t.getClass().getSimpleName() : t.getMessage()));
    }
  }

  @CEntryPoint(name = "zpe_graal_plugin_abi_version")
  public static int abi(IsolateThread t) {
    return 1;
  }

  @CEntryPoint(name = "zpe_graal_plugin_descriptor")
  public static CCharPointer descriptor(IsolateThread t) {
    if (descriptor.isNull()) {
      descriptor = c(DESCRIPTOR);
    }
    return descriptor;
  }

  @CEntryPoint(name = "zpe_graal_plugin_create")
  public static long create(IsolateThread t, CCharPointer type, CCharPointer args, CCharPointerPointer e) {
    try {
      if ("ZPEXLSXWorkbook".equals(s(type))) {
        return retain(new WorkbookState());
      }
      throw new IllegalArgumentException("Unknown XLSX object: " + s(type));
    } catch (Throwable x) {
      fail(e, x);
      return 0;
    }
  }

  @CEntryPoint(name = "zpe_graal_plugin_invoke_function")
  public static CCharPointer function(IsolateThread t, CCharPointer name, CCharPointer args, CCharPointerPointer e) {
    String n = s(name);
    try {
      WorkbookState w = new WorkbookState();
      if ("xlsx_new".equals(n)) {
        w.workbook = new XSSFWorkbook();
        w.workbook.createSheet("Sheet1");
        w.closed = false;
        return object("ZPEXLSXWorkbook", retain(w));
      }
      if ("xlsx_open".equals(n)) {
        List<String> a = strings(s(args));
        if (a.isEmpty()) {
          return bool(false);
        }
        try (InputStream in = new FileInputStream(a.get(0))) {
          w.workbook = new XSSFWorkbook(in);
        }
        w.closed = false;
        return object("ZPEXLSXWorkbook", retain(w));
      }
      throw new IllegalArgumentException("Unknown XLSX function '" + n + "'.");
    } catch (Throwable x) {
      if ("xlsx_new".equals(n) || "xlsx_open".equals(n)) {
        return bool(false);
      }
      fail(e, x);
      return WordFactory.nullPointer();
    }
  }

  @CEntryPoint(name = "zpe_graal_plugin_invoke")
  public static CCharPointer invoke(IsolateThread t, long h, CCharPointer type, CCharPointer method, CCharPointer args, CCharPointerPointer e) {
    String n = s(method);
    try {
      Object raw = handle(h);
      String j = s(args);
      List<String> st = strings(j);
      List<Double> nu = numbers(j);
      if (raw instanceof WorkbookState) {
        WorkbookState w = (WorkbookState) raw;
        switch (n) {
          case "new_file":
            w.close();
            w.workbook = new XSSFWorkbook();
            w.workbook.createSheet("Sheet1");
            w.closed = false;
            return object("ZPEXLSXWorkbook", h);
          case "open":
            w.close();
            try (InputStream in = new FileInputStream(st.get(0))) {
              w.workbook = new XSSFWorkbook(in);
            }
            w.closed = false;
            return bool(true);
          case "save":
            w.open();
            try (OutputStream out = new FileOutputStream(st.get(0))) {
              w.workbook.write(out);
            }
            return bool(true);
          case "close":
            w.close();
            return bool(true);
          case "get_sheet_count":
            w.open();
            return num(w.workbook.getNumberOfSheets());
          case "add_sheet":
            w.open();
            String name = st.isEmpty() ? "" : st.get(0);
            if (name.trim().isEmpty()) {
              name = "Sheet" + (w.workbook.getNumberOfSheets() + 1);
            }
            return sheet(w, w.workbook.createSheet(name));
          case "get_sheet":
            w.open();
            if (st.isEmpty() && nu.isEmpty()) {
              return bool(false);
            }
            Sheet sh;
            if (!nu.isEmpty()) {
              int i = nu.get(0).intValue();
              if (i < 0 || i >= w.workbook.getNumberOfSheets()) {
                return bool(false);
              }
              sh = w.workbook.getSheetAt(i);
            } else {
              sh = w.workbook.getSheet(st.get(0));
            }
            return sh == null ? bool(false) : sheet(w, (XSSFSheet) sh);
          default:
            throw new IllegalArgumentException("Unknown XLSX workbook method '" + n + "'.");
        }
      }
      SheetState ss = (SheetState) raw;
      ss.workbook.open();
      switch (n) {
        case "set_cell":
          if (nu.size() < 2) {
            return bool(false);
          }
          int r = nu.get(0).intValue(), c0 = nu.get(1).intValue();
          if (r < 0 || c0 < 0) {
            return bool(false);
          }
          Row row = ss.sheet.getRow(r);
          if (row == null) {
            row = ss.sheet.createRow(r);
          }
          Cell cell = row.getCell(c0);
          if (cell == null) {
            cell = row.createCell(c0);
          }
          String v = st.isEmpty() ? "" : st.get(st.size() - 1);
          if ("true".equalsIgnoreCase(v) || "false".equalsIgnoreCase(v)) {
            cell.setCellValue(Boolean.parseBoolean(v));
          } else if (nu.size() > 2) {
            cell.setCellValue(nu.get(2));
          } else {
            cell.setCellValue(v);
          }
          return bool(true);
        case "get_cell":
          if (nu.size() < 2) {
            return bool(false);
          }
          row = ss.sheet.getRow(nu.get(0).intValue());
          if (row == null) {
            return text("");
          }
          cell = row.getCell(nu.get(1).intValue());
          if (cell == null) {
            return text("");
          }
          switch (cell.getCellType()) {
            case BOOLEAN:
              return bool(cell.getBooleanCellValue());
            case NUMERIC:
              return num(cell.getNumericCellValue());
            case FORMULA:
              return text(cell.getCellFormula());
            default:
              return text(cell.getStringCellValue());
          }
        case "get_last_row":
          return num(ss.sheet.getLastRowNum());
        case "get_name":
          return text(ss.sheet.getSheetName());
        default:
          throw new IllegalArgumentException("Unknown XLSX sheet method '" + n + "'.");
      }
    } catch (Throwable x) {
      fail(e, x);
      return WordFactory.nullPointer();
    }
  }

  private static CCharPointer sheet(WorkbookState w, XSSFSheet s) {
    SheetState ss = new SheetState();
    ss.workbook = w;
    ss.sheet = s;
    return object("ZPEXLSXSheet", retain(ss));
  }

  @CEntryPoint(name = "zpe_graal_plugin_get_property")
  public static CCharPointer get(IsolateThread t, long h, CCharPointer type, CCharPointer p, CCharPointerPointer e) {
    fail(e, new IllegalArgumentException("XLSX objects have no properties."));
    return WordFactory.nullPointer();
  }

  @CEntryPoint(name = "zpe_graal_plugin_set_property")
  public static int set(IsolateThread t, long h, CCharPointer type, CCharPointer p, CCharPointer v, CCharPointerPointer e) {
    fail(e, new IllegalArgumentException("XLSX objects have no writable properties."));
    return 1;
  }

  @CEntryPoint(name = "zpe_graal_plugin_destroy")
  public static void destroy(IsolateThread t, long h, CCharPointer type) {
    ObjectHandle oh = WordFactory.pointer(h);
    Object o = HANDLES.get(oh);
    if (o instanceof WorkbookState) {
      try {
        ((WorkbookState) o).close();
      } catch (IOException ignored) {
      }
    }
    HANDLES.destroy(oh);
  }

  @CEntryPoint(name = "zpe_graal_plugin_free_string")
  public static void free(IsolateThread t, CCharPointer p) {
    if (p.isNonNull()) {
      UnmanagedMemory.free(p);
    }
  }

  private static final class WorkbookState {
    XSSFWorkbook workbook;
    boolean closed = true;

    void close() throws IOException {
      if (workbook != null && !closed) {
        workbook.close();
      }
      workbook = null;
      closed = true;
    }

    void open() {
      if (workbook == null || closed) {
        throw new IllegalStateException("XLSX workbook is not open.");
      }
    }
  }

  private static final class SheetState {
    WorkbookState workbook;
    XSSFSheet sheet;
  }
}
