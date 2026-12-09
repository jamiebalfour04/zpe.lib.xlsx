import jamiebalfour.zpe.plugin.NativePlugin;
import jamiebalfour.zpe.plugin.ObjectHandle;
import jamiebalfour.zpe.plugin.PluginDescriptor;
import jamiebalfour.zpe.plugin.PluginInfo;
import jamiebalfour.zpe.plugin.Value;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.atomic.AtomicLong;

/** XLSX implementation using ZPE's host-neutral plugin SDK. */
public final class XlsxSdkPlugin implements NativePlugin {
  private static final AtomicLong NEXT = new AtomicLong(1);
  private static final Map<Long, Object> HANDLES = new ConcurrentHashMap<>();
  private static final PluginDescriptor DESCRIPTOR = PluginDescriptor.builder("libXLSX", "1.0").capabilities(PluginInfo.FUNCTIONS | PluginInfo.OBJECTS)
      .function(new PluginDescriptor.Function("xlsx_new", List.of(), "object"))
      .function(new PluginDescriptor.Function("xlsx_open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "object"))
      .object(new PluginDescriptor.ObjectType("ZPEXLSXWorkbook", List.of(), List.of(), List.of(
          new PluginDescriptor.Method("new_file", List.of(), "object"), new PluginDescriptor.Method("open", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("save", List.of(new PluginDescriptor.Parameter("path", "string", false)), "boolean"), new PluginDescriptor.Method("close", List.of(), "boolean"), new PluginDescriptor.Method("add_sheet", List.of(new PluginDescriptor.Parameter("name", "string", false)), "object"), new PluginDescriptor.Method("get_sheet", List.of(new PluginDescriptor.Parameter("name_or_index", "mixed", false)), "object"), new PluginDescriptor.Method("get_sheet_count", List.of(), "number"))))
      .object(new PluginDescriptor.ObjectType("ZPEXLSXSheet", List.of(), List.of(), List.of(
          new PluginDescriptor.Method("set_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("col", "number", false), new PluginDescriptor.Parameter("value", "mixed", false)), "boolean"), new PluginDescriptor.Method("get_cell", List.of(new PluginDescriptor.Parameter("row", "number", false), new PluginDescriptor.Parameter("col", "number", false)), "mixed"), new PluginDescriptor.Method("get_last_row", List.of(), "number"), new PluginDescriptor.Method("get_name", List.of(), "string"))))
      .build();
  private static final class Workbook { XSSFWorkbook value; }
  private static final class Sheet { Workbook workbook; XSSFSheet value; }
  @Override public PluginInfo info() { return new PluginInfo("libXLSX", "1.0", "", PluginInfo.FUNCTIONS | PluginInfo.OBJECTS); }
  @Override public PluginDescriptor descriptor() { return DESCRIPTOR; }
  @Override public Value invoke(String function, List<Value> args) throws Exception { if ("xlsx_new".equals(function)) return workbook(new XSSFWorkbook()); if ("xlsx_open".equals(function)) { try (FileInputStream input = new FileInputStream(string(args, 0))) { return workbook(new XSSFWorkbook(input)); } } throw new IllegalArgumentException("Unknown XLSX function: " + function); }
  @Override public Value construct(String type, List<Value> args) { if ("ZPEXLSXWorkbook".equals(type)) return workbook(new XSSFWorkbook()); throw new IllegalArgumentException("Unknown XLSX object: " + type); }
  @Override public Value method(ObjectHandle handle, String type, String method, List<Value> args) throws Exception { if ("ZPEXLSXWorkbook".equals(type)) return workbookMethod(workbook(handle), method, args); if ("ZPEXLSXSheet".equals(type)) return sheetMethod(sheet(handle), method, args); throw new IllegalArgumentException(type); }
  @Override public void release(ObjectHandle handle, String type) { Object value=HANDLES.remove(handle.value()); if (value instanceof Workbook) try { ((Workbook)value).value.close(); } catch (Exception ignored) {} }
  private static Value workbook(XSSFWorkbook value) { Workbook workbook=new Workbook(); workbook.value=value; return object(workbook); }
  private static Value workbookMethod(Workbook workbook, String method, List<Value> args) throws Exception { switch(method) { case "new_file": workbook.value.close(); workbook.value=new XSSFWorkbook(); return object(workbook); case "open": workbook.value.close(); try(FileInputStream input=new FileInputStream(string(args,0))){workbook.value=new XSSFWorkbook(input);} return Value.bool(true); case "save": try(FileOutputStream output=new FileOutputStream(string(args,0))){workbook.value.write(output);} return Value.bool(true); case "close": workbook.value.close(); return Value.bool(true); case "add_sheet": return sheet(workbook, workbook.value.createSheet(string(args,0))); case "get_sheet_count": return Value.number(workbook.value.getNumberOfSheets()); case "get_sheet": Object selector=args.get(0).value(); XSSFSheet selected=selector instanceof Number? workbook.value.getSheetAt(((Number)selector).intValue()):workbook.value.getSheet((String)selector); return sheet(workbook, selected); default: throw new IllegalArgumentException(method); } }
  private static Value sheetMethod(Sheet sheet, String method, List<Value> args) { switch(method) { case "set_cell": Row target=sheet.value.getRow(row(args,0)); if(target==null) target=sheet.value.createRow(row(args,0)); Cell cell=target.createCell(row(args,1)); Value value=args.get(2); if(value.kind()==Value.Kind.NUMBER) cell.setCellValue(((Number)value.value()).doubleValue()); else if(value.kind()==Value.Kind.BOOLEAN) cell.setCellValue((Boolean)value.value()); else cell.setCellValue(String.valueOf(value.value())); return Value.bool(true); case "get_cell": Row existing=sheet.value.getRow(row(args,0)); if(existing==null) return Value.nil(); Cell read=existing.getCell(row(args,1)); if(read==null) return Value.nil(); if(read.getCellType()==CellType.NUMERIC) return Value.number(read.getNumericCellValue()); if(read.getCellType()==CellType.BOOLEAN) return Value.bool(read.getBooleanCellValue()); return Value.string(read.toString()); case "get_last_row": return Value.number(sheet.value.getLastRowNum()); case "get_name": return Value.string(sheet.value.getSheetName()); default: throw new IllegalArgumentException(method); } }
  private static Value sheet(Workbook workbook, XSSFSheet value) { if(value==null) return Value.nil(); Sheet sheet=new Sheet(); sheet.workbook=workbook; sheet.value=value; return object(sheet); }
  private static Value object(Object value) { long handle=NEXT.getAndIncrement(); HANDLES.put(handle,value); return Value.object(new ObjectHandle(handle)); }
  private static Workbook workbook(ObjectHandle handle) { return (Workbook) HANDLES.get(handle.value()); }
  private static Sheet sheet(ObjectHandle handle) { return (Sheet) HANDLES.get(handle.value()); }
  private static String string(List<Value> args,int i) { return (String)args.get(i).value(); }
  private static int row(List<Value> args,int i) { return ((Number)args.get(i).value()).intValue(); }
}
