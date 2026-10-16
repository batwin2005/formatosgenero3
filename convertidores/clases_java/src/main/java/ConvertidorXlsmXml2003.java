import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamWriter;
import java.io.BufferedOutputStream;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.nio.charset.Charset;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.LocalDateTime;
import java.time.temporal.ChronoUnit;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

public final class ConvertidorXlsmXml2003 {
    private static final String MAIN_NS =
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String REL_NS =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String SS_NS =
            "urn:schemas-microsoft-com:office:spreadsheet";

    private ConvertidorXlsmXml2003() {
    }

    public static void main(String[] args) {
        run(args, "xml");
    }

    public static void runCsv(String[] args) {
        run(args, "csv");
    }

    public static void runHtml(String[] args) {
        run(args, "html");
    }

    public static void runPdf(String[] args) {
        run(args, "pdf");
    }

    private static void run(String[] args, String format) {
        boolean csv = "csv".equals(format);
        if (args.length < 1 || args.length > 2) {
            String jarName = "convertidor-xlsm-" + ("xml".equals(format) ? "xml2003" : format)
                    + ".jar";
            String outputExtension = format;
            System.err.println("Uso: java -jar " + jarName
                    + " <entrada.xlsm> [salida." + outputExtension + "]");
            System.exit(2);
        }

        try {
            Path input = Paths.get(args[0]).toAbsolutePath().normalize();
            Path output = args.length == 2
                    ? Paths.get(args[1]).toAbsolutePath().normalize()
                    : defaultOutput(input, format);
            convert(input, output, format);
        } catch (Exception e) {
            System.err.println("Error: " + e.getMessage());
            System.exit(1);
        }
    }

    private static Path defaultOutput(Path input, String format) {
        String name = input.getFileName().toString();
        int dot = name.lastIndexOf('.');
        return input.resolveSibling((dot < 0 ? name : name.substring(0, dot))
                + "-" + format + "." + format);
    }

    private static void convert(Path input, Path output, String format) throws Exception {
        boolean csv = "csv".equals(format);
        if (!Files.isRegularFile(input)) {
            throw new IllegalArgumentException("No se encuentra el archivo: " + input);
        }
        if (input.equals(output)) {
            throw new IllegalArgumentException("El archivo de salida no puede ser el de entrada.");
        }
        String extension = extension(input);
        if (!extension.equals("xlsm") && !extension.equals("xlsx")) {
            throw new IllegalArgumentException("El archivo de entrada debe ser .xlsm o .xlsx.");
        }

        Path parent = output.getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }

        try (ZipFile zip = new ZipFile(input.toFile())) {
            Workbook workbook = readWorkbook(zip);
            Sheet single = null;
            if (csv || "pdf".equals(format)) {
                single = selectDataSheet(workbook);
            }
            try (OutputStream stream = new BufferedOutputStream(Files.newOutputStream(output))) {
                if ("csv".equals(format)) {
                    writeCsv(single, stream);
                } else if ("html".equals(format)) {
                    writeHtml(workbook, stream);
                } else if ("pdf".equals(format)) {
                    writePdf(single, workbook.styles, stream);
                } else {
                    writeWorkbook(workbook, stream);
                }
            }
            System.out.println("Convertido: " + output);
            System.out.println((csv ? "Filas con datos: "
                    + (single.rows.size()) : "Hojas: "
                    + workbook.sheets.size()) + "; celdas con contenido: "
                    + workbook.cellCount);
            if ("xml".equals(format)) {
                System.out.println("Las macros, imagenes y objetos graficos no se incluyen "
                        + "en XML Spreadsheet 2003.");
            }
            if (("xml".equals(format) || "pdf".equals(format)) && workbook.formulaCount > 0) {
                System.out.println("Aviso: " + workbook.formulaCount
                        + " fórmulas se exportaron como sus últimos resultados guardados.");
            }
        }
    }

    private static String extension(Path path) {
        String name = path.getFileName().toString();
        int dot = name.lastIndexOf('.');
        return dot < 0 ? "" : name.substring(dot + 1).toLowerCase();
    }

    private static Sheet selectDataSheet(Workbook workbook) {
        List<Sheet> visible = workbook.sheets;
        if (visible.size() == 1) {
            return visible.get(0);
        }
        List<Sheet> data = new ArrayList<>();
        for (Sheet sheet : visible) {
            if (!isHelpSheet(sheet.name)) {
                data.add(sheet);
            }
        }
        if (data.size() == 1) {
            System.out.println("Hoja usada: " + data.get(0).name
                    + " (de " + visible.size() + " hojas visibles se excluyeron "
                    + (visible.size() - 1) + " de ayuda).");
            return data.get(0);
        }
        throw new IllegalArgumentException("Este formato necesita una sola hoja de datos "
                + "visible; el libro tiene " + visible.size() + " hojas visibles y "
                + data.size() + " quedan al excluir las de ayuda (" + sheetNames(visible) + ").");
    }

    private static boolean isHelpSheet(String name) {
        return name != null && name.toUpperCase().contains("AYUDA");
    }

    private static String sheetNames(List<Sheet> sheets) {
        StringBuilder builder = new StringBuilder();
        for (Sheet sheet : sheets) {
            if (builder.length() > 0) {
                builder.append(", ");
            }
            builder.append(sheet.name);
        }
        return builder.toString();
    }

    private static Workbook readWorkbook(ZipFile zip) throws Exception {
        Document workbookDoc = readXml(zip, "xl/workbook.xml");
        Document relsDoc = readXml(zip, "xl/_rels/workbook.xml.rels");
        Map<String, String> targets = new HashMap<>();
        for (Element relationship : children(relsDoc.getDocumentElement(), "Relationship")) {
            targets.put(relationship.getAttribute("Id"), relationship.getAttribute("Target"));
        }

        List<String> sharedStrings = readSharedStrings(zip);
        StyleCatalog styles = readStyles(zip);
        List<Sheet> sheets = new ArrayList<>();
        int cells = 0;
        int formulas = 0;
        for (Element item : descendants(workbookDoc.getDocumentElement(), "sheet")) {
            String state = item.getAttribute("state");
            if (!state.isEmpty() && !"visible".equals(state)) {
                continue;
            }
            String name = item.getAttribute("name");
            String relationshipId = item.getAttributeNS(REL_NS, "id");
            String target = targets.get(relationshipId);
            if (target == null || target.isEmpty()) {
                throw new IllegalArgumentException("No se encontró la hoja: " + name);
            }
            String sheetPath = resolvePackagePath("xl", target);
            Document sheetDoc = readXml(zip, sheetPath);
            Sheet sheet = readSheet(name, sheetDoc, sharedStrings, styles);
            cells += sheet.cellCount;
            formulas += sheet.formulaCount;
            sheets.add(sheet);
        }
        if (sheets.isEmpty()) {
            throw new IllegalArgumentException("El libro no contiene hojas visibles.");
        }
        return new Workbook(sheets, styles, cells, formulas);
    }

    private static String resolvePackagePath(String base, String target) {
        String path = target.startsWith("/")
                ? target.substring(1)
                : Paths.get(base).resolve(target).normalize().toString().replace('\\', '/');
        while (path.startsWith("../")) {
            path = path.substring(3);
        }
        return path;
    }

    private static List<String> readSharedStrings(ZipFile zip) throws Exception {
        ZipEntry entry = zip.getEntry("xl/sharedStrings.xml");
        if (entry == null) {
            return List.of();
        }
        Document doc = readXml(zip, entry.getName());
        List<String> strings = new ArrayList<>();
        for (Element item : children(doc.getDocumentElement(), "si")) {
            strings.add(textRuns(item));
        }
        return strings;
    }

    private static StyleCatalog readStyles(ZipFile zip) throws Exception {
        ZipEntry entry = zip.getEntry("xl/styles.xml");
        if (entry == null) {
            return new StyleCatalog(List.of(
                    new CellStyle("s0", 0, 0, 0, null, false, null)));
        }
        Document doc = readXml(zip, entry.getName());
        Map<Integer, String> numberFormats = new HashMap<>();
        Element formats = firstChild(doc.getDocumentElement(), "numFmts");
        if (formats != null) {
            for (Element format : children(formats, "numFmt")) {
                numberFormats.put(integer(format.getAttribute("numFmtId"), 0),
                        format.getAttribute("formatCode"));
            }
        }

        Element xfs = firstChild(doc.getDocumentElement(), "cellXfs");
        List<Element> records = xfs == null ? List.of() : children(xfs, "xf");
        List<CellStyle> styles = new ArrayList<>();
        for (int i = 0; i < records.size(); i++) {
            Element xf = records.get(i);
            int fontId = integer(xf.getAttribute("fontId"), 0);
            int fillId = integer(xf.getAttribute("fillId"), 0);
            int borderId = integer(xf.getAttribute("borderId"), 0);
            int numFmtId = integer(xf.getAttribute("numFmtId"), 0);
            Element alignment = firstChild(xf, "alignment");
            String numberFormat = numberFormats.getOrDefault(numFmtId, builtInFormat(numFmtId));
            styles.add(new CellStyle("s" + i, fontId, fillId, borderId, numberFormat,
                    isDateFormat(numFmtId, numberFormat),
                    alignment == null ? null : new Alignment(alignment)));
        }
        if (styles.isEmpty()) {
            styles.add(new CellStyle("s0", 0, 0, 0, null, false, null));
        }
        return new StyleCatalog(styles, doc.getDocumentElement());
    }

    private static String builtInFormat(int id) {
        return switch (id) {
            case 1 -> "0";
            case 2 -> "0.00";
            case 3 -> "#,##0";
            case 4 -> "#,##0.00";
            case 9 -> "0%";
            case 10 -> "0.00%";
            case 11 -> "0.00E+00";
            case 12 -> "# ?/?";
            case 13 -> "# ??/??";
            case 14 -> "m/d/yy";
            case 15 -> "d-mmm-yy";
            case 16 -> "d-mmm";
            case 17 -> "mmm-yy";
            case 18 -> "h:mm AM/PM";
            case 19 -> "h:mm:ss AM/PM";
            case 20 -> "h:mm";
            case 21 -> "h:mm:ss";
            case 22 -> "m/d/yy h:mm";
            case 37 -> "#,##0 ;(#,##0)";
            case 38 -> "#,##0 ;[Red](#,##0)";
            case 39 -> "#,##0.00;(#,##0.00)";
            case 40 -> "#,##0.00;[Red](#,##0.00)";
            case 45 -> "mm:ss";
            case 46 -> "[h]:mm:ss";
            case 47 -> "mmss.0";
            case 48 -> "##0.0E+0";
            case 49 -> "@";
            default -> null;
        };
    }

    private static Sheet readSheet(String name, Document doc, List<String> sharedStrings,
                                   StyleCatalog styles) {
        Element sheetData = firstChild(doc.getDocumentElement(), "sheetData");
        TreeMap<Integer, Row> rows = new TreeMap<>();
        int cellCount = 0;
        int formulaCount = 0;
        if (sheetData != null) {
            for (Element rowElement : children(sheetData, "row")) {
                int rowIndex = integer(rowElement.getAttribute("r"), rows.size() + 1);
                Row row = new Row(rowIndex,
                        decimalAttribute(rowElement, "ht"),
                        truthy(rowElement.getAttribute("hidden")));
                boolean hasData = false;
                for (Element cellElement : children(rowElement, "c")) {
                    Cell cell = readCell(cellElement, sharedStrings, styles);
                    if (cell.column < 1) {
                        continue;
                    }
                    if (cell.value != null && !cell.value.isEmpty()) {
                        hasData = true;
                        cellCount++;
                    }
                    if (cell.formula) {
                        formulaCount++;
                    }
                    if ((cell.value != null && !cell.value.isEmpty()) || cell.formula) {
                        row.cells.put(cell.column, cell);
                    }
                }
                if (hasData) {
                    rows.put(rowIndex, row);
                }
            }
        }
        List<Column> columns = new ArrayList<>();
        Element colsElement = firstChild(doc.getDocumentElement(), "cols");
        if (colsElement != null) {
            for (Element col : children(colsElement, "col")) {
                columns.add(new Column(integer(col.getAttribute("min"), 1),
                        integer(col.getAttribute("max"), 1),
                        spreadsheetColumnWidth(decimalAttribute(col, "width")),
                        truthy(col.getAttribute("hidden"))));
            }
        }
        Map<Long, Merge> merges = new HashMap<>();
        Element mergeCells = firstChild(doc.getDocumentElement(), "mergeCells");
        if (mergeCells != null) {
            for (Element merge : children(mergeCells, "mergeCell")) {
                String[] range = merge.getAttribute("ref").split(":");
                if (range.length == 2) {
                    CellAddress start = parseAddress(range[0]);
                    CellAddress end = parseAddress(range[1]);
                    merges.put(key(start.row, start.column),
                            new Merge(Math.max(0, end.column - start.column),
                                    Math.max(0, end.row - start.row)));
                }
            }
        }
        return new Sheet(name, rows, columns, merges, cellCount, formulaCount);
    }

    private static Cell readCell(Element element, List<String> sharedStrings,
                                 StyleCatalog styles) {
        CellAddress address = parseAddress(element.getAttribute("r"));
        int style = styles.normalizeStyle(integer(element.getAttribute("s"), 0));
        String type = element.getAttribute("t");
        Element valueElement = firstChild(element, "v");
        String value = valueElement == null ? null : valueElement.getTextContent();
        boolean formula = firstChild(element, "f") != null;
        String dataType = "Number";
        if ("s".equals(type)) {
            int index = integer(value, -1);
            value = index >= 0 && index < sharedStrings.size() ? sharedStrings.get(index) : "";
            dataType = "String";
        } else if ("inlineStr".equals(type)) {
            Element inline = firstChild(element, "is");
            value = inline == null ? "" : textRuns(inline);
            dataType = "String";
        } else if ("str".equals(type) || "e".equals(type)) {
            dataType = "String";
        } else if ("b".equals(type)) {
            dataType = "Boolean";
        }
        if ("Number".equals(dataType) && value != null && styles.isDateStyle(style)) {
            value = excelDate(value);
            dataType = "DateTime";
        }
        return new Cell(address.column, style, dataType, value, formula);
    }

    private static boolean isDateFormat(int formatId, String format) {
        if ((formatId >= 14 && formatId <= 22) || (formatId >= 27 && formatId <= 36)
                || (formatId >= 45 && formatId <= 47) || (formatId >= 50 && formatId <= 58)) {
            return true;
        }
        if (format == null || format.isEmpty()) {
            return false;
        }
        String normalized = format.toLowerCase()
                .replaceAll("\"[^\"]*\"", "")
                .replaceAll("\\\\.", "")
                .replaceAll("\\[[^]]*]", "");
        if ("general".equals(normalized)) {
            return false;
        }
        return normalized.matches(".*[yd].*")
                || normalized.matches(".*h.*")
                || normalized.matches(".*m.*");
    }

    private static String excelDate(String serial) {
        try {
            double value = Double.parseDouble(serial);
            long seconds = (long) (value * 86400.0);
            LocalDateTime date = LocalDateTime.of(1899, 12, 30, 0, 0)
                    .plus(seconds, ChronoUnit.SECONDS);
            return date.toString();
        } catch (RuntimeException e) {
            return serial;
        }
    }

    private static void writeWorkbook(Workbook workbook, OutputStream output) throws Exception {
        XMLStreamWriter xml = XMLOutputFactory.newFactory()
                .createXMLStreamWriter(output, "UTF-8");
        xml.writeStartDocument("UTF-8", "1.0");
        xml.writeStartElement("ss", "Workbook", SS_NS);
        xml.writeNamespace("ss", SS_NS);
        xml.writeStartElement("ss", "Styles", SS_NS);
        writeStyles(xml, workbook.styles);
        xml.writeEndElement();
        for (Sheet sheet : workbook.sheets) {
            xml.writeStartElement("ss", "Worksheet", SS_NS);
            xml.writeAttribute("ss", SS_NS, "Name", sheet.name);
            xml.writeStartElement("ss", "Table", SS_NS);
            for (Column column : sheet.columns) {
                xml.writeEmptyElement("ss", "Column", SS_NS);
                xml.writeAttribute("ss", SS_NS, "Index", Integer.toString(column.min));
                if (column.max > column.min) {
                    xml.writeAttribute("ss", SS_NS, "Span",
                            Integer.toString(column.max - column.min));
                }
                if (column.width != null) {
                    xml.writeAttribute("ss", SS_NS, "Width", column.width);
                }
                if (column.hidden) {
                    xml.writeAttribute("ss", SS_NS, "Hidden", "1");
                }
            }
            for (Row row : sheet.rows.values()) {
                xml.writeStartElement("ss", "Row", SS_NS);
                xml.writeAttribute("ss", SS_NS, "Index", Integer.toString(row.index));
                if (row.height != null) {
                    xml.writeAttribute("ss", SS_NS, "Height", row.height);
                }
                if (row.hidden) {
                    xml.writeAttribute("ss", SS_NS, "Hidden", "1");
                }
                for (Cell cell : row.cells.values()) {
                    writeCell(xml, sheet, row.index, cell);
                }
                xml.writeEndElement();
            }
            xml.writeEndElement();
            xml.writeEndElement();
        }
        xml.writeEndElement();
        xml.writeEndDocument();
        xml.flush();
    }

    private static void writeCsv(Sheet sheet, OutputStream output) throws Exception {
        Writer writer = new OutputStreamWriter(output, StandardCharsets.UTF_8);
        writer.write('\uFEFF');
        int lastColumn = 0;
        for (Row row : sheet.rows.values()) {
            if (!row.cells.isEmpty()) {
                lastColumn = Math.max(lastColumn, row.cells.lastKey());
            }
        }
        for (Row row : sheet.rows.values()) {
            for (int column = 1; column <= lastColumn; column++) {
                if (column > 1) {
                    writer.write(';');
                }
                Cell cell = row.cells.get(column);
                if (cell != null && cell.value != null) {
                    writeCsvValue(writer, displayValue(cell));
                }
            }
            writer.write("\r\n");
        }
        writer.flush();
    }

    private static void writeCsvValue(Writer writer, String value) throws Exception {
        boolean quote = value.indexOf(';') >= 0
                || value.indexOf('"') >= 0
                || value.indexOf('\r') >= 0
                || value.indexOf('\n') >= 0;
        if (quote) {
            writer.write('"');
        }
        for (int i = 0; i < value.length(); i++) {
            char character = value.charAt(i);
            if (character == '"') {
                writer.write("\"\"");
            } else {
                writer.write(character);
            }
        }
        if (quote) {
            writer.write('"');
        }
    }

    private static void writeHtml(Workbook workbook, OutputStream output) throws Exception {
        Writer writer = new OutputStreamWriter(output, StandardCharsets.UTF_8);
        writer.write("<!DOCTYPE html>\n<html lang=\"es\"><head><meta charset=\"UTF-8\">");
        writer.write("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">");
        writer.write("<title>Conversion de Excel</title><style>");
        writer.write("body{font-family:Arial,sans-serif;margin:20px;color:#222}");
        writer.write(".sheet-wrap{width:100%;overflow-x:auto;margin-bottom:24px}");
        writer.write("table{border-collapse:collapse;table-layout:fixed;width:max-content}");
        writer.write("td{padding:4px 6px;box-sizing:border-box;white-space:normal;overflow-wrap:normal;word-break:normal;vertical-align:middle}");
        writer.write("@media print{body{margin:8mm}.sheet-wrap{overflow:visible;width:auto}table{page-break-inside:auto}tr{page-break-inside:avoid;page-break-after:auto}}");
        writer.write("</style></head><body>");
        for (Sheet sheet : workbook.sheets) {
            writer.write("<div class=\"sheet-wrap\"><table>");
            int lastColumn = lastColumn(sheet);
            writer.write("<colgroup>");
            for (int column = 1; column <= lastColumn; column++) {
                writer.write("<col");
                double width = htmlColumnWidth(sheet, workbook.styles, column);
                if (width > 0) {
                    writer.write(" style=\"width:");
                    writer.write(pdfNumber(width));
                    writer.write("px\"");
                }
                writer.write(">");
            }
            writer.write("</colgroup>");
            for (Row row : sheet.rows.values()) {
                if (row.height != null) {
                    writer.write("<tr style=\"height:");
                    writer.write(row.height);
                    writer.write("pt\">");
                } else {
                    writer.write("<tr>");
                }
                for (int column = 1; column <= lastColumn; column++) {
                    if (isMergedChild(sheet, row.index, column)) {
                        continue;
                    }
                    Cell cell = row.cells.get(column);
                    Merge merge = sheet.merges.get(key(row.index, column));
                    writer.write("<td");
                    if (merge != null && merge.across > 0) {
                        writer.write(" colspan=\"");
                        writer.write(Integer.toString(merge.across + 1));
                        writer.write("\"");
                    }
                    if (merge != null && merge.down > 0) {
                        writer.write(" rowspan=\"");
                        writer.write(Integer.toString(merge.down + 1));
                        writer.write("\"");
                    }
                    if (cell != null) {
                        boolean plainText = cell.value != null && cell.value.contains("@");
                        String css = htmlStyle(workbook.styles, cell.style, plainText);
                        if (!css.isEmpty()) {
                            writer.write(" style=\"");
                            writeHtmlAttributeEscaped(writer, css);
                            writer.write("\"");
                        }
                    }
                    writer.write(">");
                    if (cell != null && cell.value != null) {
                        writeHtmlEscaped(writer, displayValue(cell));
                    }
                    writer.write("</td>");
                }
                writer.write("</tr>\n");
            }
            writer.write("</table></div>");
        }
        writer.write("</body></html>");
        writer.flush();
    }

    private static double columnWidth(Sheet sheet, int columnIndex) {
        for (Column column : sheet.columns) {
            if (columnIndex >= column.min && columnIndex <= column.max
                    && column.width != null) {
                try {
                    return Double.parseDouble(column.width);
                } catch (NumberFormatException e) {
                    return 0;
                }
            }
        }
        return 64;
    }

    private static double htmlColumnWidth(Sheet sheet, StyleCatalog styles, int columnIndex) {
        double width = columnWidth(sheet, columnIndex) * 96.0 / 72.0;
        for (Row row : sheet.rows.values()) {
            if (isMergedChild(sheet, row.index, columnIndex)) {
                continue;
            }
            Cell cell = row.cells.get(columnIndex);
            if (cell == null || cell.value == null || cell.value.isEmpty()) {
                continue;
            }
            CellStyle style = styles.styleAt(cell.style);
            double fontSize = htmlFontSize(styles, style);
            double requiredWidth = cell.value.length() * fontSize * 0.58
                    * 96.0 / 72.0 + 16;
            width = Math.max(width, requiredWidth);
        }
        return Math.min(width, 480);
    }

    private static double htmlFontSize(StyleCatalog catalog, CellStyle style) {
        Element font = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "fonts"), "font", style.fontId);
        Element size = firstChild(font, "sz");
        if (size == null) {
            return 10;
        }
        try {
            return Double.parseDouble(size.getAttribute("val"));
        } catch (NumberFormatException e) {
            return 10;
        }
    }

    private static boolean isMergedChild(Sheet sheet, int row, int column) {
        for (Map.Entry<Long, Merge> entry : sheet.merges.entrySet()) {
            int startRow = (int) (entry.getKey() >> 32);
            int startColumn = (int) (long) entry.getKey();
            Merge merge = entry.getValue();
            if (row >= startRow && row <= startRow + merge.down
                    && column >= startColumn && column <= startColumn + merge.across
                    && (row != startRow || column != startColumn)) {
                return true;
            }
        }
        return false;
    }

    private static String htmlStyle(StyleCatalog catalog, int styleIndex, boolean plainText) {
        CellStyle style = catalog.styleAt(styleIndex);
        if (style == null || catalog.root == null) {
            return "";
        }
        StringBuilder css = new StringBuilder();
        Element font = indexedChild(firstChild(catalog.root, "fonts"), "font", style.fontId);
        if (font != null) {
            Element name = firstChild(font, "name");
            Element size = firstChild(font, "sz");
            if (name != null && !name.getAttribute("val").isEmpty()) {
                appendCss(css, "font-family", "'" + name.getAttribute("val").replace("'", "") + "'");
            }
            if (plainText) {
                appendCss(css, "font-size", "8pt");
            } else if (size != null && !size.getAttribute("val").isEmpty()) {
                appendCss(css, "font-size", size.getAttribute("val") + "pt");
            }
            if (firstChild(font, "b") != null) {
                appendCss(css, "font-weight", "bold");
            }
            if (firstChild(font, "i") != null) {
                appendCss(css, "font-style", "italic");
            }
            Element underline = firstChild(font, "u");
            if (underline != null && !plainText) {
                appendCss(css, "text-decoration", "underline");
            }
            String color = colorHex(firstChild(font, "color"));
            if (color != null) {
                appendCss(css, "color", color);
            }
        }
        Element fill = indexedChild(firstChild(catalog.root, "fills"), "fill", style.fillId);
        Element pattern = firstChild(fill, "patternFill");
        if (pattern != null && "solid".equals(pattern.getAttribute("patternType"))) {
            String color = colorHex(firstChild(pattern, "fgColor"));
            if (color != null) {
                appendCss(css, "background-color", color);
            }
        }
        Element border = indexedChild(firstChild(catalog.root, "borders"), "border", style.borderId);
        if (border != null) {
            for (String side : List.of("left", "right", "top", "bottom")) {
                Element edge = firstChild(border, side);
                if (edge != null && !edge.getAttribute("style").isEmpty()) {
                    String color = colorHex(firstChild(edge, "color"));
                    appendCss(css, "border-" + side,
                            borderCss(edge.getAttribute("style"), color));
                }
            }
        }
        if (style.alignment != null) {
            String horizontal = cssHorizontal(style.alignment.horizontal);
            if (horizontal != null) {
                appendCss(css, "text-align", horizontal);
            }
            String vertical = cssVertical(style.alignment.vertical);
            if (vertical != null) {
                appendCss(css, "vertical-align", vertical);
            }
            if (style.alignment.wrap) {
                appendCss(css, "white-space", "pre-wrap");
            }
        }
        return css.toString();
    }

    private static String borderCss(String style, String color) {
        String line = switch (style) {
            case "dashed", "mediumDashed", "dashDot", "dashDotDot" -> "dashed";
            case "dotted", "hair" -> "dotted";
            case "double" -> "double";
            default -> "solid";
        };
        String weight = "medium".equals(style) || "thick".equals(style)
                ? "2px" : "1px";
        return weight + " " + line + " " + (color == null ? "#808080" : color);
    }

    private static String cssHorizontal(String value) {
        switch (value) {
            case "center":
            case "centerContinuous":
                return "center";
            case "right":
                return "right";
            case "justify":
                return "justify";
            case "left":
            case "general":
                return "left";
            default:
                return null;
        }
    }

    private static String cssVertical(String value) {
        switch (value) {
            case "center":
                return "middle";
            case "top":
                return "top";
            case "bottom":
                return "bottom";
            default:
                return null;
        }
    }

    private static void appendCss(StringBuilder css, String property, String value) {
        if (css.length() > 0) {
            css.append(';');
        }
        css.append(property).append(':').append(value);
    }

    private static void writeHtmlEscaped(Writer writer, String value) throws Exception {
        for (int i = 0; i < value.length(); i++) {
            switch (value.charAt(i)) {
                case '&' -> writer.write("&amp;");
                case '<' -> writer.write("&lt;");
                case '>' -> writer.write("&gt;");
                case '"' -> writer.write("&quot;");
                case '\'' -> writer.write("&#39;");
                default -> writer.write(value.charAt(i));
            }
        }
    }

    private static void writeHtmlAttributeEscaped(Writer writer, String value) throws Exception {
        writeHtmlEscaped(writer, value);
    }

    private static void writePdf(Sheet sheet, StyleCatalog styles, OutputStream output)
            throws Exception {
        final double pageWidth = 842;
        final double pageHeight = 595;
        final double margin = 28;
        final double usableWidth = pageWidth - margin * 2;
        final double baseFontSize = 8;
        int lastColumn = lastColumn(sheet);
        double[] columnWidths = new double[lastColumn + 1];
        for (int column = 1; column <= lastColumn; column++) {
            double templateWidth = columnWidth(sheet, column);
            if (templateWidth > 0) {
                columnWidths[column] = templateWidth;
            } else {
                int longest = 4;
                for (Row row : sheet.rows.values()) {
                    Cell cell = row.cells.get(column);
                    if (cell != null && cell.value != null) {
                        longest = Math.max(longest, Math.min(42, cell.value.length()));
                    }
                }
                columnWidths[column] = Math.max(24, longest * 4.2 + 8);
            }
        }
        for (Row row : sheet.rows.values()) {
            for (Cell cell : row.cells.values()) {
                if (cell.value != null && cell.value.contains("@")) {
                    CellStyle style = styles.styleAt(cell.style);
                    double sourceFontSize = pdfFontSize(styles, style, baseFontSize);
                    double emailWidth = cell.value.length() * sourceFontSize * 0.58 + 12;
                    columnWidths[cell.column] = Math.max(columnWidths[cell.column], emailWidth);
                }
            }
        }
        double tableWidth = 0;
        for (int column = 1; column <= lastColumn; column++) {
            tableWidth += columnWidths[column];
        }
        double scale = Math.min(1, usableWidth / Math.max(1, tableWidth));
        double fontSize = baseFontSize * scale;
        double lineHeight = Math.max(5, fontSize * 1.15);
        double[] scaledWidths = new double[lastColumn + 1];
        for (int column = 1; column <= lastColumn; column++) {
            scaledWidths[column] = columnWidths[column] * scale;
        }
        int headerRow = findHeaderRow(sheet);
        List<PdfRow> rows = new ArrayList<>();
        for (Row row : sheet.rows.values()) {
            rows.add(new PdfRow(row, pdfRowHeight(sheet, styles, row, scaledWidths,
                    fontSize, lastColumn),
                    row.index == headerRow));
        }

        List<byte[]> pageStreams = new ArrayList<>();
        List<PdfRow> currentPage = new ArrayList<>();
        double availableHeight = pageHeight - margin * 2;
        double usedHeight = 0;
        for (PdfRow row : rows) {
            if (!currentPage.isEmpty() && usedHeight + row.height > availableHeight) {
                pageStreams.add(createPdfPage(sheet, styles, currentPage, scaledWidths, lastColumn,
                        fontSize, lineHeight, pageWidth, pageHeight, margin));
                currentPage = new ArrayList<>();
                usedHeight = 0;
                PdfRow header = findPdfHeader(rows);
                if (header != null && row != header) {
                    currentPage.add(header);
                    usedHeight += header.height;
                }
            }
            currentPage.add(row);
            usedHeight += row.height;
        }
        if (!currentPage.isEmpty()) {
            pageStreams.add(createPdfPage(sheet, styles, currentPage, scaledWidths, lastColumn,
                    fontSize, lineHeight, pageWidth, pageHeight, margin));
        }
        writePdfDocument(pageStreams, pageWidth, pageHeight, output);
    }

    private static int lastColumn(Sheet sheet) {
        int lastColumn = 0;
        for (Row row : sheet.rows.values()) {
            if (!row.cells.isEmpty()) {
                lastColumn = Math.max(lastColumn, row.cells.lastKey());
            }
        }
        return lastColumn;
    }

    private static int findHeaderRow(Sheet sheet) {
        int headerRow = -1;
        int maxCells = 1;
        for (Row row : sheet.rows.values()) {
            if (row.cells.size() > maxCells) {
                maxCells = row.cells.size();
                headerRow = row.index;
            }
        }
        return headerRow == -1 && !sheet.rows.isEmpty()
                ? sheet.rows.firstKey() : headerRow;
    }

    private static double pdfRowHeight(Sheet sheet, StyleCatalog styles, Row row, double[] widths,
                                       double fontSize, int lastColumn) {
        double maxHeight = 12;
        for (int column = 1; column <= lastColumn; column++) {
            Cell cell = row.cells.get(column);
            if (cell != null && cell.value != null) {
                String value = displayValue(cell);
                Merge merge = sheet.merges.get(key(row.index, column));
                double cellWidth = mergedWidth(widths, column, merge);
                CellStyle style = styles.styleAt(cell.style);
                double cellFontSize = pdfFontSize(styles, style, fontSize);
                int charLimit = Math.max(1,
                        (int) (Math.max(5, cellWidth - 6)
                                / Math.max(1, cellFontSize * 0.48)));
                int lineCount = wrapText(value, charLimit).size();
                maxHeight = Math.max(maxHeight,
                        lineCount * Math.max(5, cellFontSize * 1.15) + 4);
            }
        }
        return maxHeight;
    }

    private static byte[] createPdfPage(Sheet sheet, StyleCatalog styles, List<PdfRow> rows,
                                        double[] widths, int lastColumn, double fontSize,
                                        double lineHeight, double pageWidth, double pageHeight,
                                        double margin) throws Exception {
        StringBuilder content = new StringBuilder();
        double y = pageHeight - margin;
        for (PdfRow pdfRow : rows) {
            Row row = pdfRow.row;
            double x = margin;
            double bottom = y - pdfRow.height;
            for (int column = 1; column <= lastColumn; column++) {
                if (isMergedChild(sheet, row.index, column)) {
                    continue;
                }
                Cell cell = row.cells.get(column);
                Merge merge = sheet.merges.get(key(row.index, column));
                double cellWidth = mergedWidth(widths, column, merge);
                CellStyle style = styles.styleAt(cell == null ? 0 : cell.style);
                String fillColor = pdfFillColor(styles, style);
                if (fillColor != null) {
                    content.append(fillColor).append(" rg ")
                            .append(pdfNumber(x)).append(' ')
                            .append(pdfNumber(bottom)).append(' ')
                            .append(pdfNumber(cellWidth)).append(' ')
                            .append(pdfNumber(pdfRow.height)).append(" re f\n");
                }
                String borderColor = pdfBorderColor(styles, style);
                if (borderColor == null) {
                    borderColor = "0.55 G ";
                } else {
                    borderColor += " RG ";
                }
                content.append(borderColor).append("0.35 w ")
                        .append(pdfNumber(x)).append(' ')
                        .append(pdfNumber(bottom)).append(' ')
                        .append(pdfNumber(cellWidth)).append(' ')
                        .append(pdfNumber(pdfRow.height)).append(" re S\n");
                if (cell != null && cell.value != null && !cell.value.isEmpty()) {
                    String value = displayValue(cell);
                    double textSize = pdfFontSize(styles, style, fontSize);
                    if (pdfRow.header) {
                        textSize *= 0.9;
                    } else {
                        textSize = Math.min(textSize, fontSize);
                    }
                    int charLimit = Math.max(1, (int) ((cellWidth - 6)
                            / Math.max(1, textSize * 0.48)));
                    List<String> lines = wrapText(value, charLimit);
                    double textY = y - 3 - textSize;
                    String textColor = pdfFontColor(styles, style);
                    boolean bold = pdfBold(styles, style);
                    int longestLine = 0;
                    for (String line : lines) {
                        longestLine = Math.max(longestLine, line.length());
                    }
                    if (longestLine > charLimit) {
                        textSize *= Math.max(0.4, (double) charLimit / longestLine);
                    }
                    String horizontal = style != null && style.alignment != null
                            ? style.alignment.horizontal : "";
                    textY = y - 3 - textSize;
                    for (String line : lines) {
                        double textX = x + 3;
                        double textWidth = line.length() * textSize * 0.48;
                        if ("center".equals(horizontal) || "centerContinuous".equals(horizontal)) {
                            textX = x + Math.max(3, (cellWidth - textWidth) / 2);
                        } else if ("right".equals(horizontal)) {
                            textX = x + Math.max(3, cellWidth - textWidth - 3);
                        }
                        content.append(textColor).append(bold ? "BT /F2 " : "BT /F1 ")
                                .append(pdfNumber(textSize)).append(" Tf ")
                                .append(pdfNumber(textX)).append(' ')
                                .append(pdfNumber(textY)).append(" Td ")
                                .append(pdfHex(line)).append(" Tj ET\n");
                        textY -= lineHeight;
                    }
                }
                x += cellWidth;
            }
            y = bottom;
        }
        return content.toString().getBytes(StandardCharsets.ISO_8859_1);
    }

    private static String displayValue(Cell cell) {
        if (!"DateTime".equals(cell.dataType) || cell.value == null) {
            return cell.value;
        }
        try {
            LocalDateTime dateTime = LocalDateTime.parse(cell.value);
            String date = dateTime.format(DateTimeFormatter.ofPattern("dd-MM-yyyy"));
            if (dateTime.toLocalTime().equals(java.time.LocalTime.MIDNIGHT)) {
                return date;
            }
            String time = dateTime.format(DateTimeFormatter.ofPattern(
                    dateTime.getSecond() == 0 ? "HH:mm" : "HH:mm:ss"));
            return date + " " + time;
        } catch (java.time.format.DateTimeParseException e) {
            return cell.value;
        }
    }

    private static double mergedWidth(double[] widths, int startColumn, Merge merge) {
        int endColumn = merge == null ? startColumn
                : Math.min(widths.length - 1, startColumn + merge.across);
        double total = 0;
        for (int column = startColumn; column <= endColumn; column++) {
            total += widths[column];
        }
        return total;
    }

    private static String pdfFillColor(StyleCatalog catalog, CellStyle style) {
        Element fill = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "fills"), "fill", style.fillId);
        Element pattern = firstChild(fill, "patternFill");
        return pattern != null && "solid".equals(pattern.getAttribute("patternType"))
                ? pdfRgb(colorHex(firstChild(pattern, "fgColor"))) : null;
    }

    private static String pdfFontColor(StyleCatalog catalog, CellStyle style) {
        Element font = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "fonts"), "font", style.fontId);
        String color = pdfRgb(colorHex(firstChild(font, "color")));
        return (color == null ? "0 0 0" : color) + " rg ";
    }

    private static double pdfFontSize(StyleCatalog catalog, CellStyle style, double fallback) {
        Element font = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "fonts"), "font", style.fontId);
        Element size = firstChild(font, "sz");
        if (size == null) {
            return fallback;
        }
        try {
            return Math.max(3, Double.parseDouble(size.getAttribute("val"))
                    * fallback / 8.0);
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    private static boolean pdfBold(StyleCatalog catalog, CellStyle style) {
        Element font = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "fonts"), "font", style.fontId);
        return firstChild(font, "b") != null;
    }

    private static String pdfBorderColor(StyleCatalog catalog, CellStyle style) {
        Element border = style == null || catalog.root == null ? null
                : indexedChild(firstChild(catalog.root, "borders"), "border", style.borderId);
        for (String side : List.of("left", "right", "top", "bottom")) {
            Element edge = firstChild(border, side);
            if (edge != null && !edge.getAttribute("style").isEmpty()) {
                String color = pdfRgb(colorHex(firstChild(edge, "color")));
                if (color != null) {
                    return color;
                }
            }
        }
        return null;
    }

    private static String pdfRgb(String color) {
        if (color == null || color.length() != 7 || color.charAt(0) != '#') {
            return null;
        }
        int red = Integer.parseInt(color.substring(1, 3), 16);
        int green = Integer.parseInt(color.substring(3, 5), 16);
        int blue = Integer.parseInt(color.substring(5, 7), 16);
        return pdfNumber(red / 255.0) + " " + pdfNumber(green / 255.0)
                + " " + pdfNumber(blue / 255.0);
    }

    private static PdfRow findPdfHeader(List<PdfRow> rows) {
        for (PdfRow row : rows) {
            if (row.header) {
                return row;
            }
        }
        return null;
    }

    private static List<String> wrapText(String value, int maxCharacters) {
        List<String> lines = new ArrayList<>();
        String remaining = value;
        while (remaining.length() > maxCharacters) {
            int split = remaining.lastIndexOf(' ', maxCharacters);
            if (split <= 0) {
                lines.add(remaining);
                remaining = "";
                break;
            }
            lines.add(remaining.substring(0, split));
            remaining = remaining.substring(split).trim();
        }
        if (!remaining.isEmpty() || lines.isEmpty()) {
            lines.add(remaining);
        }
        return lines;
    }

    private static String pdfHex(String value) {
        byte[] bytes = value.getBytes(Charset.forName("windows-1252"));
        StringBuilder hex = new StringBuilder(bytes.length * 2 + 2);
        hex.append('<');
        for (byte b : bytes) {
            hex.append(String.format("%02X", b & 0xff));
        }
        hex.append('>');
        return hex.toString();
    }

    private static String pdfNumber(double value) {
        return BigDecimal.valueOf(value).setScale(2, java.math.RoundingMode.HALF_UP)
                .stripTrailingZeros().toPlainString();
    }

    private static void writePdfDocument(List<byte[]> pageStreams, double width, double height,
                                         OutputStream output) throws Exception {
        List<byte[]> objects = new ArrayList<>();
        objects.add(null);
        objects.add(bytes("<< /Type /Catalog /Pages 2 0 R >>"));
        StringBuilder kids = new StringBuilder();
        for (int i = 0; i < pageStreams.size(); i++) {
            kids.append(5 + i * 2).append(" 0 R ");
        }
        objects.add(bytes("<< /Type /Pages /Kids [" + kids + "] /Count "
                + pageStreams.size() + " >>"));
        objects.add(bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
                + "/Encoding /WinAnsiEncoding >>"));
        objects.add(bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold "
                + "/Encoding /WinAnsiEncoding >>"));
        for (byte[] pageStream : pageStreams) {
            int pageObject = objects.size();
            int contentObject = pageObject + 1;
            objects.add(bytes("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 "
                    + pdfNumber(width) + " " + pdfNumber(height)
                    + "] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents "
                    + contentObject + " 0 R >>"));
            ByteArrayOutputStream streamObject = new ByteArrayOutputStream();
            streamObject.write(bytes("<< /Length " + pageStream.length + " >>\nstream\n"));
            streamObject.write(pageStream);
            streamObject.write(bytes("\nendstream"));
            objects.add(streamObject.toByteArray());
        }
        ByteArrayOutputStream pdf = new ByteArrayOutputStream();
        pdf.write(bytes("%PDF-1.4\n%\u00e2\u00e3\u00cf\u00d3\n"));
        List<Integer> offsets = new ArrayList<>();
        offsets.add(0);
        for (int i = 1; i < objects.size(); i++) {
            offsets.add(pdf.size());
            pdf.write(bytes(i + " 0 obj\n"));
            pdf.write(objects.get(i));
            pdf.write(bytes("\nendobj\n"));
        }
        int xrefOffset = pdf.size();
        pdf.write(bytes("xref\n0 " + objects.size() + "\n0000000000 65535 f \n"));
        for (int i = 1; i < offsets.size(); i++) {
            pdf.write(bytes(String.format("%010d 00000 n \n", offsets.get(i))));
        }
        pdf.write(bytes("trailer\n<< /Size " + objects.size()
                + " /Root 1 0 R >>\nstartxref\n" + xrefOffset + "\n%%EOF\n"));
        output.write(pdf.toByteArray());
    }

    private static byte[] bytes(String value) {
        return value.getBytes(StandardCharsets.ISO_8859_1);
    }

    private static void writeCell(XMLStreamWriter xml, Sheet sheet, int rowIndex, Cell cell)
            throws Exception {
        xml.writeStartElement("ss", "Cell", SS_NS);
        xml.writeAttribute("ss", SS_NS, "Index", Integer.toString(cell.column));
        if (cell.style >= 0) {
            xml.writeAttribute("ss", SS_NS, "StyleID", "s" + cell.style);
        }
        Merge merge = sheet.merges.get(key(rowIndex, cell.column));
        if (merge != null) {
            if (merge.across > 0) {
                xml.writeAttribute("ss", SS_NS, "MergeAcross", Integer.toString(merge.across));
            }
            if (merge.down > 0) {
                xml.writeAttribute("ss", SS_NS, "MergeDown", Integer.toString(merge.down));
            }
        }
        if (cell.value != null && !cell.value.isEmpty()) {
            xml.writeStartElement("ss", "Data", SS_NS);
            xml.writeAttribute("ss", SS_NS, "Type", cell.dataType);
            xml.writeCharacters(cell.value);
            xml.writeEndElement();
        }
        xml.writeEndElement();
    }

    private static void writeStyles(XMLStreamWriter xml, StyleCatalog catalog) throws Exception {
        xml.writeStartElement("ss", "Style", SS_NS);
        xml.writeAttribute("ss", SS_NS, "ID", "Default");
        xml.writeAttribute("ss", SS_NS, "Name", "Normal");
        xml.writeEmptyElement("ss", "Alignment", SS_NS);
        xml.writeAttribute("ss", SS_NS, "Vertical", "Bottom");
        xml.writeEndElement();

        for (CellStyle style : catalog.styles) {
            xml.writeStartElement("ss", "Style", SS_NS);
            xml.writeAttribute("ss", SS_NS, "ID", style.id);
            writeFont(xml, catalog.root, style.fontId);
            writeFill(xml, catalog.root, style.fillId);
            writeBorder(xml, catalog.root, style.borderId);
            if (style.alignment != null) {
                writeAlignment(xml, style.alignment);
            }
            if (style.numberFormat != null && !style.numberFormat.isEmpty()) {
                xml.writeEmptyElement("ss", "NumberFormat", SS_NS);
                xml.writeAttribute("ss", SS_NS, "Format", style.numberFormat);
            }
            xml.writeEndElement();
        }
    }

    private static void writeFont(XMLStreamWriter xml, Element root, int index) throws Exception {
        Element fonts = firstChild(root, "fonts");
        Element font = indexedChild(fonts, "font", index);
        if (font == null) {
            return;
        }
        xml.writeStartElement("ss", "Font", SS_NS);
        Element name = firstChild(font, "name");
        Element size = firstChild(font, "sz");
        Element color = firstChild(font, "color");
        if (name != null) {
            xml.writeAttribute("ss", SS_NS, "FontName", name.getAttribute("val"));
        }
        if (size != null) {
            xml.writeAttribute("ss", SS_NS, "Size", size.getAttribute("val"));
        }
        String rgb = colorHex(color);
        if (rgb != null) {
            xml.writeAttribute("ss", SS_NS, "Color", rgb);
        }
        if (firstChild(font, "b") != null) {
            xml.writeAttribute("ss", SS_NS, "Bold", "1");
        }
        if (firstChild(font, "i") != null) {
            xml.writeAttribute("ss", SS_NS, "Italic", "1");
        }
        if (firstChild(font, "strike") != null) {
            xml.writeAttribute("ss", SS_NS, "StrikeThrough", "1");
        }
        Element underline = firstChild(font, "u");
        if (underline != null) {
            xml.writeAttribute("ss", SS_NS, "Underline",
                    "double".equals(underline.getAttribute("val")) ? "Double" : "Single");
        }
        xml.writeEndElement();
    }

    private static void writeFill(XMLStreamWriter xml, Element root, int index) throws Exception {
        Element fills = firstChild(root, "fills");
        Element fill = indexedChild(fills, "fill", index);
        Element pattern = firstChild(fill, "patternFill");
        if (pattern == null || !"solid".equals(pattern.getAttribute("patternType"))) {
            return;
        }
        String color = colorHex(firstChild(pattern, "fgColor"));
        if (color == null) {
            return;
        }
        xml.writeEmptyElement("ss", "Interior", SS_NS);
        xml.writeAttribute("ss", SS_NS, "Color", color);
        xml.writeAttribute("ss", SS_NS, "Pattern", "Solid");
    }

    private static void writeBorder(XMLStreamWriter xml, Element root, int index) throws Exception {
        Element borders = firstChild(root, "borders");
        Element border = indexedChild(borders, "border", index);
        if (border == null) {
            return;
        }
        List<Element> sides = new ArrayList<>();
        for (String side : List.of("Left", "Right", "Top", "Bottom")) {
            Element element = firstChild(border, side.toLowerCase());
            if (element != null && !element.getAttribute("style").isEmpty()) {
                sides.add(element);
            }
        }
        if (sides.isEmpty()) {
            return;
        }
        xml.writeStartElement("ss", "Borders", SS_NS);
        for (Element side : sides) {
            xml.writeEmptyElement("ss", "Border", SS_NS);
            xml.writeAttribute("ss", SS_NS, "Position", switch (side.getLocalName()) {
                case "left" -> "Left";
                case "right" -> "Right";
                case "top" -> "Top";
                default -> "Bottom";
            });
            xml.writeAttribute("ss", SS_NS, "LineStyle", borderStyle(side.getAttribute("style")));
            xml.writeAttribute("ss", SS_NS, "Weight",
                    borderWeight(side.getAttribute("style")));
            String color = colorHex(firstChild(side, "color"));
            if (color != null) {
                xml.writeAttribute("ss", SS_NS, "Color", color);
            }
        }
        xml.writeEndElement();
    }

    private static String borderStyle(String style) {
        return switch (style) {
            case "dashed", "dotted", "dashDot", "dashDotDot", "slantDashDot" -> "Dash";
            case "double" -> "Double";
            case "hair" -> "Continuous";
            default -> "Continuous";
        };
    }

    private static String borderWeight(String style) {
        return switch (style) {
            case "medium", "mediumDashed", "mediumDashDot", "mediumDashDotDot" -> "2";
            case "thick", "double" -> "3";
            default -> "1";
        };
    }

    private static void writeAlignment(XMLStreamWriter xml, Alignment alignment)
            throws Exception {
        xml.writeEmptyElement("ss", "Alignment", SS_NS);
        String horizontal = switch (alignment.horizontal) {
            case "center" -> "Center";
            case "right" -> "Right";
            case "justify" -> "Justify";
            case "fill" -> "Fill";
            default -> null;
        };
        if (horizontal != null) {
            xml.writeAttribute("ss", SS_NS, "Horizontal", horizontal);
        }
        String vertical = switch (alignment.vertical) {
            case "center" -> "Center";
            case "top" -> "Top";
            case "justify" -> "Justify";
            default -> null;
        };
        if (vertical != null) {
            xml.writeAttribute("ss", SS_NS, "Vertical", vertical);
        }
        if (alignment.wrap) {
            xml.writeAttribute("ss", SS_NS, "WrapText", "1");
        }
        if (alignment.rotation != null && integer(alignment.rotation, 0) != 0) {
            xml.writeAttribute("ss", SS_NS, "Rotate", alignment.rotation);
        }
        if (alignment.indent != null && integer(alignment.indent, 0) > 0) {
            xml.writeAttribute("ss", SS_NS, "Indent", alignment.indent);
        }
    }

    private static String colorHex(Element color) {
        if (color == null) {
            return null;
        }
        String rgb = color.getAttribute("rgb");
        if (rgb.length() == 8) {
            return "#" + rgb.substring(2).toUpperCase();
        }
        if (rgb.length() == 6) {
            return "#" + rgb.toUpperCase();
        }
        return null;
    }

    private static Element indexedChild(Element parent, String name, int index) {
        List<Element> elements = children(parent, name);
        return index >= 0 && index < elements.size() ? elements.get(index) : null;
    }

    private static Document readXml(ZipFile zip, String path) throws Exception {
        ZipEntry entry = zip.getEntry(path);
        if (entry == null) {
            throw new IllegalArgumentException("Falta el componente " + path + " en el libro.");
        }
        DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
        factory.setNamespaceAware(true);
        factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        factory.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
        try (InputStream stream = zip.getInputStream(entry)) {
            return factory.newDocumentBuilder().parse(stream);
        }
    }

    private static List<Element> children(Element parent, String localName) {
        List<Element> result = new ArrayList<>();
        if (parent == null) {
            return result;
        }
        NodeList nodes = parent.getChildNodes();
        for (int i = 0; i < nodes.getLength(); i++) {
            Node node = nodes.item(i);
            if (node instanceof Element && localName.equals(((Element) node).getLocalName())) {
                result.add((Element) node);
            }
        }
        return result;
    }

    private static List<Element> descendants(Element parent, String localName) {
        List<Element> result = new ArrayList<>();
        NodeList nodes = parent.getElementsByTagNameNS("*", localName);
        for (int i = 0; i < nodes.getLength(); i++) {
            result.add((Element) nodes.item(i));
        }
        return result;
    }

    private static Element firstChild(Element parent, String localName) {
        List<Element> elements = children(parent, localName);
        return elements.isEmpty() ? null : elements.get(0);
    }

    private static String textRuns(Element parent) {
        StringBuilder text = new StringBuilder();
        for (Element run : descendants(parent, "t")) {
            text.append(run.getTextContent());
        }
        return text.toString();
    }

    private static CellAddress parseAddress(String address) {
        int column = 0;
        int row = 0;
        int position = 0;
        while (position < address.length()) {
            char value = Character.toUpperCase(address.charAt(position));
            if (value < 'A' || value > 'Z') {
                break;
            }
            column = column * 26 + value - 'A' + 1;
            position++;
        }
        while (position < address.length() && Character.isDigit(address.charAt(position))) {
            row = row * 10 + address.charAt(position) - '0';
            position++;
        }
        return new CellAddress(row, column);
    }

    private static long key(int row, int column) {
        return ((long) row << 32) | (column & 0xffffffffL);
    }

    private static int integer(String value, int fallback) {
        try {
            return Integer.parseInt(value);
        } catch (RuntimeException e) {
            return fallback;
        }
    }

    private static String decimalAttribute(Element element, String name) {
        String value = element.getAttribute(name);
        return value.isEmpty() ? null : value;
    }

    private static String spreadsheetColumnWidth(String width) {
        if (width == null) {
            return null;
        }
        try {
            return new BigDecimal(width).multiply(new BigDecimal("5.25"))
                    .add(new BigDecimal("3.75")).stripTrailingZeros().toPlainString();
        } catch (NumberFormatException e) {
            return width;
        }
    }

    private static boolean truthy(String value) {
        return "1".equals(value) || "true".equalsIgnoreCase(value);
    }

    private static final class Workbook {
        private final List<Sheet> sheets;
        private final StyleCatalog styles;
        private final int cellCount;
        private final int formulaCount;

        private Workbook(List<Sheet> sheets, StyleCatalog styles,
                         int cellCount, int formulaCount) {
            this.sheets = sheets;
            this.styles = styles;
            this.cellCount = cellCount;
            this.formulaCount = formulaCount;
        }
    }

    private static final class Sheet {
        private final String name;
        private final TreeMap<Integer, Row> rows;
        private final List<Column> columns;
        private final Map<Long, Merge> merges;
        private final int cellCount;
        private final int formulaCount;

        private Sheet(String name, TreeMap<Integer, Row> rows,
                      List<Column> columns, Map<Long, Merge> merges,
                      int cellCount, int formulaCount) {
            this.name = name;
            this.rows = rows;
            this.columns = columns;
            this.merges = merges;
            this.cellCount = cellCount;
            this.formulaCount = formulaCount;
        }
    }

    private static final class StyleCatalog {
        private final List<CellStyle> styles;
        private final Element root;

        private StyleCatalog(List<CellStyle> styles) {
            this(styles, null);
        }

        private StyleCatalog(List<CellStyle> styles, Element root) {
            this.styles = styles;
            this.root = root;
        }

        private int normalizeStyle(int index) {
            return index >= 0 && index < styles.size() ? index : 0;
        }

        private CellStyle styleAt(int index) {
            return index >= 0 && index < styles.size() ? styles.get(index) : null;
        }

        private boolean isDateStyle(int index) {
            return index >= 0 && index < styles.size() && styles.get(index).dateFormat;
        }
    }

    private static final class CellStyle {
        private final String id;
        private final int fontId;
        private final int fillId;
        private final int borderId;
        private final String numberFormat;
        private final boolean dateFormat;
        private final Alignment alignment;

        private CellStyle(String id, int fontId, int fillId, int borderId,
                          String numberFormat, boolean dateFormat, Alignment alignment) {
            this.id = id;
            this.fontId = fontId;
            this.fillId = fillId;
            this.borderId = borderId;
            this.numberFormat = numberFormat;
            this.dateFormat = dateFormat;
            this.alignment = alignment;
        }
    }

    private static final class Alignment {
        private final String horizontal;
        private final String vertical;
        private final boolean wrap;
        private final String rotation;
        private final String indent;

        private Alignment(Element element) {
            horizontal = element.getAttribute("horizontal");
            vertical = element.getAttribute("vertical");
            wrap = truthy(element.getAttribute("wrapText"));
            rotation = decimalAttribute(element, "textRotation");
            indent = decimalAttribute(element, "indent");
        }
    }

    private static final class Row {
        private final int index;
        private final String height;
        private final boolean hidden;
        private final TreeMap<Integer, Cell> cells = new TreeMap<>();

        private Row(int index, String height, boolean hidden) {
            this.index = index;
            this.height = height;
            this.hidden = hidden;
        }
    }

    private static final class PdfRow {
        private final Row row;
        private final double height;
        private final boolean header;

        private PdfRow(Row row, double height, boolean header) {
            this.row = row;
            this.height = height;
            this.header = header;
        }
    }

    private static final class Cell {
        private final int column;
        private final int style;
        private final String dataType;
        private final String value;
        private final boolean formula;

        private Cell(int column, int style, String dataType, String value, boolean formula) {
            this.column = column;
            this.style = style;
            this.dataType = dataType;
            this.value = value;
            this.formula = formula;
        }
    }

    private static final class Column {
        private final int min;
        private final int max;
        private final String width;
        private final boolean hidden;

        private Column(int min, int max, String width, boolean hidden) {
            this.min = min;
            this.max = max;
            this.width = width;
            this.hidden = hidden;
        }
    }

    private static final class Merge {
        private final int across;
        private final int down;

        private Merge(int across, int down) {
            this.across = across;
            this.down = down;
        }
    }

    private static final class CellAddress {
        private final int row;
        private final int column;

        private CellAddress(int row, int column) {
            this.row = row;
            this.column = column;
        }
    }
}
