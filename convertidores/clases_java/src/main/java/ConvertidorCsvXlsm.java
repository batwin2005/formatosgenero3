import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.time.format.ResolverStyle;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

public final class ConvertidorCsvXlsm {
    private static final String MAIN_NS =
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String REL_NS =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private ConvertidorCsvXlsm() {
    }

    public static void main(String[] args) {
        boolean validar = true;
        List<String> argumentos = new ArrayList<>();
        for (String arg : args) {
            if ("--sin-validaciones".equals(arg)) {
                validar = false;
            } else {
                argumentos.add(arg);
            }
        }
        String[] a = argumentos.toArray(new String[0]);
        if (a.length < 2 || a.length > 3) {
            System.err.println("Uso: java -jar convertidor-csv-xlsm.jar "
                    + "[--sin-validaciones] <plantilla.xlsm|xlsx> <datos.csv> "
                    + "[salida.xlsm|xlsx]");
            System.exit(2);
        }
        try {
            Path template = Paths.get(a[0]).toAbsolutePath().normalize();
            Path csv = Paths.get(a[1]).toAbsolutePath().normalize();
            Path output = a.length == 3
                    ? Paths.get(a[2]).toAbsolutePath().normalize()
                    : defaultOutput(template);
            convert(template, csv, output, validar);
        } catch (Exception e) {
            System.err.println("Error: " + e.getMessage());
            System.exit(1);
        }
    }

    private static Path defaultOutput(Path template) {
        String name = template.getFileName().toString();
        int dot = name.lastIndexOf('.');
        String base = dot < 0 ? name : name.substring(0, dot);
        return template.resolveSibling(base + "-importado." + extension(template));
    }

    static void convert(Path template, Path csv, Path output) throws Exception {
        convert(template, csv, output, true);
    }

    static void convert(Path template, Path csv, Path output, boolean validar)
            throws Exception {
        if (!Files.isRegularFile(template)) {
            throw new IllegalArgumentException("No se encuentra la plantilla: " + template);
        }
        if (!Files.isRegularFile(csv)) {
            throw new IllegalArgumentException("No se encuentra el CSV: " + csv);
        }
        String templateExtension = extension(template);
        if (!templateExtension.equals("xlsm") && !templateExtension.equals("xlsx")) {
            throw new IllegalArgumentException("La plantilla debe ser un archivo .xlsm o .xlsx.");
        }
        if (!extension(csv).equals("csv")) {
            throw new IllegalArgumentException("El archivo de datos debe ser .csv.");
        }
        Path rejectedReport = rejectedReportPath(output);
        if (template.equals(output) || csv.equals(output)) {
            throw new IllegalArgumentException(
                    "La salida debe ser distinta de la plantilla y del CSV.");
        }
        if (rejectedReport.equals(template) || rejectedReport.equals(csv)
                || rejectedReport.equals(output)) {
            throw new IllegalArgumentException(
                    "La ruta del reporte de rechazos coincide con otro archivo de entrada o salida.");
        }

        List<List<String>> records = readCsv(csv);
        if (records.isEmpty()) {
            throw new IllegalArgumentException("El CSV está vacío.");
        }
        List<String> csvHeaders = null;
        String worksheetPath;
        byte[] modifiedSheet;
        byte[] modifiedStyles = null;
        int importedRows;
        List<RejectedValue> rejectedValues;
        try (ZipFile zip = new ZipFile(template.toFile())) {
            List<String> sharedStrings = readSharedStrings(zip);
            Document workbook = readXml(zip, "xl/workbook.xml");
            Document relationships = readXml(zip, "xl/_rels/workbook.xml.rels");
            Map<String, String> targets = relationshipTargets(relationships);
            SheetMatch match = findMatchingSheet(zip, workbook, targets, sharedStrings, records);
            if (match == null || match.matchedColumns == 0) {
                throw new IllegalArgumentException(
                        "No se encontró en la plantilla una fila de encabezados compatible "
                                + "con el CSV.");
            }
            csvHeaders = records.get(match.csvHeaderRow);
            validateCsvHeaders(csvHeaders, match.columnMap);
            List<InputRecord> data = dataRows(records, match.csvHeaderRow,
                    csvHeaders.size());
            ampliarRangosValidacion(match.document,
                    integer(match.headerRow.getAttribute("r"), -1), data.size());
            List<DataValidation> validations = readValidations(match.document);
            Map<String, List<String>> namedLists =
                    readNamedLists(zip, workbook, targets, sharedStrings);
            ValidationResult validationResult = validateRecords(data, csvHeaders,
                    match.columnMap, validations, namedLists, match.headerRow, validar);
            if (validationResult.accepted.size() > 100000) {
                System.out.println("Aviso: " + validationResult.accepted.size()
                        + " filas importadas; el archivo puede ser grande.");
            }
            Map<String, String> metadatos = new HashMap<>();
            for (int i = 0; i < match.csvHeaderRow; i++) {
                List<String> fila = records.get(i);
                for (int j = 0; j + 1 < fila.size(); j++) {
                    String clave = normalizeHeader(fila.get(j));
                    if (CLAVES_METADATO.contains(clave)) {
                        metadatos.put(clave, fila.get(j + 1).trim());
                    }
                }
            }
            worksheetPath = match.path;
            String estiloDatos = estiloDatosUniforme(zip, match.document,
                    integer(match.headerRow.getAttribute("r"), -1));
            EstiloBordes conBordes = crearEstiloConBordes(zip, estiloDatos);
            if (conBordes != null) {
                estiloDatos = conBordes.indice;
                modifiedStyles = conBordes.xml;
            }
            modifiedSheet = updateSheet(match.document, match.headerRow,
                    match.columnMap, validationResult.accepted, sharedStrings,
                    validations, estiloDatos, metadatos);
            importedRows = validationResult.accepted.size();
            rejectedValues = validationResult.rejected;
            if (zip.getEntry(worksheetPath) == null) {
                throw new IllegalArgumentException(
                        "No se encontró la hoja de plantilla: " + worksheetPath);
            }
        }

        Path parent = output.getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }
        Path temp = Files.createTempFile(parent, "csv-xlsm-", ".tmp");
        boolean completed = false;
        try {
            try (ZipFile zip = new ZipFile(template.toFile());
                 ZipOutputStream out = new ZipOutputStream(Files.newOutputStream(temp))) {
                for (ZipEntry entry : Collections.list(zip.entries())) {
                    ZipEntry copy = new ZipEntry(entry.getName());
                    if (entry.getTime() >= 0) {
                        copy.setTime(entry.getTime());
                    }
                    if (entry.getComment() != null) {
                        copy.setComment(entry.getComment());
                    }
                    out.putNextEntry(copy);
                    if (entry.getName().equals(worksheetPath)) {
                        out.write(modifiedSheet);
                    } else if (entry.getName().equals("xl/styles.xml")
                            && modifiedStyles != null) {
                        out.write(modifiedStyles);
                    } else {
                        try (InputStream in = zip.getInputStream(entry)) {
                            byte[] buffer = new byte[8192];
                            int leidos;
                            while ((leidos = in.read(buffer)) != -1) {
                                out.write(buffer, 0, leidos);
                            }
                        }
                    }
                    out.closeEntry();
                }
            }
            try {
                Files.move(temp, output, StandardCopyOption.REPLACE_EXISTING,
                        StandardCopyOption.ATOMIC_MOVE);
            } catch (AtomicMoveNotSupportedException e) {
                Files.move(temp, output, StandardCopyOption.REPLACE_EXISTING);
            }
            completed = true;
        } finally {
            if (!completed) {
                Files.deleteIfExists(temp);
            }
        }
        writeRejectedReport(rejectedReport, rejectedValues);
        System.out.println("Convertido: " + output);
        System.out.println("Hoja: " + worksheetPath + "; registros importados: " + importedRows
                + "; columnas relacionadas: " + csvHeaders.size());
        if (!validar) {
            System.out.println("Validaciones: desactivadas (--sin-validaciones).");
        } else if (rejectedValues.isEmpty()) {
            System.out.println("Validaciones: ningún dato rechazado.");
        } else {
            System.out.println("Validaciones: " + rejectedValues.size()
                    + " dato(s) rechazado(s); reporte: " + rejectedReport);
        }
    }

    private static Path rejectedReportPath(Path output) {
        String name = output.getFileName().toString();
        int dot = name.lastIndexOf('.');
        String base = dot < 0 ? name : name.substring(0, dot);
        return output.resolveSibling(base + "-rechazados.csv");
    }

    private static String extension(Path path) {
        String name = path.getFileName().toString();
        int dot = name.lastIndexOf('.');
        return dot < 0 ? "" : name.substring(dot + 1).toLowerCase();
    }

    private static List<List<String>> readCsv(Path path) throws Exception {
        String text = new String(Files.readAllBytes(path), StandardCharsets.UTF_8);
        if (!text.isEmpty() && text.charAt(0) == '\uFEFF') {
            text = text.substring(1);
        }
        return parseCsv(text, detectDelimiter(text));
    }

    private static char detectDelimiter(String text) {
        boolean quoted = false;
        int semicolons = 0;
        int commas = 0;
        int tabs = 0;
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch == '"') {
                if (quoted && i + 1 < text.length() && text.charAt(i + 1) == '"') {
                    i++;
                } else {
                    quoted = !quoted;
                }
            } else if (!quoted) {
                if (ch == ';') {
                    semicolons++;
                } else if (ch == ',') {
                    commas++;
                } else if (ch == '\t') {
                    tabs++;
                } else if (ch == '\r' || ch == '\n') {
                    break;
                }
            }
        }
        if (tabs > semicolons && tabs > commas) {
            return '\t';
        }
        return commas > semicolons ? ',' : ';';
    }

    private static List<List<String>> parseCsv(String text, char delimiter) {
        List<List<String>> rows = new ArrayList<>();
        List<String> row = new ArrayList<>();
        StringBuilder field = new StringBuilder();
        boolean quoted = false;
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (quoted) {
                if (ch == '"') {
                    if (i + 1 < text.length() && text.charAt(i + 1) == '"') {
                        field.append('"');
                        i++;
                    } else {
                        quoted = false;
                    }
                } else {
                    field.append(ch);
                }
            } else if (ch == '"' && field.length() == 0) {
                quoted = true;
            } else if (ch == delimiter) {
                row.add(field.toString());
                field.setLength(0);
            } else if (ch == '\r' || ch == '\n') {
                row.add(field.toString());
                field.setLength(0);
                if (!isBlankRecord(row)) {
                    rows.add(row);
                }
                row = new ArrayList<>();
                if (ch == '\r' && i + 1 < text.length() && text.charAt(i + 1) == '\n') {
                    i++;
                }
            } else {
                field.append(ch);
            }
        }
        if (quoted) {
            throw new IllegalArgumentException("El CSV contiene un campo entre comillas sin cerrar.");
        }
        if (field.length() > 0 || !row.isEmpty()) {
            row.add(field.toString());
            if (!isBlankRecord(row)) {
                rows.add(row);
            }
        }
        return rows;
    }

    private static boolean isBlankRecord(List<String> row) {
        for (String value : row) {
            if (!value.trim().isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private static SheetMatch findMatchingSheet(ZipFile zip, Document workbook,
                                                Map<String, String> targets,
                                                List<String> sharedStrings,
                                                List<List<String>> csvRows) throws Exception {
        SheetMatch best = null;
        boolean ambiguous = false;
        Element sheets = firstChild(workbook.getDocumentElement(), "sheets");
        for (Element sheet : children(sheets, "sheet")) {
            String state = sheet.getAttribute("state");
            if (!state.isEmpty() && !"visible".equals(state)) {
                continue;
            }
            String relationshipId = sheet.getAttributeNS(REL_NS, "id");
            String target = targets.get(relationshipId);
            if (target == null) {
                throw new IllegalArgumentException(
                        "No se encontró la relación de la hoja " + sheet.getAttribute("name"));
            }
            String path = resolvePackagePath(target);
            Document document = readXml(zip, path);
            for (int csvRow = 0; csvRow < csvRows.size(); csvRow++) {
                List<String> headers = csvRows.get(csvRow);
                if (isBlankRecord(headers)) {
                    continue;
                }
                Map<String, Integer> csvHeaderMap = normalizedHeaderMap(headers);
                if (csvHeaderMap == null) {
                    continue;
                }
                Element headerRow = bestHeaderRow(document, sharedStrings, csvHeaderMap);
                if (headerRow == null) {
                    continue;
                }
                Map<Integer, Integer> columnMap = mapColumns(headerRow, sharedStrings,
                        csvHeaderMap);
                int matches = columnMap.size();
                if (matches > 0 && (best == null || matches > best.matchedColumns)) {
                    best = new SheetMatch(sheet.getAttribute("name"), path, document,
                            headerRow, csvRow, columnMap, matches);
                    ambiguous = false;
                } else if (matches > 0 && matches == best.matchedColumns
                        && !path.equals(best.path)) {
                    ambiguous = true;
                }
            }
        }
        if (ambiguous) {
            throw new IllegalArgumentException(
                    "Más de una hoja visible coincide con los encabezados del CSV.");
        }
        return best;
    }

    private static Element bestHeaderRow(Document document, List<String> sharedStrings,
                                         Map<String, Integer> csvHeaders) {
        Element sheetData = firstChild(document.getDocumentElement(), "sheetData");
        Element best = null;
        int bestCount = 0;
        for (Element row : children(sheetData, "row")) {
            int count = mapColumns(row, sharedStrings, csvHeaders).size();
            if (count > bestCount) {
                best = row;
                bestCount = count;
            }
        }
        return best;
    }

    private static Map<Integer, Integer> mapColumns(Element row,
                                                    List<String> sharedStrings,
                                                    Map<String, Integer> csvHeaders) {
        Map<Integer, Integer> result = new HashMap<>();
        for (Element cell : children(row, "c")) {
            String value = cellText(cell, sharedStrings);
            String normalized = normalizeHeader(value);
            Integer csvIndex = csvHeaders.get(normalized);
            if (csvIndex != null) {
                int column = columnIndex(cell.getAttribute("r"));
                if (column > 0) {
                    result.put(column, csvIndex);
                }
            }
        }
        return result;
    }

    private static Map<String, Integer> normalizedHeaderMap(List<String> headers) {
        Map<String, Integer> result = new HashMap<>();
        for (int i = 0; i < headers.size(); i++) {
            String header = normalizeHeader(headers.get(i));
            if (header.isEmpty()) {
                continue;
            }
            if (result.putIfAbsent(header, i) != null) {
                return null;
            }
        }
        return result;
    }

    private static void validateCsvHeaders(List<String> headers,
                                           Map<Integer, Integer> columnMap) {
        Set<Integer> matched = new HashSet<>(columnMap.values());
        List<String> unknown = new ArrayList<>();
        for (int i = 0; i < headers.size(); i++) {
            if (!normalizeHeader(headers.get(i)).isEmpty() && !matched.contains(i)) {
                unknown.add(headers.get(i));
            }
        }
        if (!unknown.isEmpty()) {
            throw new IllegalArgumentException(
                    "Estos encabezados del CSV no existen en la plantilla: "
                            + String.join(", ", unknown));
        }
    }

    private static List<InputRecord> dataRows(List<List<String>> records, int headerRow,
                                              int headerCount) {
        List<InputRecord> rows = new ArrayList<>();
        for (int i = headerRow + 1; i < records.size(); i++) {
            List<String> record = records.get(i);
            boolean hasData = false;
            for (String value : record) {
                if (!value.trim().isEmpty()) {
                    hasData = true;
                    break;
                }
            }
            if (!hasData) {
                continue;
            }
            if (record.size() > headerCount) {
                for (int j = headerCount; j < record.size(); j++) {
                    if (!record.get(j).isEmpty()) {
                        throw new IllegalArgumentException("La fila " + (i + 1)
                                + " tiene más campos que los encabezados.");
                    }
                }
            }
            rows.add(new InputRecord(i + 1, record));
        }
        return rows;
    }

    private static List<DataValidation> readValidations(Document sheet) {
        List<DataValidation> validations = new ArrayList<>();
        Element container = firstChild(sheet.getDocumentElement(), "dataValidations");
        for (Element element : children(container, "dataValidation")) {
            List<CellRange> ranges = new ArrayList<>();
            for (String reference : element.getAttribute("sqref").trim().split("\\s+")) {
                CellRange range = parseRange(reference);
                if (range != null) {
                    ranges.add(range);
                }
            }
            if (ranges.isEmpty()) {
                continue;
            }
            Element formula1 = firstChild(element, "formula1");
            validations.add(new DataValidation(element.getAttribute("type"),
                    formula1 == null ? "" : formula1.getTextContent(),
                    element.getAttribute("error"),
                    truthy(element.getAttribute("allowBlank")), ranges));
        }
        return validations;
    }

    private static Map<String, List<String>> readNamedLists(
            ZipFile zip, Document workbook, Map<String, String> targets,
            List<String> sharedStrings) throws Exception {
        Map<String, String> sheetPaths = new HashMap<>();
        Element sheets = firstChild(workbook.getDocumentElement(), "sheets");
        for (Element sheet : children(sheets, "sheet")) {
            String target = targets.get(sheet.getAttributeNS(REL_NS, "id"));
            if (target != null) {
                sheetPaths.put(sheet.getAttribute("name"), resolvePackagePath(target));
            }
        }
        Map<String, Document> sheetDocuments = new HashMap<>();
        Map<String, List<String>> result = new HashMap<>();
        Element definitions = firstChild(workbook.getDocumentElement(), "definedNames");
        Pattern referencePattern = Pattern.compile(
                "(?:'((?:[^']|'')+)'|([^!]+))!\\$?([A-Z]{1,3})\\$?(\\d+)"
                        + "(?::\\$?([A-Z]{1,3})\\$?(\\d+))?");
        for (Element definition : children(definitions, "definedName")) {
            Matcher matcher = referencePattern.matcher(definition.getTextContent());
            if (!matcher.matches()) {
                continue;
            }
            String sheetName = matcher.group(1) != null
                    ? matcher.group(1).replace("''", "'") : matcher.group(2);
            String path = sheetPaths.get(sheetName);
            if (path == null) {
                continue;
            }
            Document document = sheetDocuments.get(path);
            if (document == null) {
                document = readXml(zip, path);
                sheetDocuments.put(path, document);
            }
            int firstColumn = columnIndex(matcher.group(3));
            int firstRow = integer(matcher.group(4), 1);
            int lastColumn = matcher.group(5) == null
                    ? firstColumn : columnIndex(matcher.group(5));
            int lastRow = matcher.group(6) == null
                    ? firstRow : integer(matcher.group(6), firstRow);
            List<String> values = new ArrayList<>();
            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    Element cell = findCellAt(document, row, column);
                    if (cell != null) {
                        String value = cellText(cell, sharedStrings).trim();
                        if (!value.isEmpty()) {
                            values.add(value);
                        }
                    }
                }
            }
            result.put(definition.getAttribute("name"), values);
        }
        return result;
    }

    private static Element findCellAt(Document document, int row, int column) {
        Element sheetData = firstChild(document.getDocumentElement(), "sheetData");
        for (Element rowElement : children(sheetData, "row")) {
            if (integer(rowElement.getAttribute("r"), -1) == row) {
                return findCell(rowElement, column);
            }
        }
        return null;
    }

    private static ValidationResult validateRecords(
            List<InputRecord> records, List<String> headers,
            Map<Integer, Integer> columnMap, List<DataValidation> validations,
            Map<String, List<String>> namedLists, Element headerRow,
            boolean validar) {
        List<InputRecord> accepted = new ArrayList<>();
        List<RejectedValue> rejected = new ArrayList<>();
        if (!validar) {
            accepted.addAll(records);
            return new ValidationResult(accepted, rejected);
        }
        int headerIndex = integer(headerRow.getAttribute("r"), -1);
        int maxValidationRow = maximumValidationRow(validations, headerIndex);
        for (InputRecord record : records) {
            List<RejectedValue> rowErrors = new ArrayList<>();
            int targetRow = headerIndex + 1 + accepted.size();
            if (!validations.isEmpty() && targetRow > maxValidationRow) {
                rowErrors.add(new RejectedValue(record.csvRow, "Fila completa", "",
                        "La plantilla solo tiene reglas de validación hasta la fila "
                                + maxValidationRow + "."));
            }
            for (Map.Entry<Integer, Integer> mapping : columnMap.entrySet()) {
                int column = mapping.getKey();
                int csvColumn = mapping.getValue();
                String value = csvColumn < record.values.size()
                        ? record.values.get(csvColumn) : "";
                if (isAddressHeader(headers.get(csvColumn))) {
                    String cause = ValidadorDireccion.validar(value);
                    if (!"OK".equals(cause)) {
                        rowErrors.add(new RejectedValue(record.csvRow,
                                headers.get(csvColumn), value, cause));
                    }
                    continue;
                }
                for (DataValidation validation : validations) {
                    if (validation.applies(column, targetRow)) {
                        String cause = validationFailure(validation, value, column,
                                record.values, columnMap, namedLists);
                        if (cause != null) {
                            String header = csvColumn < headers.size()
                                    ? headers.get(csvColumn) : columnName(column);
                            rowErrors.add(new RejectedValue(record.csvRow, header, value,
                                    cause));
                        }
                    }
                }
            }
            if (rowErrors.isEmpty()) {
                accepted.add(record);
            } else {
                rejected.addAll(rowErrors);
            }
        }
        return new ValidationResult(accepted, rejected);
    }

    private static boolean isAddressHeader(String header) {
        String normalized = normalizeHeader(header)
                .replaceAll("\\s*\\*+$", "")
                .replaceAll("\\s+", "");
        return normalized.equals("direccion")
                || normalized.equals("direccion1")
                || normalized.equals("direccion2");
    }

    private static int maximumValidationRow(List<DataValidation> validations, int headerIndex) {
        int maximum = -1;
        for (DataValidation validation : validations) {
            for (CellRange range : validation.ranges) {
                if (range.firstRow >= headerIndex + 1) {
                    maximum = Math.max(maximum, range.lastRow);
                }
            }
        }
        return maximum < 0 ? Integer.MAX_VALUE : maximum;
    }

    private static String validationFailure(DataValidation validation, String value,
                                             int column, List<String> record,
                                             Map<Integer, Integer> columnMap,
                                             Map<String, List<String>> namedLists) {
        if (value.trim().isEmpty()) {
            return validation.allowBlank ? null : validation.errorMessage("Este dato es obligatorio.");
        }
        if ("list".equals(validation.type)) {
            List<String> allowed = allowedValues(validation.formula1, record,
                    columnMap, namedLists);
            if (allowed == null) {
                return validation.errorMessage(
                        "No fue posible resolver la lista permitida de la plantilla.");
            }
            String normalized = normalizeHeader(value);
            for (String option : allowed) {
                if (normalized.equals(normalizeHeader(option))) {
                    return null;
                }
                int codeSeparator = option.indexOf('=');
                if (codeSeparator > 0 && normalized.equals(
                        normalizeHeader(option.substring(0, codeSeparator)))) {
                    return null;
                }
            }
            return validation.errorMessage("El valor no pertenece a la lista permitida.");
        }
        if (!"custom".equals(validation.type)) {
            return validation.errorMessage(
                    "No se admite automáticamente este tipo de validación: "
                            + validation.type + ".");
        }
        String formula = validation.formula1.replace("$", "").toUpperCase();
        if (formula.contains("SEARCH(\"@\"") || formula.contains("SEARCH(\".\"")) {
            return value.contains("@") && value.contains(".") ? null
                    : validation.errorMessage("Ingrese un correo válido.");
        }
        if (formula.contains("SUMPRODUCT")) {
            Matcher quoted = Pattern.compile("\"([^\"]*)\"").matcher(formula);
            String allowed = "";
            int bestLength = -1;
            while (quoted.find()) {
                String candidate = quoted.group(1);
                if (candidate.length() > bestLength) {
                    bestLength = candidate.length();
                    allowed = candidate;
                }
            }
            int minLength = 0;
            int maxLength = Integer.MAX_VALUE;
            Matcher lower = Pattern.compile("LEN\\([^)]*\\)\\s*>=\\s*(\\d+)").matcher(formula);
            if (lower.find()) {
                minLength = integer(lower.group(1), 0);
            } else {
                Matcher greater = Pattern.compile("LEN\\([^)]*\\)\\s*>\\s*(\\d+)").matcher(formula);
                if (greater.find()) {
                    minLength = integer(greater.group(1), 0) + 1;
                }
            }
            Matcher upper = Pattern.compile("LEN\\([^)]*\\)\\s*<=\\s*(\\d+)").matcher(formula);
            if (upper.find()) {
                maxLength = integer(upper.group(1), Integer.MAX_VALUE);
            }
            boolean lengthOk = value.length() >= minLength && value.length() <= maxLength;
            boolean charsetOk = true;
            for (int i = 0; i < value.length(); i++) {
                if (allowed.indexOf(value.charAt(i)) < 0) {
                    charsetOk = false;
                    break;
                }
            }
            return lengthOk && charsetOk ? null
                    : validation.errorMessage("Ingrese solo caracteres permitidos.");
        }
        if (formula.contains("DATE(1900,1,1)")) {
            LocalDate date = parseDate(value);
            return date != null && !date.isBefore(LocalDate.of(1900, 1, 1)) ? null
                    : validation.errorMessage("Ingrese una fecha válida desde 01-01-1900.");
        }
        if (formula.contains("LEN(")) {
            Matcher minimum = Pattern.compile("LEN\\([^)]*\\)\\s*>=\\s*(\\d+)")
                    .matcher(formula);
            Matcher maximum = Pattern.compile("LEN\\([^)]*\\)\\s*<=\\s*(\\d+)")
                    .matcher(formula);
            int min = minimum.find() ? integer(minimum.group(1), 0) : 0;
            int max = maximum.find() ? integer(maximum.group(1), Integer.MAX_VALUE)
                    : Integer.MAX_VALUE;
            return value.length() >= min && value.length() <= max ? null
                    : validation.errorMessage("La longitud debe estar entre " + min
                            + " y " + max + " caracteres.");
        }
        return validation.errorMessage(
                "La regla de validación de la plantilla no es compatible con el importador.");
    }

    private static List<String> allowedValues(String formula, List<String> record,
                                              Map<Integer, Integer> columnMap,
                                              Map<String, List<String>> namedLists) {
        String value = formula.trim();
        Matcher dependent = Pattern.compile(
                "INDIRECT\\(\"([^\"]+)\"\\s*&\\s*IF\\(\\$?([A-Z]{1,3})\\d+",
                Pattern.CASE_INSENSITIVE).matcher(value);
        if (dependent.find()) {
            int dependencyColumn = columnIndex(dependent.group(2));
            Integer csvColumn = columnMap.get(dependencyColumn);
            String dependency = csvColumn == null || csvColumn >= record.size()
                    ? "" : record.get(csvColumn).trim();
            String name = dependent.group(1) + (dependency.isEmpty() ? "VACIO" : dependency);
            return namedLists.get(name);
        }
        if (value.startsWith("\"") && value.endsWith("\"") && value.length() >= 2) {
            String contents = value.substring(1, value.length() - 1);
            return Arrays.asList(contents.split(",", -1));
        }
        String named = value.startsWith("=") ? value.substring(1) : value;
        List<String> options = namedLists.get(named);
        if (options != null) {
            return options;
        }
        return null;
    }

    private static LocalDate parseDate(String value) {
        String trimmed = value.trim();
        for (DateTimeFormatter formatter : Arrays.asList(
                DateTimeFormatter.ofPattern("d-M-uuuu").withResolverStyle(ResolverStyle.STRICT),
                DateTimeFormatter.ofPattern("d/M/uuuu").withResolverStyle(ResolverStyle.STRICT),
                DateTimeFormatter.ISO_LOCAL_DATE)) {
            try {
                return LocalDate.parse(trimmed, formatter);
            } catch (DateTimeParseException ignored) {
                // Try the next supported input format.
            }
        }
        int timeSeparator = trimmed.indexOf('T');
        if (timeSeparator > 0) {
            try {
                return LocalDate.parse(trimmed.substring(0, timeSeparator),
                        DateTimeFormatter.ISO_LOCAL_DATE);
            } catch (DateTimeParseException ignored) {
                return null;
            }
        }
        try {
            double serial = Double.parseDouble(trimmed);
            if (serial < 1) {
                return null;
            }
            long days = (long) serial;
            return LocalDate.of(1899, 12, 30).plusDays(days);
        } catch (RuntimeException e) {
            return null;
        }
    }

    private static void writeRejectedReport(Path path, List<RejectedValue> rejected)
            throws Exception {
        try (java.io.BufferedWriter writer = Files.newBufferedWriter(path,
                StandardCharsets.UTF_8)) {
            writer.write('\uFEFF');
            writeCsvRecord(writer, Arrays.asList("Fila CSV", "Encabezado",
                    "Valor rechazado", "Causa"));
            for (RejectedValue value : rejected) {
                writeCsvRecord(writer, Arrays.asList(Integer.toString(value.csvRow),
                        value.header, value.value, value.cause));
            }
        }
    }

    private static void writeCsvRecord(java.io.Writer writer, List<String> values)
            throws Exception {
        for (int i = 0; i < values.size(); i++) {
            if (i > 0) {
                writer.write(';');
            }
            String value = values.get(i);
            boolean quote = value.indexOf(';') >= 0 || value.indexOf('"') >= 0
                    || value.indexOf('\r') >= 0 || value.indexOf('\n') >= 0;
            if (quote) {
                writer.write('"');
            }
            writer.write(value.replace("\"", "\"\""));
            if (quote) {
                writer.write('"');
            }
        }
        writer.write("\r\n");
    }

    private static final List<String> CLAVES_METADATO = Arrays.asList(
            "ciudad", "fecha", "entidad solicitante", "nombre funcionario",
            "cargo", "dependencia");

    private static final class EstiloBordes {
        private final String indice;
        private final byte[] xml;

        private EstiloBordes(String indice, byte[] xml) {
            this.indice = indice;
            this.xml = xml;
        }
    }

    private static EstiloBordes crearEstiloConBordes(ZipFile zip,
                                                    String estiloBase) {
        try {
            Document doc = readXml(zip, "xl/styles.xml");
            Element borders = firstChild(doc.getDocumentElement(), "borders");
            Element xfs = firstChild(doc.getDocumentElement(), "cellXfs");
            if (borders == null || xfs == null) {
                return null;
            }
            Element borde = doc.createElementNS(MAIN_NS, "border");
            for (String lado : Arrays.asList("left", "right", "top", "bottom")) {
                Element ladoElemento = doc.createElementNS(MAIN_NS, lado);
                ladoElemento.setAttribute("style", "thin");
                Element color = doc.createElementNS(MAIN_NS, "color");
                color.setAttribute("indexed", "64");
                ladoElemento.appendChild(color);
                borde.appendChild(ladoElemento);
            }
            borders.appendChild(borde);
            int indiceBorde = children(borders, "border").size() - 1;
            borders.setAttribute("count", Integer.toString(children(borders, "border").size()));

            List<Element> estilos = children(xfs, "xf");
            int base = integer(estiloBase, -1);
            Element nuevo = base >= 0 && base < estilos.size()
                    ? (Element) estilos.get(base).cloneNode(true)
                    : doc.createElementNS(MAIN_NS, "xf");
            nuevo.setAttribute("borderId", Integer.toString(indiceBorde));
            nuevo.setAttribute("applyBorder", "1");
            xfs.appendChild(nuevo);
            int indiceNuevo = children(xfs, "xf").size() - 1;
            xfs.setAttribute("count", Integer.toString(children(xfs, "xf").size()));
            return new EstiloBordes(Integer.toString(indiceNuevo), serialize(doc));
        } catch (Exception e) {
            return null;
        }
    }

    private static byte[] updateSheet(Document document, Element headerRow,
                                      Map<Integer, Integer> columnMap,
                                      List<InputRecord> records,
                                      List<String> sharedStrings,
                                      List<DataValidation> validations,
                                      String estiloUniforme,
                                      Map<String, String> metadatos) throws Exception {
        Element root = document.getDocumentElement();
        Element sheetData = firstChild(root, "sheetData");
        int headerIndex = integer(headerRow.getAttribute("r"), -1);
        if (headerIndex < 1) {
            throw new IllegalArgumentException("No se pudo determinar la fila de encabezados.");
        }
        Set<Integer> tableColumns = new HashSet<>();
        for (Element cell : children(headerRow, "c")) {
            if (!cellText(cell, sharedStrings).trim().isEmpty()) {
                tableColumns.add(columnIndex(cell.getAttribute("r")));
            }
        }
        Map<Integer, Element> rowsByIndex = new HashMap<>();
        Element prototypeRow = null;
        for (Element row : children(sheetData, "row")) {
            int rowIndex = integer(row.getAttribute("r"), -1);
            rowsByIndex.put(rowIndex, row);
            if (rowIndex > headerIndex && prototypeRow == null) {
                prototypeRow = row;
            }
        }
        Map<Integer, String> styleByColumn = new HashMap<>();
        if (prototypeRow != null) {
            for (Element cell : children(prototypeRow, "c")) {
                int column = columnIndex(cell.getAttribute("r"));
                if (column > 0 && cell.hasAttribute("s")) {
                    styleByColumn.put(column, cell.getAttribute("s"));
                }
            }
        }
        for (Element row : children(sheetData, "row")) {
            int rowIndex = integer(row.getAttribute("r"), -1);
            if (rowIndex > headerIndex) {
                for (Element cell : new ArrayList<>(children(row, "c"))) {
                    int column = columnIndex(cell.getAttribute("r"));
                    if (tableColumns.contains(column)
                            && (firstChild(cell, "f") == null
                            || columnMap.containsKey(column))) {
                        clearCellValue(cell);
                    }
                }
            }
        }
        for (int recordIndex = 0; recordIndex < records.size(); recordIndex++) {
            int rowIndex = headerIndex + 1 + recordIndex;
            Element row = rowsByIndex.get(rowIndex);
            if (row == null) {
                row = document.createElementNS(MAIN_NS, "row");
                row.setAttribute("r", Integer.toString(rowIndex));
                insertSorted(sheetData, row, rowIndex, "row");
                rowsByIndex.put(rowIndex, row);
            }
            List<String> record = records.get(recordIndex).values;
            for (Map.Entry<Integer, Integer> mapping : columnMap.entrySet()) {
                int column = mapping.getKey();
                int csvIndex = mapping.getValue();
                String value = csvIndex < record.size() ? record.get(csvIndex) : "";
                Element cell = findCell(row, column);
                if (cell == null) {
                    if (value.isEmpty()) {
                        continue;
                    }
                    cell = document.createElementNS(MAIN_NS, "c");
                    cell.setAttribute("r", columnName(column) + rowIndex);
                    insertSorted(row, cell, column, "c");
                }
                // Todas las filas de datos usan un único estilo (el más
                // frecuente en la plantilla), incluso las celdas vacías, para
                // que no queden fuentes de distinto tamaño.
                String style = estiloUniforme != null
                        ? estiloUniforme : styleByColumn.get(column);
                if (style != null) {
                    cell.setAttribute("s", style);
                } else {
                    cell.removeAttribute("s");
                }
                if (!value.isEmpty()) {
                    setCellValue(document, cell, value,
                            hasDateValidation(validations, column));
                }
            }
        }
        escribirMetadatos(document, sheetData, sharedStrings, metadatos,
                headerRow);
        return serialize(document);
    }

    private static void escribirMetadatos(Document document, Element sheetData,
                                          List<String> sharedStrings,
                                          Map<String, String> metadatos,
                                          Element headerRow) {
        if (metadatos.isEmpty()) {
            return;
        }
        int filaEncabezado = integer(headerRow.getAttribute("r"), -1);
        for (Element fila : children(sheetData, "row")) {
            int numeroFila = integer(fila.getAttribute("r"), -1);
            if (numeroFila >= filaEncabezado) {
                continue;
            }
            for (Element celda : children(fila, "c")) {
                String clave = normalizeHeader(cellText(celda, sharedStrings));
                if (!metadatos.containsKey(clave)) {
                    continue;
                }
                int columna = columnIndex(celda.getAttribute("r")) + 1;
                Element destino = findCell(fila, columna);
                if (destino == null) {
                    destino = document.createElementNS(MAIN_NS, "c");
                    destino.setAttribute("r", columnName(columna)
                            + fila.getAttribute("r"));
                    if (celda.hasAttribute("s")) {
                        destino.setAttribute("s", celda.getAttribute("s"));
                    }
                    insertSorted(fila, destino, columna, "c");
                }
                setCellValue(document, destino, metadatos.get(clave), false);
            }
        }
    }

    private static void ampliarRangosValidacion(Document document, int headerIndex,
                                                int numRegistros) {
        if (numRegistros <= 0) {
            return;
        }
        int finDatos = headerIndex + numRegistros;
        int nuevoFin = Math.min(1048576,
                finDatos + Math.max(100, numRegistros / 10));
        Pattern rango = Pattern.compile(
                "^(\\$?[A-Za-z]{1,3}\\$?)(\\d+):(\\$?[A-Za-z]{1,3}\\$?)(\\d+)$");
        Element contenedor = firstChild(document.getDocumentElement(),
                "dataValidations");
        for (Element validacion : children(contenedor, "dataValidation")) {
            String referencias = validacion.getAttribute("sqref").trim();
            if (referencias.isEmpty()) {
                continue;
            }
            StringBuilder resultado = new StringBuilder();
            for (String referencia : referencias.split("\\s+")) {
                Matcher matcher = rango.matcher(referencia);
                if (matcher.matches()) {
                    int desde = Integer.parseInt(matcher.group(2));
                    int hasta = Integer.parseInt(matcher.group(4));
                    if (desde > headerIndex && nuevoFin > hasta) {
                        referencia = matcher.group(1) + matcher.group(2) + ":"
                                + matcher.group(3) + nuevoFin;
                    }
                }
                if (resultado.length() > 0) {
                    resultado.append(' ');
                }
                resultado.append(referencia);
            }
            validacion.setAttribute("sqref", resultado.toString());
        }
    }

    private static String estiloDatosUniforme(ZipFile zip, Document sheet,
                                              int headerIndex) throws Exception {
        Document estilos;
        try {
            estilos = readXml(zip, "xl/styles.xml");
        } catch (Exception e) {
            return null;
        }
        Element fonts = firstChild(estilos.getDocumentElement(), "fonts");
        List<Double> tamaños = new ArrayList<>();
        if (fonts != null) {
            for (Element font : children(fonts, "font")) {
                Element sz = firstChild(font, "sz");
                double tamaño = 11.0;
                if (sz != null) {
                    try {
                        tamaño = Double.parseDouble(sz.getAttribute("val"));
                    } catch (NumberFormatException ignored) {
                        // Se mantiene el tamaño por defecto.
                    }
                }
                tamaños.add(tamaño);
            }
        }
        Element xfs = firstChild(estilos.getDocumentElement(), "cellXfs");
        List<Element> registrosXf = xfs == null ? Arrays.asList() : children(xfs, "xf");

        Map<Integer, Integer> frecuencia = new HashMap<>();
        Element sheetData = firstChild(sheet.getDocumentElement(), "sheetData");
        for (Element row : children(sheetData, "row")) {
            if (integer(row.getAttribute("r"), -1) <= headerIndex) {
                continue;
            }
            for (Element cell : children(row, "c")) {
                if (cell.hasAttribute("s")) {
                    int indice = integer(cell.getAttribute("s"), -1);
                    if (indice >= 0) {
                        frecuencia.put(indice, frecuencia.getOrDefault(indice, 0) + 1);
                    }
                }
            }
        }

        double menor = Double.MAX_VALUE;
        String mejor = null;
        int mejorFrecuencia = -1;
        for (Map.Entry<Integer, Integer> entrada : frecuencia.entrySet()) {
            int indice = entrada.getKey();
            int fontId = indice < registrosXf.size()
                    ? integer(registrosXf.get(indice).getAttribute("fontId"), 0) : 0;
            double tamaño = fontId < tamaños.size() ? tamaños.get(fontId) : 11.0;
            if (tamaño < menor || (tamaño == menor
                    && entrada.getValue() > mejorFrecuencia)) {
                menor = tamaño;
                mejor = Integer.toString(indice);
                mejorFrecuencia = entrada.getValue();
            }
        }
        return mejor;
    }

    private static boolean hasDateValidation(List<DataValidation> validations, int column) {
        for (DataValidation validation : validations) {
            if ("custom".equals(validation.type)
                    && validation.formula1.toUpperCase().contains("DATE(1900,1,1)")
                    && validation.appliesColumn(column)) {
                return true;
            }
        }
        return false;
    }

    private static Element findCell(Element row, int column) {
        for (Element cell : children(row, "c")) {
            if (columnIndex(cell.getAttribute("r")) == column) {
                return cell;
            }
        }
        return null;
    }

    private static void clearCellValue(Element cell) {
        cell.removeAttribute("t");
        removeChildren(cell, "v");
        removeChildren(cell, "is");
        removeChildren(cell, "f");
    }

    private static void setCellValue(Document document, Element cell, String value,
                                     boolean dateValue) {
        clearCellValue(cell);
        if (dateValue) {
            LocalDate date = parseDate(value);
            if (date != null) {
                cell.appendChild(createValue(document, excelSerial(date)));
                return;
            }
        }
        cell.setAttribute("t", "inlineStr");
        Element inline = document.createElementNS(MAIN_NS, "is");
        Element text = document.createElementNS(MAIN_NS, "t");
        text.setAttributeNS(XMLConstants.XML_NS_URI, "xml:space", "preserve");
        text.setTextContent(value);
        inline.appendChild(text);
        cell.appendChild(inline);
    }

    private static Element createValue(Document document, String value) {
        Element element = document.createElementNS(MAIN_NS, "v");
        element.setTextContent(value);
        return element;
    }

    private static String excelSerial(LocalDate date) {
        return Long.toString(java.time.temporal.ChronoUnit.DAYS.between(
                LocalDate.of(1899, 12, 30), date));
    }

    private static void removeChildren(Element parent, String localName) {
        for (Element child : new ArrayList<>(children(parent, localName))) {
            parent.removeChild(child);
        }
    }

    private static void insertSorted(Element parent, Element child, int index,
                                     String childName) {
        for (Element existing : children(parent, childName)) {
            String address = existing.getAttribute("r");
            int existingIndex = childName.equals("row")
                    ? integer(address, Integer.MAX_VALUE) : columnIndex(address);
            if (existingIndex > index) {
                parent.insertBefore(child, existing);
                return;
            }
        }
        parent.appendChild(child);
    }

    private static String cellText(Element cell, List<String> sharedStrings) {
        String type = cell.getAttribute("t");
        if ("s".equals(type)) {
            Element value = firstChild(cell, "v");
            int index = value == null ? -1 : integer(value.getTextContent(), -1);
            return index >= 0 && index < sharedStrings.size() ? sharedStrings.get(index) : "";
        }
        if ("inlineStr".equals(type)) {
            Element inline = firstChild(cell, "is");
            return inline == null ? "" : inline.getTextContent();
        }
        Element value = firstChild(cell, "v");
        return value == null ? "" : value.getTextContent();
    }

    private static List<String> readSharedStrings(ZipFile zip) throws Exception {
        ZipEntry entry = zip.getEntry("xl/sharedStrings.xml");
        if (entry == null) {
            return Collections.emptyList();
        }
        Document document = readXml(zip, entry.getName());
        List<String> strings = new ArrayList<>();
        for (Element item : children(document.getDocumentElement(), "si")) {
            strings.add(item.getTextContent());
        }
        return strings;
    }

    private static Map<String, String> relationshipTargets(Document document) {
        Map<String, String> targets = new HashMap<>();
        for (Element relationship : children(document.getDocumentElement(), "Relationship")) {
            targets.put(relationship.getAttribute("Id"),
                    relationship.getAttribute("Target"));
        }
        return targets;
    }

    private static String resolvePackagePath(String target) {
        String path = target.startsWith("/") ? target.substring(1) : "xl/" + target;
        List<String> parts = new ArrayList<>();
        for (String part : path.replace('\\', '/').split("/")) {
            if ("..".equals(part)) {
                if (!parts.isEmpty()) {
                    parts.remove(parts.size() - 1);
                }
            } else if (!part.isEmpty() && !".".equals(part)) {
                parts.add(part);
            }
        }
        return String.join("/", parts);
    }

    private static Document readXml(ZipFile zip, String path) throws Exception {
        ZipEntry entry = zip.getEntry(path);
        if (entry == null) {
            throw new IllegalArgumentException("Falta el componente " + path + " en el XLSM.");
        }
        try (InputStream input = zip.getInputStream(entry)) {
            DocumentBuilderFactory factory = secureFactory();
            return factory.newDocumentBuilder().parse(input);
        }
    }

    private static DocumentBuilderFactory secureFactory() throws Exception {
        DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
        factory.setNamespaceAware(true);
        factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        factory.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        factory.setFeature("http://xml.org/sax/features/external-general-entities", false);
        factory.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
        return factory;
    }

    private static byte[] serialize(Document document) throws Exception {
        TransformerFactory factory = TransformerFactory.newInstance();
        factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
        factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_STYLESHEET, "");
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        javax.xml.transform.Transformer transformer = factory.newTransformer();
        transformer.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
        transformer.setOutputProperty(OutputKeys.OMIT_XML_DECLARATION, "no");
        transformer.setOutputProperty(OutputKeys.INDENT, "no");
        transformer.transform(new DOMSource(document), new StreamResult(output));
        return output.toByteArray();
    }

    private static Element firstChild(Element parent, String name) {
        if (parent == null) {
            return null;
        }
        for (Node node = parent.getFirstChild(); node != null; node = node.getNextSibling()) {
            if (node instanceof Element && name.equals(node.getLocalName())) {
                return (Element) node;
            }
        }
        return null;
    }

    private static List<Element> children(Element parent, String name) {
        List<Element> result = new ArrayList<>();
        if (parent == null) {
            return result;
        }
        for (Node node = parent.getFirstChild(); node != null; node = node.getNextSibling()) {
            if (node instanceof Element && name.equals(node.getLocalName())) {
                result.add((Element) node);
            }
        }
        return result;
    }

    private static String normalizeHeader(String value) {
        String normalized = Normalizer.normalize(value == null ? "" : value.trim(),
                Normalizer.Form.NFD).replaceAll("\\p{M}", "").toLowerCase()
                .replaceAll("\\s*\\*+$", "");
        return normalized.replaceAll("\\s+", " ");
    }

    private static int columnIndex(String address) {
        int column = 0;
        for (int i = 0; i < address.length(); i++) {
            char ch = Character.toUpperCase(address.charAt(i));
            if (ch < 'A' || ch > 'Z') {
                break;
            }
            column = column * 26 + ch - 'A' + 1;
        }
        return column;
    }

    private static CellRange parseRange(String reference) {
        Matcher matcher = Pattern.compile(
                "\\$?([A-Z]{1,3})\\$?(\\d+)(?::\\$?([A-Z]{1,3})\\$?(\\d+))?",
                Pattern.CASE_INSENSITIVE).matcher(reference);
        if (!matcher.matches()) {
            return null;
        }
        int firstColumn = columnIndex(matcher.group(1));
        int firstRow = integer(matcher.group(2), -1);
        int lastColumn = matcher.group(3) == null
                ? firstColumn : columnIndex(matcher.group(3));
        int lastRow = matcher.group(4) == null
                ? firstRow : integer(matcher.group(4), firstRow);
        return new CellRange(firstColumn, firstRow, lastColumn, lastRow);
    }

    private static String columnName(int column) {
        StringBuilder name = new StringBuilder();
        while (column > 0) {
            int remainder = (column - 1) % 26;
            name.append((char) ('A' + remainder));
            column = (column - 1) / 26;
        }
        return name.reverse().toString();
    }

    private static int integer(String value, int fallback) {
        try {
            return Integer.parseInt(value);
        } catch (RuntimeException e) {
            return fallback;
        }
    }

    private static boolean truthy(String value) {
        return "1".equals(value) || "true".equalsIgnoreCase(value);
    }

    private static final class CellRange {
        private final int firstColumn;
        private final int firstRow;
        private final int lastColumn;
        private final int lastRow;

        private CellRange(int firstColumn, int firstRow, int lastColumn, int lastRow) {
            this.firstColumn = Math.min(firstColumn, lastColumn);
            this.firstRow = Math.min(firstRow, lastRow);
            this.lastColumn = Math.max(firstColumn, lastColumn);
            this.lastRow = Math.max(firstRow, lastRow);
        }

        private boolean contains(int column, int row) {
            return column >= firstColumn && column <= lastColumn
                    && row >= firstRow && row <= lastRow;
        }
    }

    private static final class DataValidation {
        private final String type;
        private final String formula1;
        private final String error;
        private final boolean allowBlank;
        private final List<CellRange> ranges;

        private DataValidation(String type, String formula1, String error,
                               boolean allowBlank, List<CellRange> ranges) {
            this.type = type;
            this.formula1 = formula1;
            this.error = error;
            this.allowBlank = allowBlank;
            this.ranges = ranges;
        }

        private boolean applies(int column, int row) {
            for (CellRange range : ranges) {
                if (range.contains(column, row)) {
                    return true;
                }
            }
            return false;
        }

        private boolean appliesColumn(int column) {
            for (CellRange range : ranges) {
                if (column >= range.firstColumn && column <= range.lastColumn) {
                    return true;
                }
            }
            return false;
        }

        private String errorMessage(String fallback) {
            return error == null || error.trim().isEmpty() ? fallback : error.trim();
        }
    }

    private static final class InputRecord {
        private final int csvRow;
        private final List<String> values;

        private InputRecord(int csvRow, List<String> values) {
            this.csvRow = csvRow;
            this.values = values;
        }
    }

    private static final class RejectedValue {
        private final int csvRow;
        private final String header;
        private final String value;
        private final String cause;

        private RejectedValue(int csvRow, String header, String value, String cause) {
            this.csvRow = csvRow;
            this.header = header;
            this.value = value;
            this.cause = cause;
        }
    }

    private static final class ValidationResult {
        private final List<InputRecord> accepted;
        private final List<RejectedValue> rejected;

        private ValidationResult(List<InputRecord> accepted, List<RejectedValue> rejected) {
            this.accepted = accepted;
            this.rejected = rejected;
        }
    }

    private static final class SheetMatch {
        private final String name;
        private final String path;
        private final Document document;
        private final Element headerRow;
        private final int csvHeaderRow;
        private final Map<Integer, Integer> columnMap;
        private final int matchedColumns;

        private SheetMatch(String name, String path, Document document, Element headerRow,
                           int csvHeaderRow, Map<Integer, Integer> columnMap,
                           int matchedColumns) {
            this.name = name;
            this.path = path;
            this.document = document;
            this.headerRow = headerRow;
            this.csvHeaderRow = csvHeaderRow;
            this.columnMap = columnMap;
            this.matchedColumns = matchedColumns;
        }
    }
}
