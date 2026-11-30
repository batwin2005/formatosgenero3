import java.io.BufferedWriter;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * Toma los CSV de BCS de un directorio, elige el más reciente de un formato,
 * lo normaliza a la estructura de la plantilla CSV y genera un libro con el
 * diseño de la plantilla XLSX usando el convertidor 05.
 */
public final class ProcesadorBcs {
    private static final Pattern FECHA_BCS =
            Pattern.compile("^(\\d{4})/(\\d{1,2})/(\\d{1,2})$");
    private static final Pattern FECHA_NOMBRE =
            Pattern.compile("BCS-.*?-(\\d{8})\\.csv$", Pattern.CASE_INSENSITIVE);
    private static final Pattern DIRECCION_INTERNA =
            Pattern.compile("^(.*#\\s*)(\\d+)\\s+([A-Z])\\s*-\\s*(\\d+)(.*)$");
    private static final Pattern DIRECCION_VIA =
            Pattern.compile("^(.*?)(\\d+)\\s+([A-Z])\\s+#(.*)$");

    private ProcesadorBcs() {
    }

    public static void main(String[] args) {
        boolean validar = true;
        boolean todos = false;
        List<String> argumentos = new ArrayList<>();
        for (String arg : args) {
            if ("--sin-validaciones".equals(arg)) {
                validar = false;
            } else if ("--todos".equals(arg)) {
                todos = true;
            } else {
                argumentos.add(arg);
            }
        }
        String[] a = argumentos.toArray(new String[0]);
        if (a.length != 6) {
            System.err.println("Uso: java -jar convertidor-bcs-xlsx.jar "
                    + "[--sin-validaciones] [--todos] <directorioBCS> <F-014|F-025> "
                    + "<plantilla.csv> <plantilla.xlsx> <csvNormalizado> <salida.xlsx>");
            System.exit(2);
        }
        try {
            run(Paths.get(a[0]).toAbsolutePath().normalize(),
                    a[1].toUpperCase(Locale.ROOT),
                    Paths.get(a[2]).toAbsolutePath().normalize(),
                    Paths.get(a[3]).toAbsolutePath().normalize(),
                    Paths.get(a[4]).toAbsolutePath().normalize(),
                    Paths.get(a[5]).toAbsolutePath().normalize(), validar, todos);
        } catch (Exception e) {
            System.err.println("Error: " + e.getMessage());
            System.exit(1);
        }
    }

    private static void run(Path dirBcs, String formato, Path plantillaCsv,
                            Path plantillaXlsx, Path csvNorm, Path salida,
                            boolean validar, boolean todos) throws Exception {
        if (!formato.equals("F-014") && !formato.equals("F-025")) {
            throw new IllegalArgumentException("El formato debe ser F-014 o F-025.");
        }
        if (!Files.isDirectory(dirBcs)) {
            throw new IllegalArgumentException("No se encuentra el directorio BCS: " + dirBcs);
        }
        if (!Files.isRegularFile(plantillaCsv)) {
            throw new IllegalArgumentException("No se encuentra la plantilla CSV: " + plantillaCsv);
        }
        if (!Files.isRegularFile(plantillaXlsx)) {
            throw new IllegalArgumentException("No se encuentra la plantilla XLSX: " + plantillaXlsx);
        }

        List<Path> archivos;
        if (todos) {
            archivos = listarBcs(dirBcs, formato);
            if (archivos.isEmpty()) {
                throw new IllegalArgumentException("No hay BCS de " + formato + " en " + dirBcs);
            }
        } else {
            Path unico = seleccionarBcs(dirBcs, formato);
            if (unico == null) {
                throw new IllegalArgumentException("No hay BCS de " + formato + " en " + dirBcs);
            }
            archivos = Collections.singletonList(unico);
        }
        String fechaArchivo = fechaDelNombre(
                archivos.get(archivos.size() - 1).getFileName().toString());

        List<List<String>> plantillaFilas = parseCsv(new String(
                Files.readAllBytes(plantillaCsv), StandardCharsets.UTF_8));
        int cabeceraPlantilla = indiceCabeceraPlantilla(plantillaFilas, formato);
        if (cabeceraPlantilla < 0) {
            throw new IllegalArgumentException("No se encontraron las filas de encabezados.");
        }
        List<String> columnasSalida = plantillaFilas.get(cabeceraPlantilla);

        Map<String, String> metadatos = new HashMap<>();
        for (Path bcs : archivos) {
            metadatos.putAll(metadatosDe(bcs, formato));
        }

        List<List<String>> resultado = new ArrayList<>();
        for (int i = 0; i < cabeceraPlantilla; i++) {
            List<String> fila = new ArrayList<>(plantillaFilas.get(i));
            if (formato.equals("F-025")) {
                String clave = normalizar(valor(fila, 2));
                if (CLAVES_METADATO.contains(clave)) {
                    while (fila.size() < 4) {
                        fila.add("");
                    }
                    String contenido = metadatos.get(clave);
                    if (clave.equals("fecha") && (contenido == null
                            || contenido.isEmpty())) {
                        contenido = fechaAExcel(fechaArchivo);
                    }
                    fila.set(3, contenido == null ? "" : contenido);
                }
            }
            resultado.add(fila);
        }
        resultado.add(new ArrayList<>(columnasSalida));

        Map<Integer, String> filaArchivo = new HashMap<>();
        int filasDatos = 0;
        for (Path bcs : archivos) {
            List<List<String>> bcsFilas = parseCsv(new String(
                    Files.readAllBytes(bcs), StandardCharsets.UTF_8));
            int cabeceraBcs = indiceCabeceraBcs(bcsFilas, formato);
            if (cabeceraBcs < 0) {
                throw new IllegalArgumentException(
                        "No se encontró la cabecera en " + bcs.getFileName());
            }
            Map<String, Integer> columnasBcs = new HashMap<>();
            for (int i = 0; i < bcsFilas.get(cabeceraBcs).size(); i++) {
                String nombre = normalizar(bcsFilas.get(cabeceraBcs).get(i));
                if (!nombre.isEmpty()) {
                    columnasBcs.putIfAbsent(alias(nombre), i);
                }
            }
            int filasArchivo = 0;
            for (int i = cabeceraBcs + 1; i < bcsFilas.size(); i++) {
                List<String> filaBcs = bcsFilas.get(i);
                if (esVacia(filaBcs)) {
                    continue;
                }
                List<String> destino = new ArrayList<>();
                for (int c = 0; c < columnasSalida.size(); c++) {
                    String cabecera = normalizar(columnasSalida.get(c));
                    Integer indiceBcs = columnasBcs.get(cabecera);
                    String valor = indiceBcs == null ? "" : valor(filaBcs, indiceBcs);
                    destino.add(normalizarValor(cabecera, valor, columnasBcs, filaBcs,
                            fechaArchivo));
                }
                filaArchivo.put(resultado.size() + 1, bcs.getFileName().toString());
                resultado.add(destino);
                filasDatos++;
                filasArchivo++;
            }
            System.out.println("Procesado: " + bcs.getFileName()
                    + " (" + filasArchivo + " filas)");
        }

        escribirCsv(csvNorm, resultado);
        ConvertidorCsvXlsm.convert(plantillaXlsx, csvNorm, salida, validar);
        anadirArchivoAlReporte(salida, filaArchivo);
        System.out.println("Archivos BCS procesados: " + archivos.size());
        System.out.println("Filas normalizadas: " + filasDatos);
        System.out.println("CSV normalizado: " + csvNorm);
    }

    private static Path seleccionarBcs(Path dir, String formato) throws IOException {
        String prefijo = "BCS-" + (formato.equals("F-014") ? "f014" : "f025") + "-";
        try (Stream<Path> stream = Files.list(dir)) {
            return stream.filter(Files::isRegularFile)
                    .filter(p -> p.getFileName().toString().startsWith(prefijo))
                    .filter(p -> p.getFileName().toString().toLowerCase().endsWith(".csv"))
                    .sorted((a, b) -> a.getFileName().toString()
                            .compareTo(b.getFileName().toString()))
                    .reduce((first, second) -> second)
                    .orElse(null);
        }
    }

    private static List<Path> listarBcs(Path dir, String formato) throws IOException {
        String prefijo = "BCS-" + (formato.equals("F-014") ? "f014" : "f025") + "-";
        try (Stream<Path> stream = Files.list(dir)) {
            return stream.filter(Files::isRegularFile)
                    .filter(p -> p.getFileName().toString().startsWith(prefijo))
                    .filter(p -> p.getFileName().toString().toLowerCase().endsWith(".csv"))
                    .sorted((a, b) -> a.getFileName().toString()
                            .compareTo(b.getFileName().toString()))
                    .collect(Collectors.toList());
        }
    }

    private static void anadirArchivoAlReporte(Path salida,
                                                Map<Integer, String> filaArchivo)
            throws IOException {
        String nombre = salida.getFileName().toString();
        int punto = nombre.lastIndexOf('.');
        String base = punto < 0 ? nombre : nombre.substring(0, punto);
        Path reporte = salida.resolveSibling(base + "-rechazados.csv");
        if (!Files.exists(reporte)) {
            return;
        }
        List<List<String>> filas = parseCsv(new String(
                Files.readAllBytes(reporte), StandardCharsets.UTF_8));
        for (int i = 0; i < filas.size(); i++) {
            List<String> fila = filas.get(i);
            if (i == 0) {
                fila.add("Archivo BCS");
                continue;
            }
            String archivo = "";
            try {
                String origen = filaArchivo.get(Integer.parseInt(fila.get(0).trim()));
                archivo = origen == null ? "" : origen;
            } catch (RuntimeException ignored) {
                // Fila sin referencia conocida.
            }
            fila.add(archivo);
        }
        escribirCsv(reporte, filas);
    }

    private static final List<String> CLAVES_METADATO = Arrays.asList(
            "ciudad", "fecha", "entidad solicitante", "nombre funcionario",
            "cargo", "dependencia");

    private static Map<String, String> metadatosDe(Path bcs, String formato)
            throws Exception {
        Map<String, String> resultado = new HashMap<>();
        List<List<String>> filas = parseCsv(new String(
                Files.readAllBytes(bcs), StandardCharsets.UTF_8));
        int cabecera = indiceCabeceraBcs(filas, formato);
        int limite = cabecera < 0 ? filas.size() : cabecera;
        for (int i = 0; i < limite; i++) {
            List<String> fila = filas.get(i);
            for (int j = 0; j + 1 < fila.size(); j++) {
                String clave = normalizar(fila.get(j));
                if (CLAVES_METADATO.contains(clave)) {
                    resultado.put(clave, fila.get(j + 1).trim());
                }
            }
        }
        return resultado;
    }

    private static String fechaDelNombre(String nombre) {
        Matcher matcher = FECHA_NOMBRE.matcher(nombre);
        if (!matcher.matches()) {
            return "";
        }
        String fecha = matcher.group(1);
        return fecha.substring(0, 4) + "-" + fecha.substring(4, 6) + "-" + fecha.substring(6, 8);
    }

    private static int indiceCabeceraPlantilla(List<List<String>> filas, String formato) {
        String buscado = formato.equals("F-014") ? "fecha solicitud"
                : "tipo de identificacion empresa";
        for (int i = 0; i < filas.size(); i++) {
            for (String campo : filas.get(i)) {
                if (normalizar(campo).equals(buscado)) {
                    return i;
                }
            }
        }
        return -1;
    }

    private static int indiceCabeceraBcs(List<List<String>> filas, String formato) {
        String buscado = formato.equals("F-014") ? "fecha solicitud"
                : "tipo de identificacion";
        for (int i = 0; i < filas.size(); i++) {
            for (String campo : filas.get(i)) {
                if (normalizar(campo).startsWith(buscado)) {
                    return i;
                }
            }
        }
        return -1;
    }

    private static String alias(String nombre) {
        if (nombre.equals("tipo de identificacion")) {
            return "tipo de identificacion empresa";
        }
        return nombre;
    }

    private static String normalizarValor(String cabecera, String valor,
                                          Map<String, Integer> columnas,
                                          List<String> fila, String fechaArchivo) {
        String resultado = valor.trim().replaceAll("\\s+", " ");
        if (resultado.isEmpty()) {
            return "";
        }
        if (cabecera.equals("fecha solicitud")) {
            Matcher fecha = FECHA_BCS.matcher(resultado);
            if (fecha.matches()) {
                return fecha.group(3) + "-" + fecha.group(2) + "-" + fecha.group(1);
            }
            return resultado;
        }
        if (cabecera.equals("depto1") || cabecera.equals("depto2")) {
            return izquierda(resultado, 2);
        }
        if (cabecera.equals("ciudad1") || cabecera.equals("ciudad2")) {
            if (resultado.matches("[0-9]{5}")) {
                return resultado;
            }
            String depto = cabecera.equals("ciudad1") ? "depto1" : "depto2";
            Integer indice = columnas.get(depto);
            String codigoDepto = indice == null ? "" : valor(fila, indice).trim();
            return izquierda(codigoDepto, 2) + izquierda(resultado, 3);
        }
        if (cabecera.startsWith("direccion")) {
            String direccion = sinTildes(resultado.toUpperCase(Locale.ROOT))
                    .replace(',', ' ').replace('.', ' ')
                    .replaceAll("\\s+", " ").trim();
            Matcher via = DIRECCION_VIA.matcher(direccion);
            if (via.matches()) {
                direccion = via.group(1) + via.group(2) + via.group(3)
                        + " #" + via.group(4);
            }
            Matcher interna = DIRECCION_INTERNA.matcher(direccion);
            if (interna.matches()) {
                return interna.group(1) + interna.group(2) + " - " + interna.group(4)
                        + " " + interna.group(3) + interna.group(5).trim();
            }
            return direccion;
        }
        if (cabecera.equals("tipo id comercio") || cabecera.equals("tipo id r.p.")) {
            return resultado.replaceFirst("^0+(?=\\d)", "");
        }
        if (cabecera.equals("nombre comercio") || cabecera.equals("razon social")
                || cabecera.equals("nombres") || cabecera.equals("apellidos")
                || cabecera.equals("correo") || cabecera.equals("nombre del representante")) {
            return resultado.toUpperCase(Locale.ROOT);
        }
        return resultado;
    }

    private static String fechaAExcel(String fechaIso) {
        if (fechaIso == null || fechaIso.isEmpty()) {
            return "";
        }
        String[] partes = fechaIso.split("-");
        return partes[2] + "-" + partes[1] + "-" + partes[0];
    }

    private static String izquierda(String valor, int longitud) {
        String limpio = valor.trim().replaceFirst("^0+(?=\\d)", "");
        if (limpio.length() >= longitud) {
            return limpio;
        }
        StringBuilder resultado = new StringBuilder();
        for (int i = limpio.length(); i < longitud; i++) {
            resultado.append('0');
        }
        return resultado.append(limpio).toString();
    }

    private static String sinTildes(String valor) {
        return Normalizer.normalize(valor, Normalizer.Form.NFD)
                .replaceAll("\\p{M}", "");
    }

    private static String normalizar(String valor) {
        return sinTildes(valor == null ? "" : valor.trim())
                .toLowerCase(Locale.ROOT)
                .replaceAll("\\s+", " ");
    }

    private static String valor(List<String> fila, int indice) {
        return indice >= 0 && indice < fila.size() ? fila.get(indice) : "";
    }

    private static boolean esVacia(List<String> fila) {
        for (String valor : fila) {
            if (!valor.trim().isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private static List<List<String>> parseCsv(String texto) {
        List<List<String>> filas = new ArrayList<>();
        List<String> fila = new ArrayList<>();
        StringBuilder campo = new StringBuilder();
        boolean entreComillas = false;
        if (!texto.isEmpty() && texto.charAt(0) == '\uFEFF') {
            texto = texto.substring(1);
        }
        for (int i = 0; i < texto.length(); i++) {
            char c = texto.charAt(i);
            if (entreComillas) {
                if (c == '"') {
                    if (i + 1 < texto.length() && texto.charAt(i + 1) == '"') {
                        campo.append('"');
                        i++;
                    } else {
                        entreComillas = false;
                    }
                } else {
                    campo.append(c);
                }
            } else if (c == '"' && campo.length() == 0) {
                entreComillas = true;
            } else if (c == ';') {
                fila.add(campo.toString());
                campo.setLength(0);
            } else if (c == '\r' || c == '\n') {
                fila.add(campo.toString());
                campo.setLength(0);
                if (!esVacia(fila)) {
                    filas.add(fila);
                }
                fila = new ArrayList<>();
                if (c == '\r' && i + 1 < texto.length() && texto.charAt(i + 1) == '\n') {
                    i++;
                }
            } else {
                campo.append(c);
            }
        }
        if (campo.length() > 0 || !fila.isEmpty()) {
            fila.add(campo.toString());
            if (!esVacia(fila)) {
                filas.add(fila);
            }
        }
        return filas;
    }

    private static void escribirCsv(Path salida, List<List<String>> filas) throws IOException {
        Path padre = salida.getParent();
        if (padre != null) {
            Files.createDirectories(padre);
        }
        try (BufferedWriter writer = Files.newBufferedWriter(salida, StandardCharsets.UTF_8)) {
            writer.write('\uFEFF');
            for (List<String> fila : filas) {
                for (int i = 0; i < fila.size(); i++) {
                    if (i > 0) {
                        writer.write(';');
                    }
                    String valor = fila.get(i);
                    boolean comillas = valor.indexOf(';') >= 0 || valor.indexOf('"') >= 0
                            || valor.indexOf('\r') >= 0 || valor.indexOf('\n') >= 0;
                    if (comillas) {
                        writer.write('"');
                    }
                    writer.write(valor.replace("\"", "\"\""));
                    if (comillas) {
                        writer.write('"');
                    }
                }
                writer.write("\r\n");
            }
        }
    }
}
