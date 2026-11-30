import java.util.regex.Pattern;

final class ValidadorDireccion {
    private static final String MSG_TIPO_VIA =
            "Tipo de vía inválido. Inicie con una vía permitida: AUTOPISTA, "
                    + "AVENIDA, AVENIDA CALLE, AVENIDA CARRERA, CALLE, CAMINO, "
                    + "CARRERA, CARRETERA, DIAGONAL, KILOMETRO, TRANSVERSAL, "
                    + "VEREDA o VIA. Ejemplo: CALLE 13 # 8 - 50.";
    private static final String MSG_FALTA_NUMERAL =
            "Falta el carácter #. Separe con # la numeración de la vía y la "
                    + "numeración secundaria. NRO, NO, N°, NUMERO y N no "
                    + "reemplazan #. Ejemplo: CALLE 13 # 8 - 50.";
    private static final String MSG_INCOMPLETA =
            "Dirección incompleta. Debe incluir el número de la vía antes de # "
                    + "y la numeración secundaria completa después de #, con "
                    + "dos números separados por guion. Ejemplo: "
                    + "CALLE 13 # 8 - 50.";
    private static final String MSG_MINUSCULAS =
            "La dirección contiene minúsculas. Escriba toda la dirección en "
                    + "MAYÚSCULAS. Ejemplo: CALLE 13 # 8 - 50.";
    private static final String MSG_TILDES =
            "La dirección contiene tildes o la letra ñ. Quite las tildes y "
                    + "escriba N en lugar de ñ. Ejemplo: "
                    + "AVENIDA CALLE 26 # 8 - 50.";
    private static final String MSG_FORMATO =
            "Formato o caracteres no válidos. Use solo letras MAYÚSCULAS sin "
                    + "tildes, números, espacios sencillos, # y guion. Separe "
                    + "la vía del número y deje espacios alrededor de #. El "
                    + "guion puede escribirse como 8-50 o 8 - 50. Después de "
                    + "la numeración puede llevar LOCAL, TORRE, APARTAMENTO, "
                    + "INTERIOR, OFICINA o el nombre del centro comercial. No "
                    + "use comas ni puntos. Ejemplo: "
                    + "CALLE 13 # 8 - 50 SUR LOCAL 5 CENTRO COMERCIAL ANDINO.";
    private static final String[] TIPOS_VIA = {
            "AVENIDA CARRERA", "AVENIDA CALLE", "AUTOPISTA", "AVENIDA",
            "CAMINO", "CALLE", "CARRERA", "CARRETERA", "DIAGONAL",
            "KILOMETRO", "TRANSVERSAL", "VEREDA", "VIA"
    };
    private static final Pattern SUSTITUTO_NUMERAL =
            Pattern.compile("(^| )(NRO|NO|NUMERO|N|N°)( |$|[0-9])",
                    Pattern.CASE_INSENSITIVE);
    private static final Pattern NUMERACION_SECUNDARIA =
            Pattern.compile("[0-9]+ *- *[0-9]+");

    private ValidadorDireccion() {
    }

    static String validar(String value) {
        if (value == null || value.trim().isEmpty()) {
            return MSG_INCOMPLETA;
        }
        if (contieneTildes(value)) {
            return MSG_TILDES;
        }
        if (!value.equals(value.toUpperCase(java.util.Locale.ROOT))) {
            return MSG_MINUSCULAS;
        }
        if (SUSTITUTO_NUMERAL.matcher(value).find()) {
            return MSG_FALTA_NUMERAL;
        }
        if (value.indexOf(',') >= 0 || value.indexOf('.') >= 0) {
            String sugerencia = value.replace(',', ' ').replace('.', ' ')
                    .replaceAll("\\s+", " ").trim();
            return MSG_FORMATO + " Sugerencia: " + sugerencia + ".";
        }
        if (!soloCaracteresPermitidos(value)
                || !value.equals(value.trim())
                || value.contains("  ")) {
            return MSG_FORMATO;
        }

        String via = tipoVia(value);
        if (via.isEmpty()) {
            return MSG_TIPO_VIA;
        }
        String resto = value.substring(via.length());
        if (resto.isEmpty() || !contieneDigito(resto)) {
            return MSG_INCOMPLETA;
        }

        int numeral = value.indexOf('#');
        if (numeral < 0) {
            return MSG_FALTA_NUMERAL;
        }
        if (value.indexOf('#', numeral + 1) >= 0) {
            return MSG_FORMATO;
        }

        String antes = value.substring(0, numeral);
        String despues = value.substring(numeral + 1);
        if (!contieneDigito(antes) || despues.trim().isEmpty()
                || !NUMERACION_SECUNDARIA.matcher(despues).find()) {
            return MSG_INCOMPLETA;
        }

        String structure = "^" + Pattern.quote(via)
                + " [0-9]+ ?[A-Z]? # [0-9]+ *- *[0-9]+( [A-Z0-9#-]+)*$";
        return Pattern.matches(structure, value) ? "OK" : MSG_FORMATO;
    }

    private static String tipoVia(String direccion) {
        for (String tipo : TIPOS_VIA) {
            if (!direccion.startsWith(tipo)) {
                continue;
            }
            if (direccion.length() == tipo.length()) {
                return tipo;
            }
            char siguiente = direccion.charAt(tipo.length());
            if (Character.isDigit(siguiente) || siguiente == '#') {
                return tipo;
            }
            if (siguiente == ' ') {
                String resto = direccion.substring(tipo.length()).trim();
                if (resto.isEmpty() || Character.isDigit(resto.charAt(0))
                        || resto.charAt(0) == '#') {
                    return tipo;
                }
            }
        }
        return "";
    }

    private static boolean soloCaracteresPermitidos(String value) {
        for (int i = 0; i < value.length(); i++) {
            char caracter = value.charAt(i);
            if (!((caracter >= 'A' && caracter <= 'Z')
                    || (caracter >= '0' && caracter <= '9')
                    || caracter == ' ' || caracter == '#' || caracter == '-')) {
                return false;
            }
        }
        return true;
    }

    private static boolean contieneTildes(String value) {
        for (int i = 0; i < value.length(); i++) {
            char caracter = value.charAt(i);
            if ("ÁÉÍÑÓÚÜáéíñóúü".indexOf(caracter) >= 0
                    || (caracter >= '\u0300' && caracter <= '\u036F')) {
                return true;
            }
        }
        return false;
    }

    private static boolean contieneDigito(String value) {
        for (int i = 0; i < value.length(); i++) {
            if (value.charAt(i) >= '0' && value.charAt(i) <= '9') {
                return true;
            }
        }
        return false;
    }
}
