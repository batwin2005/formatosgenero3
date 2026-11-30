public final class ValidadorDireccionTest {
    private static int passed;

    private ValidadorDireccionTest() {
    }

    public static void main(String[] args) {
        expect("CALLE 13 # 8 - 50 SUR", "OK");
        expect("CALLE 13 # 8-50 SUR", "OK");
        expect("AVENIDA CARRERA 68 # 45-10 TORRE 2", "OK");
        expect("AVENIDA CALLE 26 # 92-32 LOCAL 5", "OK");
        expect("AUTOPISTA 25 # 40-10", "OK");
        expect("CAMINO 4 # 5-10", "OK");
        expect("CARRETERA 7 # 8-90", "OK");
        expect("DIAGONAL 15 # 3-21", "OK");
        expect("KILOMETRO 3 # 5-10", "OK");
        expect("TRANSVERSAL 10 # 12-30", "OK");
        expect("VEREDA 2 # 4-11", "OK");
        expect("VIA 5 # 10-20", "OK");
        expect("CALLE 80 # 15-20 APARTAMENTO 302", "OK");
        expect("CARRERA 87A # 87 - 97", "OK");
        expect("CARRERA 87 A # 87 - 97", "OK");
        expect("CALLE 13 # 8 - 50 SUR LOCAL 5", "OK");
        expect("CARRERA 7 # 71 - 21 LOCAL 305 CENTRO COMERCIAL ANDINO", "OK");
        expect("AVENIDA CALLE 26 # 92 - 32 LOCAL 12 CC EL DORADO", "OK");

        expectPrefix("CALLE # 1 - 20", "Dirección incompleta.");
        expectPrefix("AVENIDA # 5 - 20", "Dirección incompleta.");
        expectPrefix("CARRERA 7 # 71 - 21 LOCAL 5, TORRE 2",
                "Formato o caracteres");
        expectPrefix("AAA", "Tipo de vía inválido.");
        expectPrefix("MANZANA 5 CASA 10", "Tipo de vía inválido.");
        expectPrefix("CALLE 80", "Falta el carácter #.");
        expectPrefix("CALLE 80 NRO 15-20", "Falta el carácter #.");
        expectPrefix("CALLE 80 NO 15-20", "Falta el carácter #.");
        expectPrefix("CALLE 80 NUMERO 15-20", "Falta el carácter #.");
        expectPrefix("CALLE 80 N 15-20", "Falta el carácter #.");
        expectPrefix("CALLE 80 N° 15-20", "Falta el carácter #.");
        expectPrefix("CARRERA", "Dirección incompleta.");
        expectPrefix("CARRERA 10 #", "Dirección incompleta.");
        expectPrefix("CALLE 80 # 15", "Dirección incompleta.");
        expectPrefix("calle 80 # 15-20",
                "La dirección contiene minúsculas.");
        expectPrefix("CALLE 80 # 15-20 ÁREA",
                "La dirección contiene tildes o la letra ñ.");
        expectPrefix("CARRERA10#10-118", "Formato o caracteres");
        expectPrefix("CALLE 80#15-20", "Formato o caracteres");
        expectPrefix("CALLE 80  # 15-20", "Formato o caracteres");
        expectPrefix("CALLE 80 # 15-20, APTO 3",
                "Formato o caracteres");
        expectPrefix("", "Dirección incompleta.");

        System.out.println("Pruebas de direcciones: " + passed + " correctas.");
    }

    private static void expect(String input, String expected) {
        String actual = ValidadorDireccion.validar(input);
        if (!expected.equals(actual)) {
            throw new AssertionError("Entrada '" + input + "': se esperaba '"
                    + expected + "', resultado '" + actual + "'.");
        }
        passed++;
    }

    private static void expectPrefix(String input, String prefix) {
        String actual = ValidadorDireccion.validar(input);
        if (!actual.startsWith(prefix)) {
            throw new AssertionError("Entrada '" + input + "': se esperaba un "
                    + "mensaje que iniciara con '" + prefix + "', resultado '"
                    + actual + "'.");
        }
        passed++;
    }
}
