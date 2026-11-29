IMPORT os

GLOBALS
    DEFINE g_entidad    STRING
    DEFINE g_plantilla  STRING
    DEFINE g_codigo     STRING
    DEFINE g_pagina     INTEGER
    DEFINE g_paginas    INTEGER
    DEFINE g_pagina_txt STRING
    DEFINE g_filas      INTEGER
    DEFINE g_f025_ciudad      STRING
    DEFINE g_f025_fecha       STRING
    DEFINE g_f025_entidad_sol STRING
    DEFINE g_f025_nombre_fun  STRING
    DEFINE g_f025_cargo       STRING
    DEFINE g_f025_dependencia STRING

    DEFINE g_f014 DYNAMIC ARRAY OF RECORD
        f01 STRING, f02 STRING, f03 STRING, f04 STRING, f05 STRING,
        f06 STRING, f07 STRING, f08 STRING, f09 STRING, f10 STRING,
        f11 STRING, f12 STRING, f13 STRING, f14 STRING, f15 STRING,
        f16 STRING, f17 STRING, f18 STRING, f19 STRING, f20 STRING,
        f21 STRING, f22 STRING, f23 STRING, f24 STRING, f25 STRING,
        f26 STRING
    END RECORD

    DEFINE g_f025 DYNAMIC ARRAY OF RECORD
        t01 STRING, t02 STRING, t03 STRING, t04 STRING, t05 STRING,
        t06 STRING, t07 STRING, t08 STRING, t09 STRING
    END RECORD
END GLOBALS

MAIN
    DEFINE v_seguir BOOLEAN

    CALL ui.Interface.setName("formatos")

    CALL preparar_carpetas()
    CALL log_info("Inicio del programa")

    LET v_seguir = TRUE
    WHILE v_seguir
        CALL pantalla_entidad()
        IF g_entidad IS NULL THEN
            LET v_seguir = FALSE
        ELSE
            CALL pantalla_plantilla()
        END IF
    END WHILE
END MAIN

FUNCTION pantalla_entidad()
    DEFINE v_acepto  BOOLEAN
    DEFINE v_entidad STRING

    LET v_acepto = FALSE
    LET g_entidad = NULL
    LET v_entidad = "REDEBAN"

    OPEN FORM f_ent FROM "menu_banco"
    DISPLAY FORM f_ent

    DIALOG ATTRIBUTES(UNBUFFERED)
        INPUT v_entidad FROM FORMONLY.entidad
        END INPUT
        ON ACTION btn_aceptar
            IF v_entidad IS NULL THEN
                MESSAGE "Seleccione una entidad."
            ELSE
                LET g_entidad = v_entidad
                LET v_acepto = TRUE
                EXIT DIALOG
            END IF
        ON ACTION btn_salir
            EXIT DIALOG
    END DIALOG

    CLOSE FORM f_ent

    IF NOT v_acepto THEN
        LET g_entidad = NULL
    END IF
END FUNCTION

FUNCTION pantalla_plantilla()
    DEFINE v_abrir     BOOLEAN
    DEFINE v_plantilla STRING

    LET v_abrir = FALSE

    OPEN FORM f_pla FROM "seleccion_plantilla"
    DISPLAY FORM f_pla

    DIALOG ATTRIBUTES(UNBUFFERED)
        INPUT v_plantilla FROM FORMONLY.plantilla
        END INPUT
        ON ACTION btn_abrir
            IF v_plantilla IS NULL THEN
                MESSAGE "Seleccione una plantilla."
            ELSE
                LET g_plantilla = v_plantilla
                LET v_abrir = TRUE
                EXIT DIALOG
            END IF
        ON ACTION btn_salir
            LET g_entidad = NULL
            EXIT DIALOG
    END DIALOG

    CLOSE FORM f_pla

    IF v_abrir THEN
        CALL abrir_plantilla()
    END IF
END FUNCTION

FUNCTION abrir_plantilla()
    LET g_codigo  = codigo_plantilla(g_plantilla)
    LET g_pagina  = 1
    LET g_paginas = 1
    LET g_filas   = 0

    IF g_codigo = "F-014" THEN
        CALL abrir_f014()
    ELSE
        IF g_codigo = "F-025" THEN
            CALL abrir_f025()
        END IF
    END IF
END FUNCTION

FUNCTION refrescar_pagina()
    LET g_pagina_txt = SFMT("Pagina %1 de %2", g_pagina, g_paginas)
END FUNCTION

FUNCTION abrir_f014()
    DEFINE v_salir BOOLEAN

    LET v_salir = FALSE
    CALL refrescar_pagina()

    WHILE NOT v_salir
        OPEN FORM f_dat FROM "plantilla_f014"
        DISPLAY FORM f_dat

        DIALOG ATTRIBUTES(UNBUFFERED)
            DISPLAY ARRAY g_f014 TO sr_datos.*
            END DISPLAY
            INPUT g_pagina_txt FROM FORMONLY.pagina
            END INPUT
            ON ACTION btn_importar
                CALL importar_f014()
                EXIT DIALOG
            ON ACTION btn_exportar
                CALL exportar_datos()
            ON ACTION btn_primero
                LET g_pagina = 1
                CALL refrescar_pagina()
            ON ACTION btn_anterior
                IF g_pagina > 1 THEN
                    LET g_pagina = g_pagina - 1
                END IF
                CALL refrescar_pagina()
            ON ACTION btn_siguiente
                IF g_pagina < g_paginas THEN
                    LET g_pagina = g_pagina + 1
                END IF
                CALL refrescar_pagina()
            ON ACTION btn_ultimo
                LET g_pagina = g_paginas
                CALL refrescar_pagina()
            ON ACTION btn_salir
                LET v_salir = TRUE
                EXIT DIALOG
        END DIALOG

        CLOSE FORM f_dat
    END WHILE
END FUNCTION

FUNCTION abrir_f025()
    DEFINE v_salir BOOLEAN

    LET v_salir = FALSE
    CALL refrescar_pagina()

    WHILE NOT v_salir
        OPEN FORM f_dat FROM "plantilla_f025"
        DISPLAY FORM f_dat
        DISPLAY g_f025_ciudad TO FORMONLY.d_ciudad
        DISPLAY g_f025_fecha TO FORMONLY.d_fecha
        DISPLAY g_f025_entidad_sol TO FORMONLY.d_entidad_sol
        DISPLAY g_f025_nombre_fun TO FORMONLY.d_nombre_fun
        DISPLAY g_f025_cargo TO FORMONLY.d_cargo
        DISPLAY g_f025_dependencia TO FORMONLY.d_dependencia

        DIALOG ATTRIBUTES(UNBUFFERED)
            DISPLAY ARRAY g_f025 TO sr_detalle.*
            END DISPLAY
            INPUT g_pagina_txt FROM FORMONLY.pagina
            END INPUT
            ON ACTION btn_importar
                CALL importar_f025()
                EXIT DIALOG
            ON ACTION btn_exportar
                CALL exportar_datos()
            ON ACTION btn_primero
                LET g_pagina = 1
                CALL refrescar_pagina()
            ON ACTION btn_anterior
                IF g_pagina > 1 THEN
                    LET g_pagina = g_pagina - 1
                END IF
                CALL refrescar_pagina()
            ON ACTION btn_siguiente
                IF g_pagina < g_paginas THEN
                    LET g_pagina = g_pagina + 1
                END IF
                CALL refrescar_pagina()
            ON ACTION btn_ultimo
                LET g_pagina = g_paginas
                CALL refrescar_pagina()
            ON ACTION btn_salir
                LET v_salir = TRUE
                EXIT DIALOG
        END DIALOG

        CLOSE FORM f_dat
    END WHILE
END FUNCTION

FUNCTION codigo_plantilla(p_plantilla STRING) RETURNS STRING
    DEFINE v_txt STRING

    LET v_txt = NVL(p_plantilla, "")
    IF v_txt MATCHES "*F-014*" THEN
        RETURN "F-014"
    END IF
    IF v_txt MATCHES "*F-025*" THEN
        RETURN "F-025"
    END IF
    RETURN NULL
END FUNCTION

FUNCTION importar_f014()
    DEFINE v_csv STRING

    CALL log_info("Importar F-014: inicio")
    LET v_csv = transformar_xlsm("CSV", dir_datos("IMPORTAR", "CSV"))
    IF v_csv IS NULL THEN
        CALL log_error("Importar F-014: no se genero el CSV")
        RETURN
    END IF

    CALL g_f014.clear()
    CALL leer_csv_f014(v_csv)
    LET g_filas = g_f014.getLength()
    DISPLAY "G_FILAS_CSV:",g_filas
    CALL recalcular_paginas()
    CALL log_info(SFMT("Importar F-014: %1 registros", g_filas))
    MESSAGE SFMT("Importados %1 registros.", g_filas)
END FUNCTION

FUNCTION importar_f025()
    DEFINE v_csv STRING

    CALL log_info("Importar F-025: inicio")
    LET v_csv = transformar_xlsm("CSV", dir_datos("IMPORTAR", "CSV"))
    IF v_csv IS NULL THEN
        CALL log_error("Importar F-025: no se genero el CSV")
        RETURN
    END IF

    CALL g_f025.clear()
    CALL leer_csv_f025(v_csv)
    LET g_filas = g_f025.getLength()
    CALL recalcular_paginas()
    CALL log_info(SFMT("Importar F-025: %1 registros", g_filas))
    MESSAGE SFMT("Importados %1 registros.", g_filas)
END FUNCTION

FUNCTION exportar_datos()
    DEFINE v_fmt STRING
    DEFINE v_out STRING

    CALL log_info("Exportar: elegir formato")
    LET v_fmt = seleccionar_formato()
    IF v_fmt IS NULL THEN
        CALL log_info("Exportar: cancelado")
        RETURN
    END IF

    CALL log_info("Exportar: formato " || v_fmt)
    LET v_out = transformar_xlsm(v_fmt, dir_datos("EXPORTAR", v_fmt))
    IF v_out IS NOT NULL THEN
        CALL log_info("Exportar: generado " || v_out)
        MESSAGE "Generado: " || v_out
    ELSE
        CALL log_error("Exportar: no se genero el archivo " || v_fmt)
    END IF
END FUNCTION

FUNCTION seleccionar_formato() RETURNS STRING
    DEFINE v_acepto  BOOLEAN
    DEFINE v_formato STRING

    LET v_acepto = FALSE
    LET v_formato = "XML"

    OPEN FORM f_fmt FROM "seleccion_formato"
    DISPLAY FORM f_fmt

    DIALOG ATTRIBUTES(UNBUFFERED)
        INPUT v_formato FROM FORMONLY.formato
        END INPUT
        ON ACTION btn_aceptar
            IF v_formato IS NULL THEN
                MESSAGE "Seleccione un formato."
            ELSE
                LET v_acepto = TRUE
                EXIT DIALOG
            END IF
        ON ACTION btn_salir
            EXIT DIALOG
    END DIALOG

    CLOSE FORM f_fmt

    IF v_acepto THEN
        RETURN v_formato
    END IF
    RETURN NULL
END FUNCTION

FUNCTION leer_csv_f014(p_csv STRING)

    DEFINE ch           base.Channel
    DEFINE tk           base.StringTokenizer
    DEFINE v_lin        STRING
    DEFINE v_campos     DYNAMIC ARRAY OF STRING
    DEFINE v_datos      BOOLEAN
    DEFINE v_idx        INTEGER
    DEFINE v_columnas   INTEGER

    LET v_datos = FALSE

    LET ch = base.Channel.create()
    CALL ch.openFile(p_csv, "r")

    DISPLAY "ARCHIVO CSV: ", p_csv

    WHILE TRUE

        LET v_lin = ch.readLine()

        IF v_lin IS NULL THEN
            EXIT WHILE
        END IF

        DISPLAY "LINEA LEIDA:[", v_lin, "]"

        IF NOT v_datos THEN

            IF v_lin MATCHES "FECHA SOLICITUD*" THEN

                DISPLAY "CABECERA ENCONTRADA"

                LET v_datos = TRUE

                CALL v_campos.clear()

                LET tk = base.StringTokenizer.createExt(
                    v_lin,
                    ";",
                    "\\",
                    TRUE
                )

                WHILE tk.hasMoreTokens()
                    LET v_campos[v_campos.getLength()+1] = tk.nextToken()
                END WHILE

                LET v_columnas = v_campos.getLength()

                DISPLAY "COLUMNAS CABECERA: ", v_columnas

            END IF

        ELSE

            CALL v_campos.clear()

            LET tk = base.StringTokenizer.createExt(
                v_lin,
                ";",
                "\\",
                TRUE
            )

            WHILE tk.hasMoreTokens()
                LET v_campos[v_campos.getLength()+1] = tk.nextToken()
            END WHILE

            -- Normalizar cantidad de columnas

            WHILE v_campos.getLength() > v_columnas
                CALL v_campos.deleteElement(
                    v_campos.getLength()
                )
            END WHILE

            WHILE v_campos.getLength() < v_columnas
                LET v_campos[v_campos.getLength()+1] = ""
            END WHILE

            DISPLAY "COLUMNAS DATOS: ", v_campos.getLength()

            DISPLAY "F01=", v_campos[1]
            DISPLAY "F02=", v_campos[2]
            DISPLAY "F03=", v_campos[3]

            IF v_campos.getLength() = v_columnas THEN

                LET v_idx = g_f014.getLength() + 1

                DISPLAY "INSERTANDO REGISTRO: ", v_idx

                LET g_f014[v_idx].f01 = v_campos[1]
                LET g_f014[v_idx].f02 = v_campos[2]
                LET g_f014[v_idx].f03 = v_campos[3]
                LET g_f014[v_idx].f04 = v_campos[4]
                LET g_f014[v_idx].f05 = v_campos[5]
                LET g_f014[v_idx].f06 = v_campos[6]
                LET g_f014[v_idx].f07 = v_campos[7]
                LET g_f014[v_idx].f08 = v_campos[8]
                LET g_f014[v_idx].f09 = v_campos[9]
                LET g_f014[v_idx].f10 = v_campos[10]
                LET g_f014[v_idx].f11 = v_campos[11]
                LET g_f014[v_idx].f12 = v_campos[12]
                LET g_f014[v_idx].f13 = v_campos[13]
                LET g_f014[v_idx].f14 = v_campos[14]
                LET g_f014[v_idx].f15 = v_campos[15]
                LET g_f014[v_idx].f16 = v_campos[16]
                LET g_f014[v_idx].f17 = v_campos[17]
                LET g_f014[v_idx].f18 = v_campos[18]
                LET g_f014[v_idx].f19 = v_campos[19]
                LET g_f014[v_idx].f20 = v_campos[20]
                LET g_f014[v_idx].f21 = v_campos[21]
                LET g_f014[v_idx].f22 = v_campos[22]
                LET g_f014[v_idx].f23 = v_campos[23]
                LET g_f014[v_idx].f24 = v_campos[24]
                LET g_f014[v_idx].f25 = v_campos[25]
                LET g_f014[v_idx].f26 = v_campos[26]

            ELSE

                DISPLAY "ERROR: CANTIDAD DE COLUMNAS INVALIDA"
                DISPLAY v_lin

            END IF

        END IF

    END WHILE

    CALL ch.close()

    DISPLAY "TOTAL REGISTROS CARGADOS: ", g_f014.getLength()

END FUNCTION

FUNCTION leer_csv_f025(p_csv STRING)

    DEFINE ch          base.Channel
    DEFINE tk          base.StringTokenizer
    DEFINE v_lin       STRING
    DEFINE v_campos    DYNAMIC ARRAY OF STRING
    DEFINE v_datos     BOOLEAN
    DEFINE v_idx       INTEGER
    DEFINE v_k         INTEGER
    DEFINE v_tot       INTEGER
    DEFINE v_base      INTEGER
    DEFINE v_columnas  INTEGER

    LET v_datos = FALSE
    LET v_base = 1
    LET v_columnas = 0

    LET g_f025_ciudad = ""
    LET g_f025_fecha = ""
    LET g_f025_entidad_sol = ""
    LET g_f025_nombre_fun = ""
    LET g_f025_cargo = ""
    LET g_f025_dependencia = ""

    LET ch = base.Channel.create()
    CALL ch.openFile(p_csv, "r")

    DISPLAY "ARCHIVO CSV: ", p_csv

    WHILE TRUE

        LET v_lin = ch.readLine()

        IF v_lin IS NULL THEN
            EXIT WHILE
        END IF

        DISPLAY "LINEA:[", v_lin, "]"

        IF NOT v_datos THEN

            CALL v_campos.clear()

            LET tk = base.StringTokenizer.createExt(
                v_lin,
                ";",
                "\\",
                TRUE
            )

            WHILE tk.hasMoreTokens()
                LET v_campos[v_campos.getLength() + 1] = tk.nextToken()
            END WHILE

            IF v_lin MATCHES "*TIPO DE IDENTIFICACION EMPRESA*" THEN

                DISPLAY "CABECERA F025 ENCONTRADA"

                LET v_datos = TRUE

                LET v_columnas = v_campos.getLength()

                DISPLAY "COLUMNAS CABECERA=", v_columnas

                FOR v_k = 1 TO v_columnas

                    IF v_campos[v_k]
                        MATCHES "*TIPO DE IDENTIFICACION EMPRESA*" THEN

                        LET v_base = v_k

                        DISPLAY "V_BASE=", v_base

                    END IF

                END FOR

            ELSE

                LET v_tot = v_campos.getLength()

                FOR v_k = 1 TO v_tot - 1

                    IF v_campos[v_k] = "CIUDAD" THEN
                        LET g_f025_ciudad = v_campos[v_k + 1]
                    END IF

                    IF v_campos[v_k] = "FECHA" THEN
                        LET g_f025_fecha = v_campos[v_k + 1]
                    END IF

                    IF v_campos[v_k] = "ENTIDAD SOLICITANTE" THEN
                        LET g_f025_entidad_sol = v_campos[v_k + 1]
                    END IF

                    IF v_campos[v_k] = "NOMBRE FUNCIONARIO" THEN
                        LET g_f025_nombre_fun = v_campos[v_k + 1]
                    END IF

                    IF v_campos[v_k] = "CARGO" THEN
                        LET g_f025_cargo = v_campos[v_k + 1]
                    END IF

                    IF v_campos[v_k] = "DEPENDENCIA" THEN
                        LET g_f025_dependencia = v_campos[v_k + 1]
                    END IF

                END FOR

            END IF

        ELSE

            CALL v_campos.clear()

            LET tk = base.StringTokenizer.createExt(
                v_lin,
                ";",
                "\\",
                TRUE
            )

            WHILE tk.hasMoreTokens()
                LET v_campos[v_campos.getLength() + 1] = tk.nextToken()
            END WHILE

            -- Normalizar columnas

            WHILE v_campos.getLength() > v_columnas
                CALL v_campos.deleteElement(
                    v_campos.getLength()
                )
            END WHILE

            WHILE v_campos.getLength() < v_columnas
                LET v_campos[v_campos.getLength() + 1] = ""
            END WHILE

            DISPLAY "COLUMNAS DATOS=", v_campos.getLength()
            DISPLAY "BASE=", v_base
            DISPLAY "T01=", v_campos[v_base]
            DISPLAY "T05=", v_campos[v_base + 4]

            --IF v_campos[v_base] <> ""
            --OR v_campos[v_base + 4] <> "" THEN
                DISPLAY "VALIDANDO REGISTRO"
                
                LET v_idx = g_f025.getLength() + 1

                DISPLAY "INSERTANDO F025=", v_idx

                LET g_f025[v_idx].t01 = v_campos[v_base]
                LET g_f025[v_idx].t02 = v_campos[v_base + 1]
                LET g_f025[v_idx].t03 = v_campos[v_base + 2]
                LET g_f025[v_idx].t04 = v_campos[v_base + 3]
                LET g_f025[v_idx].t05 = v_campos[v_base + 4]
                LET g_f025[v_idx].t06 = v_campos[v_base + 5]
                LET g_f025[v_idx].t07 = v_campos[v_base + 6]
                LET g_f025[v_idx].t08 = v_campos[v_base + 7]
                LET g_f025[v_idx].t09 = v_campos[v_base + 8]

            --END IF

        END IF

    END WHILE

    CALL ch.close()

    DISPLAY "TOTAL F025=", g_f025.getLength()

END FUNCTION


FUNCTION recalcular_paginas()
    IF g_filas < 1 THEN
        LET g_paginas = 1
    ELSE
        LET g_paginas = (g_filas + 9 - ((g_filas + 9) MOD 10)) / 10
    END IF
    LET g_pagina = 1
    CALL refrescar_pagina()
END FUNCTION

FUNCTION transformar_xlsm(p_formato STRING, p_dir_salida STRING) RETURNS STRING
    DEFINE v_jar STRING
    DEFINE v_dir STRING
    DEFINE v_in  STRING
    DEFINE v_out STRING

    LET v_jar = ruta_jar(p_formato)
    IF v_jar IS NULL THEN
        CALL log_error("Formato no soportado: " || p_formato)
        MESSAGE "Formato no soportado: " || p_formato
        RETURN NULL
    END IF
    IF NOT os.Path.exists(v_jar) THEN
        CALL log_error("No se encontro el convertidor: " || v_jar)
        ERROR "No se encontro el convertidor: " || v_jar
        RETURN NULL
    END IF

    LET v_dir = dir_datos("IMPORTAR", "EXCEL")
    LET v_in = primer_archivo(v_dir, "*" || g_codigo || "*.xlsm")
    IF v_in IS NULL THEN
        LET v_dir = os.Path.join(os.Path.dirName(v_dir), "XLS_XLSX")
        LET v_in = primer_archivo(v_dir, "*" || g_codigo || "*.xlsx")
    END IF
    IF v_in IS NULL THEN
        CALL log_error("No hay XLSM/XLSX de entrada en " || v_dir)
        MESSAGE "No hay XLSM/XLSX de entrada en " || v_dir
        RETURN NULL
    END IF

    CALL crear_dir(p_dir_salida)
    LET v_out = os.Path.join(p_dir_salida, os.Path.baseName(os.Path.rootName(v_in)) || extension_formato(p_formato))
    CALL log_info("Convertir " || v_in || " -> " || v_out)

    IF NOT ejecutar_comando(comando_java(v_jar, v_in, v_out)) THEN
        CALL log_error("Fallo la conversion a " || v_out)
        RETURN NULL
    END IF

    IF NOT os.Path.exists(v_out) THEN
        CALL log_error("No se creo el archivo de salida: " || v_out)
        MESSAGE "No se creo el archivo de salida: " || v_out
        RETURN NULL
    END IF
    CALL log_info("Creado: " || v_out)
    RETURN v_out
END FUNCTION

FUNCTION extension_formato(p_formato STRING) RETURNS STRING
    IF p_formato = "XML" THEN
        RETURN ".xml"
    END IF
    IF p_formato = "CSV" THEN
        RETURN ".csv"
    END IF
    IF p_formato = "HTML" THEN
        RETURN ".html"
    END IF
    IF p_formato = "PDF" THEN
        RETURN ".pdf"
    END IF
    RETURN ""
END FUNCTION

FUNCTION comando_java(p_jar STRING, p_entrada STRING, p_salida STRING) RETURNS STRING
    DEFINE v_q STRING

    LET v_q = '"'
    RETURN "java -jar " || v_q || p_jar || v_q || " " || v_q || p_entrada || v_q || " " || v_q || p_salida || v_q || " 2>&1; echo __GENERO_EXIT:$?"
END FUNCTION

FUNCTION ejecutar_comando(p_cmd STRING) RETURNS BOOLEAN
    DEFINE ch    base.Channel
    DEFINE v_lin STRING
    DEFINE v_out STRING
    DEFINE v_exit STRING

    LET v_out = ""
    LET v_exit = NULL
    LET ch = base.Channel.create()
    CALL ch.openPipe(p_cmd, "r")
    WHILE TRUE
        LET v_lin = ch.readLine()
        IF v_lin IS NULL THEN
            EXIT WHILE
        END IF
        IF v_lin MATCHES "*__GENERO_EXIT:*" THEN
            LET v_exit = v_lin
        ELSE
            LET v_out = v_out || v_lin || "\n"
        END IF
    END WHILE
    CALL ch.close()

    IF v_exit IS NULL OR NOT (v_exit MATCHES "*__GENERO_EXIT:0*") THEN
        CALL log_error("El comando termino con error: " || p_cmd)
        IF v_out IS NOT NULL AND v_out <> "" THEN
            CALL log_error("Salida del comando: " || v_out)
            ERROR v_out
        END IF
        RETURN FALSE
    END IF
    RETURN TRUE
END FUNCTION

FUNCTION ruta_jar(p_formato STRING) RETURNS STRING
    DEFINE v_base STRING

    LET v_base = os.Path.join(raiz_proyecto(), "convertidores")
    IF p_formato = "XML" THEN
        RETURN os.Path.join(os.Path.join(v_base, "01-xlsm-a-xml2003"), "convertidor-xlsm-xml2003.jar")
    END IF
    IF p_formato = "CSV" THEN
        RETURN os.Path.join(os.Path.join(v_base, "02-xlsm-a-csv"), "convertidor-xlsm-csv.jar")
    END IF
    IF p_formato = "HTML" THEN
        RETURN os.Path.join(os.Path.join(v_base, "03-xlsm-a-html"), "convertidor-xlsm-html.jar")
    END IF
    IF p_formato = "PDF" THEN
        RETURN os.Path.join(os.Path.join(v_base, "04-xlsm-a-pdf"), "convertidor-xlsm-pdf.jar")
    END IF
    RETURN NULL
END FUNCTION

FUNCTION raiz_proyecto() RETURNS STRING
    IF os.Path.baseName(os.Path.pwd()) = "genero" THEN
        RETURN os.Path.dirName(os.Path.pwd())
    END IF
    RETURN os.Path.pwd()
END FUNCTION

FUNCTION dir_datos(p_carpeta STRING, p_formato STRING) RETURNS STRING
    DEFINE v_dir STRING

    IF p_carpeta = "IMPORTAR" AND p_formato = "EXCEL" THEN
        RETURN os.Path.join(os.Path.join(os.Path.join(raiz_proyecto(), "data_importada"), "EXCEL"), "XLSM")
    END IF

    LET v_dir = os.Path.join(os.Path.join(raiz_proyecto(), "genero"), "datos")
    RETURN os.Path.join(os.Path.join(v_dir, p_carpeta), p_formato)
END FUNCTION

FUNCTION primer_archivo(p_dir STRING, p_patron STRING) RETURNS STRING
    DEFINE v_ruta  STRING

    IF p_patron MATCHES "*.xlsx" THEN
        LET v_ruta = os.Path.join(p_dir, "ENTRADA OPC-VS-" || g_codigo || ".xlsx")
    ELSE
        LET v_ruta = os.Path.join(p_dir, "ENTRADA OPC-VS-" || g_codigo || ".xlsm")
    END IF
    IF NOT os.Path.exists(v_ruta) THEN
        RETURN NULL
    END IF
    RETURN v_ruta
END FUNCTION

FUNCTION preparar_carpetas()
    CALL crear_dir(dir_datos("IMPORTAR", "EXCEL"))
    CALL crear_dir(dir_datos("IMPORTAR", "CSV"))
    CALL crear_dir(dir_datos("EXPORTAR", "XML"))
    CALL crear_dir(dir_datos("EXPORTAR", "CSV"))
    CALL crear_dir(dir_datos("EXPORTAR", "HTML"))
    CALL crear_dir(dir_datos("EXPORTAR", "PDF"))
END FUNCTION

FUNCTION crear_dir(p_dir STRING)
    DEFINE v_result INTEGER
    DEFINE v_cmd STRING

    IF os.Path.exists(p_dir) THEN
        RETURN
    END IF

    LET v_cmd = "mkdir -p """ || p_dir || """"
    RUN v_cmd RETURNING v_result
    IF v_result <> 0 THEN
        CALL log_error("No se pudo crear el directorio: " || p_dir)
        ERROR "No se pudo crear el directorio: " || p_dir
    END IF
END FUNCTION

FUNCTION ruta_log() RETURNS STRING
    DEFINE v_dir STRING

    LET v_dir = os.Path.join(os.Path.join(raiz_proyecto(), "genero"), "datos")
    RETURN os.Path.join(v_dir, "log.txt")
END FUNCTION

FUNCTION escribir_log(p_msg STRING)
    DEFINE ch      base.Channel
    DEFINE v_lin   STRING
    DEFINE v_i     INTEGER
    DEFINE v_lineas DYNAMIC ARRAY OF STRING

    CALL crear_dir(os.Path.dirName(ruta_log()))

    IF os.Path.exists(ruta_log()) THEN
        LET ch = base.Channel.create()
        CALL ch.openFile(ruta_log(), "r")
        WHILE TRUE
            LET v_lin = ch.readLine()
            IF v_lin IS NULL THEN
                EXIT WHILE
            END IF
            LET v_lineas[v_lineas.getLength() + 1] = v_lin
        END WHILE
        CALL ch.close()
    END IF

    LET ch = base.Channel.create()
    CALL ch.openFile(ruta_log(), "w")
    FOR v_i = 1 TO v_lineas.getLength()
        CALL ch.writeLine(v_lineas[v_i])
    END FOR
    CALL ch.writeLine(p_msg)
    CALL ch.close()
END FUNCTION

FUNCTION log_info(p_msg STRING)
    CALL escribir_log("INFO  " || p_msg)
END FUNCTION

FUNCTION log_error(p_msg STRING)
    CALL escribir_log("ERROR " || p_msg)
END FUNCTION
