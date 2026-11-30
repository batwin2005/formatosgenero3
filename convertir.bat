@echo off
REM Ejecuta las conversiones OPC-VS en Windows.
REM Requiere Java 8+ en PATH o JAVA_HOME.
python "%~dp0convertir.py" %*
