#!/usr/bin/env bash
# Ejecuta las conversiones OPC-VS en Linux/macOS.
# Requiere Java 8+ en PATH o JAVA_HOME, y python3.
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
exec python3 "$SCRIPT_DIR/convertir.py" "$@"
