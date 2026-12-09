#!/usr/bin/env bash
set -euo pipefail
GRAAL_HOME="${GRAAL_HOME:-${GRAALVM_HOME:-$HOME/.sdkman/candidates/java/current}}"
if [[ "${RUNNER_OS:-}" == "Windows" && "$GRAAL_HOME" == *:* ]]; then GRAAL_HOME="$(cygpath -u "$GRAAL_HOME")"; fi
RUNTIME_JAR="${ZPE_RUNTIME_JAR:-}"
BUILDER_CP="${ZPE_BUILDER_CP:-$RUNTIME_JAR}"
DEPENDENCY_DIR="${ZPE_DEPENDENCY_DIR:-build/native-dependencies}"
BUILD_DIR="${BUILD_DIR:-build/native-generic}"
if [[ -z "$RUNTIME_JAR" || ! -f "$RUNTIME_JAR" ]]; then printf 'Set ZPE_RUNTIME_JAR to the ZPE runtime JAR containing the generic plugin SDK.\n' >&2; exit 1; fi
mkdir -p "$BUILD_DIR/classes/META-INF" "$BUILD_DIR/fat"
SEP=":"; [[ "${RUNNER_OS:-}" == "Windows" ]] && SEP=";"
CP="$RUNTIME_JAR"; for dependency in "$DEPENDENCY_DIR"/*.jar; do CP="$CP$SEP$dependency"; done
"$GRAAL_HOME/bin/javac" --release 11 -cp "$CP" -d "$BUILD_DIR/classes" src/XlsxSdkPlugin.java
cp META-INF/zpe-native-plugin.properties "$BUILD_DIR/classes/META-INF/"
for dependency in "$DEPENDENCY_DIR"/*.jar; do unzip -q -o "$dependency" -d "$BUILD_DIR/fat"; done
cp -R "$BUILD_DIR/classes/." "$BUILD_DIR/fat/"
jar cf "$BUILD_DIR/zpe.lib.xlsx.jar" -C "$BUILD_DIR/fat" .
java -cp "$BUILDER_CP" jamiebalfour.zpe.core.plugins.ZPEPluginNativeBuilder "$BUILD_DIR/zpe.lib.xlsx.jar" "$GRAAL_HOME"
