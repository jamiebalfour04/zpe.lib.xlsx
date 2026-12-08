#!/usr/bin/env bash
set -euo pipefail
GRAAL_HOME="${GRAAL_HOME:-${GRAALVM_HOME:-$HOME/.sdkman/candidates/java/current}}"
JARS="${ZPE_DEPENDENCY_DIR:-$HOME/Sync/Programs/JARs}"
BUILD_DIR="${BUILD_DIR:-build/native}"
PLATFORM="$(uname -s)"
if [[ "$PLATFORM" == MINGW* || "$PLATFORM" == MSYS* || "$PLATFORM" == CYGWIN* ]]; then GRAAL_HOME="$(cygpath -u "$GRAAL_HOME")"; JAVAC="${JAVAC:-$GRAAL_HOME/bin/javac.exe}"; NATIVE_IMAGE="${NATIVE_IMAGE:-$GRAAL_HOME/bin/native-image.cmd}"; CP_SEPARATOR=';'; else JAVAC="${JAVAC:-$GRAAL_HOME/bin/javac}"; NATIVE_IMAGE="${NATIVE_IMAGE:-$GRAAL_HOME/bin/native-image}"; CP_SEPARATOR=':'; fi
if [ ! -f "$NATIVE_IMAGE" ] && command -v native-image >/dev/null 2>&1; then NATIVE_IMAGE="$(command -v native-image)"; JAVAC="$(command -v javac)"; fi
if [ ! -f "$NATIVE_IMAGE" ]; then echo "GraalVM native-image was not found. Set GRAAL_HOME or GRAALVM_HOME." >&2; exit 1; fi
DEPENDENCIES=(poi-5.4.1.jar poi-ooxml-5.4.1.jar poi-ooxml-full-5.4.1.jar xmlbeans-5.3.0.jar commons-io-2.19.0.jar commons-compress-1.27.1.jar commons-collections4-4.4.jar curvesapi-1.08.jar log4j-api-2.24.3.jar)
CP="$BUILD_DIR/classes"; for dependency in "${DEPENDENCIES[@]}"; do [ -f "$JARS/$dependency" ] || { echo "Missing dependency: $JARS/$dependency" >&2; exit 1; }; CP="$CP$CP_SEPARATOR$JARS/$dependency"; done
mkdir -p "$BUILD_DIR/classes"; "$JAVAC" -cp "$CP" -d "$BUILD_DIR/classes" native-src/XlsxNativePlugin.java
"$NATIVE_IMAGE" --shared --no-fallback --enable-native-access=ALL-UNNAMED -cp "$CP" -H:+UnlockExperimentalVMOptions -H:+AddAllCharsets -H:Path="$BUILD_DIR" -H:Name=zpe.lib.xlsx -H:IncludeResources='.*[.]xsb' -H:IncludeResources='.*[.]xml' -H:IncludeResources='.*[.]properties' -H:IncludeResources='META-INF/services/.*' -H:-UnlockExperimentalVMOptions XlsxNativePlugin
case "$PLATFORM" in Darwin) [ -f "$BUILD_DIR/libzpe.lib.xlsx.dylib" ] && mv "$BUILD_DIR/libzpe.lib.xlsx.dylib" "$BUILD_DIR/zpe.lib.xlsx.dylib"; OUTPUT="$BUILD_DIR/zpe.lib.xlsx.dylib";; Linux) [ -f "$BUILD_DIR/libzpe.lib.xlsx.so" ] && mv "$BUILD_DIR/libzpe.lib.xlsx.so" "$BUILD_DIR/zpe.lib.xlsx.so"; OUTPUT="$BUILD_DIR/zpe.lib.xlsx.so";; *) OUTPUT="$BUILD_DIR/zpe.lib.xlsx.dll";; esac
[ -f "$OUTPUT" ] || { echo "Native plugin was not produced at $OUTPUT" >&2; exit 1; }; echo "Built $OUTPUT"
