#!/usr/bin/env bash
set -euo pipefail
DESTINATION="${1:-build/native-dependencies}"
mkdir -p "$DESTINATION"
base="https://repo.maven.apache.org/maven2"
download(){
  local url="$1" file="$2"
  curl -fsSL --retry 8 --retry-all-errors --retry-delay 5 \
    "$url" -o "$DESTINATION/$file"
}
download "$base/org/apache/poi/poi/5.4.1/poi-5.4.1.jar" poi-5.4.1.jar
download "$base/org/apache/poi/poi-ooxml/5.4.1/poi-ooxml-5.4.1.jar" poi-ooxml-5.4.1.jar
download "$base/org/apache/poi/poi-ooxml-full/5.4.1/poi-ooxml-full-5.4.1.jar" poi-ooxml-full-5.4.1.jar
download "$base/org/apache/xmlbeans/xmlbeans/5.3.0/xmlbeans-5.3.0.jar" xmlbeans-5.3.0.jar
download "$base/commons-io/commons-io/2.19.0/commons-io-2.19.0.jar" commons-io-2.19.0.jar
download "$base/org/apache/commons/commons-compress/1.27.0/commons-compress-1.27.0.jar" commons-compress-1.27.0.jar
download "$base/org/apache/commons/commons-collections4/4.4/commons-collections4-4.4.jar" commons-collections4-4.4.jar
download "$base/com/github/virtuald/curvesapi/1.08/curvesapi-1.08.jar" curvesapi-1.08.jar
download "$base/org/apache/logging/log4j/log4j-api/2.24.3/log4j-api-2.24.3.jar" log4j-api-2.24.3.jar
