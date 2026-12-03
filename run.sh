#!/usr/bin/env sh
# Compile and start the NorthStar AI Governance Dashboard (needs Java 17+)
cd "$(dirname "$0")"
rm -rf out && javac --release 17 -d out src/northstar/*.java || exit 1
echo "Open http://localhost:8080 in your browser (Ctrl+C to stop)"
java -cp out northstar.App data/NorthStar_Mock_Data.xlsx 8080
