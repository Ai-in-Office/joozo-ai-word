#!/bin/bash
WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
mkdir -p "$WEF_DIR"
cp -f "$(pwd)/manifest.xml" "$WEF_DIR/kimi-in-word.manifest.xml"
echo "已成功将 manifest.xml 复制到: $WEF_DIR/kimi-in-word.manifest.xml"
ls -la "$WEF_DIR"
