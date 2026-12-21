#!/bin/bash
WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
mkdir -p "$WEF_DIR"
# 清理历史残留插件与重复清单
rm -f "$WEF_DIR/f1c3a9d2-7b64-4e2a-9c1e-3d5a8b2f6c01.manifest.xml"
rm -f "$WEF_DIR/manifest.xml"
rm -f "$WEF_DIR/kimi-in-word.manifest.xml"
rm -f "$WEF_DIR/joozo-ai-word.manifest.xml"

cp -f "$(pwd)/manifest.xml" "$WEF_DIR/joozo-ai-word.manifest.xml"
echo "已成功将 manifest.xml 复制到: $WEF_DIR/joozo-ai-word.manifest.xml"
ls -la "$WEF_DIR"
