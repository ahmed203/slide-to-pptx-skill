#!/bin/sh
# bundle the three engine files into one script for jsDelivr / local use
cd "$(dirname "$0")" && cat engine/splitter.js engine/export-pptx.js engine/app.js > dist/slide-splitter.js && wc -c dist/slide-splitter.js
