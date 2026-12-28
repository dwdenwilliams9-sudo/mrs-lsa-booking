#!/bin/sh
# Rebuilds the server script after a change to core.js or apps-script/_head.gs
cd "$(dirname "$0")" && cat apps-script/_head.gs core.js > apps-script/Code.gs && echo "apps-script/Code.gs rebuilt"
