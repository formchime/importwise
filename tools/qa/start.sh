#!/bin/bash
# Real Obsidian desktop (Xvfb + CDP) on a fresh vault with the current build. usage: start.sh [vaultdir]
V=${1:-/tmp/importwise-vault}; Q=/workspace/importwise
APP=/workspace/obsidian-pipeline/docx-export/.obsidian-app/squashfs-root
mkdir -p $V/.obsidian/plugins/importwise
cp $Q/main.js $Q/manifest.json $Q/styles.css $V/.obsidian/plugins/importwise/
[ -f $V/.obsidian/community-plugins.json ] || echo '["importwise"]' > $V/.obsidian/community-plugins.json
cp $Q/test/fixtures/*.docx $V/ 2>/dev/null
PROF=/tmp/importwise-profile; rm -rf $PROF; mkdir -p $PROF
echo "{\"vaults\":{\"iwqa000000000001\":{\"path\":\"$V\",\"ts\":1761000000000,\"open\":true}},\"updateDisabled\":true}" > $PROF/obsidian.json
echo '{"x":0,"y":0,"width":1280,"height":900,"isMaximized":false,"devTools":false,"zoom":0}' > $PROF/iwqa000000000001.json
Xvfb :184 -screen 0 1280x900x24 -nolisten tcp >/dev/null 2>&1 & echo $! > /tmp/importwise-xvfb.pid; sleep 1
DISPLAY=:184 setsid $APP/obsidian --no-sandbox --remote-debugging-port=9484 --user-data-dir=$PROF > /tmp/importwise-obsidian.log 2>&1 & echo $! > /tmp/importwise-obs.pid
for i in $(seq 1 90); do curl -s localhost:9484/json | grep -q app:// && break; sleep 1; done; sleep 5; echo started
