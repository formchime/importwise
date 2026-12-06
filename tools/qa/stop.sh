#!/bin/bash
pkill -f "remote-debugging-port=9484"; sleep 2; kill $(cat /tmp/importwise-xvfb.pid) 2>/dev/null; echo stopped
