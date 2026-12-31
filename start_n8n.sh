#!/bin/bash

# Stop if a required command fails
set -e

# n8n is installed separately (see the n8n part of the README)
if ! command -v n8n >/dev/null 2>&1; then
    echo "n8n is not installed. Install it with: npm install -g n8n"
    exit 1
fi

# Accept connections only from this computer, not from the Wi-Fi network
export N8N_LISTEN_ADDRESS=127.0.0.1

# Let browsers such as Safari log in over plain http://localhost.
# Safe here because the login cookie never leaves this computer.
export N8N_SECURE_COOKIE=false

# Start n8n at http://localhost:5678 (press Ctrl+C to stop)
n8n
