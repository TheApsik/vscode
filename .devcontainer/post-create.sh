#!/bin/sh

# Install the pnpm version that the `packageManager` field of package.json pins
npm install -g "pnpm@$(node -p "require('./package.json').packageManager.split('+')[0].split('@')[1]")"
pnpm install
pnpm run electron

# The Electron download extracts chrome-sandbox owned by the current user.
# On Linux, Electron requires it to be owned by root with mode 4755, otherwise
# it aborts with "The SUID sandbox helper binary was found, but is not configured correctly."
# Fix the ownership so tests and the editor work out of the box after every rebuild.
if [ "$(uname)" = "Linux" ] && [ -f .build/electron/chrome-sandbox ]; then
	sudo chown root:root .build/electron/chrome-sandbox
	sudo chmod 4755 .build/electron/chrome-sandbox
fi
