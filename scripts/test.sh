#!/usr/bin/env bash
set -e

if [[ "$OSTYPE" == "darwin"* ]]; then
	realpath() { [[ $1 = /* ]] && echo "$1" || echo "$PWD/${1#./}"; }
	ROOT=$(dirname $(dirname $(realpath "$0")))
else
	ROOT=$(dirname $(dirname $(readlink -f $0)))
fi

cd $ROOT

if [[ "$OSTYPE" == "darwin"* ]]; then
	NAME=`node -p "require('./product.json').nameLong"`
	EXE_NAME=`node -p "require('./product.json').nameShort"`
	CODE="./.build/electron/$NAME.app/Contents/MacOS/$EXE_NAME"
else
	NAME=`node -p "require('./product.json').applicationName"`
	CODE=".build/electron/$NAME"
fi

VSCODECRASHDIR=$ROOT/.build/crashes

# Node modules
test -d node_modules || pnpm install

# Get electron
if [[ -z "${VSCODE_SKIP_PRELAUNCH}" ]]; then
	EXPECTED_ELECTRON_VERSION=$(node -p "require('./package.json').nativeBuild.target")
	INSTALLED_ELECTRON_VERSION=$(cat .build/electron/version 2>/dev/null || true)
	INSTALLED_ELECTRON_VERSION=${INSTALLED_ELECTRON_VERSION#v}
	if [[ -n "${VSCODE_FORCE_PRELAUNCH:-}" || ! -x "$CODE" || "$INSTALLED_ELECTRON_VERSION" != "$EXPECTED_ELECTRON_VERSION" ]]; then
		pnpm run electron
	fi
fi

# On Linux, Electron requires chrome-sandbox to be owned by root with mode 4755.
# The Electron download above extracts it owned by the current user, which makes
# Electron abort with "The SUID sandbox helper binary was found, but is not
# configured correctly." Re-apply the correct ownership if it is off.
if [[ "$OSTYPE" != "darwin"* && -f .build/electron/chrome-sandbox ]]; then
	SANDBOX_OWNER=$(stat -c '%U' .build/electron/chrome-sandbox 2>/dev/null || true)
	SANDBOX_MODE=$(stat -c '%a' .build/electron/chrome-sandbox 2>/dev/null || true)
	if [[ "$SANDBOX_OWNER" != "root" || "$SANDBOX_MODE" != "4755" ]]; then
		sudo -n chown root:root .build/electron/chrome-sandbox 2>/dev/null || true
		sudo -n chmod 4755 .build/electron/chrome-sandbox 2>/dev/null || true
	fi
fi

# Unit Tests
if [[ "$OSTYPE" == "darwin"* ]]; then
	cd $ROOT ; ulimit -n 4096 ; \
		ELECTRON_ENABLE_LOGGING=1 \
		"$CODE" \
		test/unit/electron/index.js --crash-reporter-directory=$VSCODECRASHDIR "$@"
else
	cd $ROOT ; \
		ELECTRON_ENABLE_LOGGING=1 \
		"$CODE" \
		test/unit/electron/index.js --crash-reporter-directory=$VSCODECRASHDIR "$@"
fi
