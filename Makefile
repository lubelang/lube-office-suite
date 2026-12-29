# Lube Office Suite (loffice) - 100% Microsoft Office / 365 Compatible Suite in Lube + Pure C99
VERSION  := 0.1.1
LUBE_DIR ?= /Volumes/1tb_External/dev/lube
LUBE      = $(LUBE_DIR)/lube$(EXE)
CC       ?= cc
CFLAGS   ?= -O2 -std=c99 -Wall -Wextra -Wno-unused-parameter

APP_BUNDLE ?= /Applications/Lube Office.app
LSREGISTER := /System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister
REQ_PLUGINS := fs net sys math statistics loffice_os

UNAME := $(shell uname -s 2>/dev/null)
ARCH  := $(shell uname -m 2>/dev/null)
EXE   :=
ifeq ($(UNAME),Darwin)
  CFLAGS       += -fblocks
  PLUGIN_EXT   := .dylib
  PLUGIN_FLAGS := -dynamiclib -Wl,-undefined,dynamic_lookup
  OS_LIBS      := -framework AppKit -framework WebKit -framework Foundation -framework JavaScriptCore -lz
else ifneq (,$(filter MINGW% MSYS% CYGWIN%,$(UNAME)))
  EXE          := .exe
  PLUGIN_EXT   := .dll
  PLUGIN_FLAGS := -shared -static-libgcc
  OS_LIBS      := -lz -lpthread
else
  PLUGIN_EXT   := .so
  PLUGIN_FLAGS := -shared -fPIC
  OS_LIBS      := -lz -lpthread -lm
endif

.PHONY: all plugin sync-plugins build app dist install uninstall hot test timelapse clean

all: plugin sync-plugins build

plugins:
	mkdir -p plugins

sync-plugins: | plugins
	@for name in fs net sys math statistics; do \
		if [ -f "$(LUBE_DIR)/plugins/$${name}$(PLUGIN_EXT)" ]; then \
			cp -f "$(LUBE_DIR)/plugins/$${name}$(PLUGIN_EXT)" plugins/; \
		fi; \
	done

plugin: plugins/loffice_os$(PLUGIN_EXT)

plugins/loffice_os$(PLUGIN_EXT): src/c/loffice_os.c | plugins
	$(CC) $(CFLAGS) $(PLUGIN_FLAGS) -I$(LUBE_DIR)/src -o $@ $< $(OS_LIBS)

build: plugin sync-plugins
	rm -rf .build_plugins && mkdir -p .build_plugins
	cp -f plugins/*$(PLUGIN_EXT) .build_plugins/
	rm -f plugins/loffice_os$(PLUGIN_EXT)
	LUBE_PLUGINS=".build_plugins" LUBE_SRC="$(LUBE_DIR)/src" $(LUBE) --build --small src/main.lube -o loffice$(EXE)
	cp -f .build_plugins/loffice_os$(PLUGIN_EXT) plugins/
	rm -rf .build_plugins
	chmod +x loffice$(EXE)

app: build
ifeq ($(UNAME),Darwin)
	rm -rf "$(APP_BUNDLE)"
	mkdir -p "$(APP_BUNDLE)/Contents/MacOS"
	mkdir -p "$(APP_BUNDLE)/Contents/lib/lube/plugins"
	mkdir -p "$(APP_BUNDLE)/Contents/Resources/app/bin"
	cp -f loffice "$(APP_BUNDLE)/Contents/MacOS/LubeOffice"
	chmod +x "$(APP_BUNDLE)/Contents/MacOS/LubeOffice"
	@for name in $(REQ_PLUGINS); do \
		cp -f "plugins/$${name}$(PLUGIN_EXT)" "$(APP_BUNDLE)/Contents/lib/lube/plugins/"; \
	done
	if [ -f resources/LubeOffice.icns ]; then cp -f resources/LubeOffice.icns "$(APP_BUNDLE)/Contents/Resources/LubeOffice.icns"; fi
	rsync -a --delete ui "$(APP_BUNDLE)/Contents/Resources/app/"
	if [ -d resources ]; then rsync -a --delete --exclude='*.icns' resources "$(APP_BUNDLE)/Contents/Resources/app/" && ln -sf ../../LubeOffice.icns "$(APP_BUNDLE)/Contents/Resources/app/resources/LubeOffice.icns"; fi
	@printf '%s\n' \
		'#!/bin/sh' \
		'set -e' \
		'SELF="$$0"' \
		'if [ -L "$$SELF" ]; then SELF="$$(readlink "$$SELF")"; fi' \
		'BIN_DIR="$$(CDPATH= cd -- "$$(dirname -- "$$SELF")" && pwd)"' \
		'APP_RES="$$(CDPATH= cd -- "$$BIN_DIR/.." && pwd)"' \
		'APP_BIN="$$(CDPATH= cd -- "$$APP_RES/../../MacOS" && pwd)/LubeOffice"' \
		'if [ -z "$$LOFFICE_HOME_APP" ]; then' \
		'  export LOFFICE_HOME_APP="$$APP_RES"' \
		'fi' \
		'SYNC=0' \
		'for arg in "$$@"; do' \
		'  case "$$arg" in' \
		'    convert|eval|inspect|-v|--version|-h|--help|-s|--status|--dev|--hot|--web)' \
		'      SYNC=1 ;;' \
		'  esac' \
		'done' \
		'if [ "$$SYNC" = "1" ]; then' \
		'  exec "$$APP_BIN" "$$@"' \
		'fi' \
		'nohup "$$APP_BIN" "$$@" </dev/null >/dev/null 2>&1 &' \
		'exit 0' \
		> "$(APP_BUNDLE)/Contents/Resources/app/bin/loffice"
	chmod +x "$(APP_BUNDLE)/Contents/Resources/app/bin/loffice"
	@printf '%s\n' \
		'<?xml version="1.0" encoding="UTF-8"?>' \
		'<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">' \
		'<plist version="1.0">' \
		'<dict>' \
		'  <key>CFBundleDevelopmentRegion</key><string>en</string>' \
		'  <key>CFBundleDisplayName</key><string>Lube Office</string>' \
		'  <key>CFBundleName</key><string>Lube Office</string>' \
		'  <key>CFBundleExecutable</key><string>LubeOffice</string>' \
		'  <key>CFBundleIconFile</key><string>LubeOffice</string>' \
		'  <key>CFBundleIdentifier</key><string>dev.lube.office</string>' \
		'  <key>CFBundleInfoDictionaryVersion</key><string>6.0</string>' \
		'  <key>CFBundlePackageType</key><string>APPL</string>' \
		'  <key>CFBundleShortVersionString</key><string>$(VERSION)</string>' \
		'  <key>CFBundleVersion</key><string>$(VERSION)</string>' \
		'  <key>LSMinimumSystemVersion</key><string>12.0</string>' \
		'  <key>NSHighResolutionCapable</key><true/>' \
		'  <key>NSSupportsAutomaticGraphicsSwitching</key><true/>' \
		'  <key>NSAppTransportSecurity</key><dict><key>NSAllowsArbitraryLoads</key><true/></dict>' \
		'  <key>NSRemovableVolumesUsageDescription</key><string>Lube Office opens and saves Word, Excel, and PowerPoint documents on external volumes.</string>' \
		'  <key>NSDocumentsFolderUsageDescription</key><string>Lube Office opens and saves Office documents in your Documents folder.</string>' \
		'  <key>NSDesktopFolderUsageDescription</key><string>Lube Office opens and saves Office documents on your Desktop.</string>' \
		'  <key>NSDownloadsFolderUsageDescription</key><string>Lube Office opens and saves Office documents in your Downloads folder.</string>' \
		'  <key>CFBundleDocumentTypes</key>' \
		'  <array>' \
		'    <dict>' \
		'      <key>CFBundleTypeName</key><string>Microsoft Word Document (.docx)</string>' \
		'      <key>CFBundleTypeRole</key><string>Editor</string>' \
		'      <key>LSHandlerRank</key><string>Alternate</string>' \
		'      <key>CFBundleTypeExtensions</key><array><string>docx</string><string>docm</string><string>rtf</string></array>' \
		'    </dict>' \
		'    <dict>' \
		'      <key>CFBundleTypeName</key><string>Microsoft Excel Workbook (.xlsx)</string>' \
		'      <key>CFBundleTypeRole</key><string>Editor</string>' \
		'      <key>LSHandlerRank</key><string>Alternate</string>' \
		'      <key>CFBundleTypeExtensions</key><array><string>xlsx</string><string>xlsm</string><string>csv</string><string>tsv</string></array>' \
		'    </dict>' \
		'    <dict>' \
		'      <key>CFBundleTypeName</key><string>Microsoft PowerPoint Presentation (.pptx)</string>' \
		'      <key>CFBundleTypeRole</key><string>Editor</string>' \
		'      <key>LSHandlerRank</key><string>Alternate</string>' \
		'      <key>CFBundleTypeExtensions</key><array><string>pptx</string><string>pptm</string></array>' \
		'    </dict>' \
		'  </array>' \
		'</dict>' \
		'</plist>' \
		> "$(APP_BUNDLE)/Contents/Info.plist"
	@codesign --force --sign - "$(APP_BUNDLE)/Contents/lib/lube/plugins/"*$(PLUGIN_EXT)
	@codesign --force --deep --sign - --identifier dev.lube.office "$(APP_BUNDLE)"
	touch "$(APP_BUNDLE)"
	@if [ -x "$(LSREGISTER)" ]; then "$(LSREGISTER)" -f "$(APP_BUNDLE)" >/dev/null 2>&1 || true; fi
endif

install: build app
	@mkdir -p "$(HOME)/.local/bin"
	ln -sf "$(APP_BUNDLE)/Contents/Resources/app/bin/loffice" "$(HOME)/.local/bin/loffice"
	@if [ -d "$(HOME)/.lube/bin" ] && [ -w "$(HOME)/.lube/bin" ]; then \
		ln -sf "$(APP_BUNDLE)/Contents/Resources/app/bin/loffice" "$(HOME)/.lube/bin/loffice"; \
		echo "Installed loffice -> $(HOME)/.lube/bin/loffice"; \
	fi
	@if [ -d "/opt/homebrew/bin" ] && [ -w "/opt/homebrew/bin" ]; then \
		ln -sf "$(APP_BUNDLE)/Contents/Resources/app/bin/loffice" "/opt/homebrew/bin/loffice"; \
		echo "Installed loffice -> /opt/homebrew/bin/loffice"; \
	fi
	@echo "Installed loffice -> $(HOME)/.local/bin/loffice"
	@echo "Installed macOS app -> $(APP_BUNDLE)"

dist: app
	mkdir -p dist
	rm -rf /tmp/loffice_dmg_stage /tmp/loffice_tar_stage
	mkdir -p /tmp/loffice_dmg_stage "/tmp/loffice_tar_stage/loffice-$(VERSION)-macos-$(ARCH)/plugins"
	cp -R "$(APP_BUNDLE)" /tmp/loffice_dmg_stage/
	ln -s /Applications /tmp/loffice_dmg_stage/Applications
	hdiutil create -volname "Lube Office" -srcfolder /tmp/loffice_dmg_stage -ov -format UDZO "dist/LubeOffice-$(VERSION)-macos-$(ARCH).dmg" >/dev/null
	cp -f loffice "/tmp/loffice_tar_stage/loffice-$(VERSION)-macos-$(ARCH)/"
	@for name in $(REQ_PLUGINS); do \
		cp -f "plugins/$${name}$(PLUGIN_EXT)" "/tmp/loffice_tar_stage/loffice-$(VERSION)-macos-$(ARCH)/plugins/"; \
	done
	cp -R ui resources README.md "/tmp/loffice_tar_stage/loffice-$(VERSION)-macos-$(ARCH)/"
	tar -C /tmp/loffice_tar_stage -czf "dist/loffice-$(VERSION)-macos-$(ARCH).tar.gz" "loffice-$(VERSION)-macos-$(ARCH)"
	cd dist && shasum -a 256 "LubeOffice-$(VERSION)-macos-$(ARCH).dmg" "loffice-$(VERSION)-macos-$(ARCH).tar.gz" > SHA256SUMS.txt
	rm -rf /tmp/loffice_dmg_stage /tmp/loffice_tar_stage

hot: plugin sync-plugins
	LUBE_PLUGINS="plugins" $(LUBE) --hot src/main.lube --dev

test: plugin sync-plugins
	LUBE_PLUGINS="plugins" $(LUBE) tests/run_e2e_tests.lube

timelapse:
	@if ls timelapse/frame_*.png >/dev/null 2>&1; then \
		ffmpeg -y -framerate 1.4 -pattern_type glob -i 'timelapse/frame_*.png' -vf "scale=1920:1080,fps=30,format=yuv420p" -c:v libx264 -preset slow -crf 18 timelapse/loffice_timelapse.mp4; \
		ffmpeg -y -framerate 1.4 -pattern_type glob -i 'timelapse/frame_*.png' -vf "fps=7,scale=960:540:flags=lanczos,split[s0][s1];[s0]palettegen=max_colors=256[p];[s1][p]paletteuse=dither=bayer:bayer_scale=5" timelapse/loffice_timelapse.gif; \
		echo "Rendered timelapse/loffice_timelapse.mp4 & timelapse/loffice_timelapse.gif"; \
	else \
		echo "No timelapse/frame_*.png files found"; \
	fi

uninstall:
	rm -f "/opt/homebrew/bin/loffice" "$(HOME)/.local/bin/loffice" "$(HOME)/.lube/bin/loffice"
	rm -rf "$(APP_BUNDLE)"

clean:
	rm -rf plugins/*$(PLUGIN_EXT) loffice dist
