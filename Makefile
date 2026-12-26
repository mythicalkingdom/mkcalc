# mkcalc - a spreadsheet in Free Pascal / Lazarus on the engine mksheet and the widgets of mkgui
#   make test    the engine's tests (mksheet) and the window's own checks (headless, needs xvfb-run)
#   make gui     build the program (build/mkcalc) with lazbuild
#   make install   into PREFIX (/usr/local; DESTDIR for packaging) with menu entry and icons
#   make deb       Debian package build/mkcalc_<version>_<arch>.deb
#   make clean
# mksheet (engine, no GUI) and mkgui (widgets) are git submodules (MKSHEET=../mksheet, MKGUI=../mkgui, MKDB=../mkdb for sibling
# checkouts).
MKSHEET ?= mksheet
MKGUI ?= mkgui
# mkdb (the database connections) comes with mksheet, as its submodule
MKDB ?= $(MKSHEET)/mkdb
.DEFAULT_GOAL := test

gui:
	mkdir -p build
	lazbuild --ws=gtk2 --opt="-Fu$(abspath $(MKSHEET))/src -Fu$(abspath $(MKDB))/src -Fu$(abspath $(MKGUI))/src -Fi$(abspath $(MKGUI))/src" gui/mkcalc.lpi

test: gui
	$(MAKE) -C $(MKSHEET) test
	xvfb-run -a -s "-screen 0 1400x900x24" ./build/mkcalc --selftest

clean:          # the packages stay (tools/mkdeb.sh keeps the last 3)
	find build -mindepth 1 -maxdepth 1 ! -name '*.deb' -exec rm -rf {} +

PREFIX ?= /usr/local
DESTDIR ?=
install: gui
	install -d $(DESTDIR)$(PREFIX)/bin $(DESTDIR)$(PREFIX)/share/doc/mkcalc $(DESTDIR)$(PREFIX)/share/applications $(DESTDIR)$(PREFIX)/share/icons/hicolor/scalable/apps
	install -m 755 build/mkcalc $(DESTDIR)$(PREFIX)/bin/mkcalc
	install -m 644 tools/mkcalc.desktop $(DESTDIR)$(PREFIX)/share/applications/mkcalc.desktop
	install -m 644 icons/mkcalc.svg $(DESTDIR)$(PREFIX)/share/icons/hicolor/scalable/apps/mkcalc.svg
	for n in 16 32 48 64 128 256; do install -d $(DESTDIR)$(PREFIX)/share/icons/hicolor/$${n}x$${n}/apps; \
	  install -m 644 icons/mkcalc-$$n.png $(DESTDIR)$(PREFIX)/share/icons/hicolor/$${n}x$${n}/apps/mkcalc.png; done
	install -m 644 README.md LICENSE docs/HELPERS.md docs/DATABASE.md docs/CHARTS.md $(DESTDIR)$(PREFIX)/share/doc/mkcalc/
	install -d $(DESTDIR)$(PREFIX)/share/mkcalc/helpers
	install -m 755 tools/helpers/example.py $(DESTDIR)$(PREFIX)/share/mkcalc/helpers/example.py

uninstall:
	rm -f $(PREFIX)/bin/mkcalc $(PREFIX)/share/applications/mkcalc.desktop $(PREFIX)/share/icons/hicolor/scalable/apps/mkcalc.svg
	rm -f $(foreach n,16 32 48 64 128 256,$(PREFIX)/share/icons/hicolor/$(n)x$(n)/apps/mkcalc.png)
	rm -rf $(PREFIX)/share/doc/mkcalc $(PREFIX)/share/mkcalc

# Debian package build/mkcalc_<version>_<arch>.deb (tools/mkdeb.sh)
deb: gui
	tools/mkdeb.sh

.PHONY: gui test clean install uninstall deb
