# mkcalc - a spreadsheet in Free Pascal / Lazarus on the engine mksheet and the widgets of mkgui
#   make test    the engine's tests (mksheet) and the window's own checks (headless, needs xvfb-run)
#   make gui     build the program (build/mkcalc) with lazbuild
#   make clean
# mksheet (engine, no GUI) and mkgui (widgets) are git submodules (MKSHEET=../mksheet, MKGUI=../mkgui for sibling checkouts).
MKSHEET ?= mksheet
MKGUI ?= mkgui
.DEFAULT_GOAL := test

gui:
	mkdir -p build
	lazbuild --ws=gtk2 --opt="-Fu$(abspath $(MKSHEET))/src -Fu$(abspath $(MKGUI))/src -Fi$(abspath $(MKGUI))/src" gui/mkcalc.lpi

test: gui
	$(MAKE) -C $(MKSHEET) test
	xvfb-run -a -s "-screen 0 1400x900x24" ./build/mkcalc --selftest

clean:
	rm -rf build/*

.PHONY: gui test clean
