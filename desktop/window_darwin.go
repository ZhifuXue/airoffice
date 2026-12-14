//go:build darwin

package main

import (
	"fmt"
	"os/exec"
	"strings"
)

// Native macOS Cocoa NSWindow + WKWebView Application via built-in /usr/bin/osascript JXA Objective-C Bridge.
// Runs 100% natively on every Mac (macOS 11..15+, Apple Silicon & Intel) without opening Safari/Chrome
// and without requiring Xcode or Command Line Developer Tools!
const macCocoaWebKitScript = `
ObjC.import('Cocoa');
ObjC.import('WebKit');

function run(argv) {
  var targetURL = argv[0];
  var app = $.NSApplication.sharedApplication;
  app.setActivationPolicy($.NSApplicationActivationPolicyRegular);

  // Build standard macOS Menu Bar (Quit Cmd+Q & Edit Cut/Copy/Paste/Undo/SelectAll for WKWebView)
  var menubar = $.NSMenu.alloc.init;
  var appMenuItem = $.NSMenuItem.alloc.init;
  menubar.addItem(appMenuItem);
  var appMenu = $.NSMenu.alloc.initWithTitle($("AirOffice"));
  appMenu.addItemWithTitleActionKeyEquivalent($("关于 AirOffice 轻氧办公"), $("orderFrontStandardAboutPanel:"), $(""));
  appMenu.addItem($.NSMenuItem.separatorItem);
  appMenu.addItemWithTitleActionKeyEquivalent($("退出 AirOffice"), $("terminate:"), $("q"));
  appMenuItem.setSubmenu(appMenu);

  var editMenuItem = $.NSMenuItem.alloc.init;
  menubar.addItem(editMenuItem);
  var editMenu = $.NSMenu.alloc.initWithTitle($("编辑"));
  editMenu.addItemWithTitleActionKeyEquivalent($("撤销"), $("undo:"), $("z"));
  editMenu.addItemWithTitleActionKeyEquivalent($("重做"), $("redo:"), $("Z"));
  editMenu.addItem($.NSMenuItem.separatorItem);
  editMenu.addItemWithTitleActionKeyEquivalent($("剪切"), $("cut:"), $("x"));
  editMenu.addItemWithTitleActionKeyEquivalent($("复制"), $("copy:"), $("c"));
  editMenu.addItemWithTitleActionKeyEquivalent($("粘贴"), $("paste:"), $("v"));
  editMenu.addItemWithTitleActionKeyEquivalent($("全选"), $("selectAll:"), $("a"));
  editMenuItem.setSubmenu(editMenu);
  app.setMainMenu(menubar);

  var styleMask = $.NSWindowStyleMaskTitled | $.NSWindowStyleMaskClosable | $.NSWindowStyleMaskMiniaturizable | $.NSWindowStyleMaskResizable;
  var rect = $.NSMakeRect(0, 0, 1400, 880);
  var win = $.NSWindow.alloc.initWithContentRectStyleMaskBackingDefer(rect, styleMask, $.NSBackingStoreBuffered, false);
  win.center;
  win.setTitle($("AirOffice 轻氧办公 — 本地离线桌面版"));
  win.setMinSize($.NSMakeSize(900, 620));

  var cfg = $.WKWebViewConfiguration.alloc.init;
  var webview = $.WKWebView.alloc.initWithFrameConfiguration(rect, cfg);
  webview.setAutoresizingMask($.NSViewWidthSizable | $.NSViewHeightSizable);
  var nsUrl = $.NSURL.URLWithString($(targetURL));
  webview.loadRequest($.NSURLRequest.requestWithURL(nsUrl));
  win.setContentView(webview);

  ObjC.registerSubclass({
    name: 'AirOfficeAppDelegate',
    methods: {
      'applicationShouldTerminateAfterLastWindowClosed:': {
        types: ['bool', ['id']],
        implementation: function(sender) { return true; }
      }
    }
  });
  var delegate = $.AirOfficeAppDelegate.alloc.init;
  app.setDelegate(delegate);

  win.makeKeyAndOrderFront(nil);
  app.activateIgnoringOtherApps(true);
  app.run;
}
`

func runPlatformNativeWindow(localURL string) {
	cmd := exec.Command("/usr/bin/osascript", "-l", "JavaScript", "-e", macCocoaWebKitScript, localURL)
	if err := cmd.Run(); err != nil {
		// Fallback only if headless/restricted environment
		_ = exec.Command("open", localURL).Start()
	}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	safeName := strings.ReplaceAll(defaultFilename, `"`, "")
	appleScript := fmt.Sprintf(`POSIX path of (choose file name with prompt "AirOffice 另存到本地磁盘:" default name "%s")`, safeName)
	out, err := exec.Command("/usr/bin/osascript", "-e", appleScript).Output()
	if err != nil {
		return "", true, nil
	}
	return strings.TrimSpace(string(out)), false, nil
}

func platformOpenFileDialog(initialDir string) (string, bool, error) {
	appleScript := `POSIX path of (choose file with prompt "选择要打开的本地办公文档 (AirOffice):")`
	out, err := exec.Command("/usr/bin/osascript", "-e", appleScript).Output()
	if err != nil {
		return "", true, nil
	}
	return strings.TrimSpace(string(out)), false, nil
}
