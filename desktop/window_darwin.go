//go:build darwin

package main

import (
	"fmt"
	"os"
	"os/exec"
	"strings"
)

// Native macOS Cocoa NSWindow + WKWebView Application via built-in /usr/bin/osascript JXA Objective-C Bridge.
// Runs 100% natively on every Mac (macOS 11..15+, Apple Silicon & Intel) without opening Safari/Chrome
// and without requiring Xcode or Command Line Developer Tools.
const macCocoaWebKitScript = `
ObjC.import('Cocoa');
ObjC.import('WebKit');

var gTargetURL = '';
var gMainWindow = null;

ObjC.registerSubclass({
  name: 'AirOfficeAppDelegate',
  superclass: 'NSObject',
  methods: {
    'applicationDidFinishLaunching:': {
      types: ['void', ['id']],
      implementation: function(notification) {
        var app = $.NSApplication.sharedApplication;
        app.setActivationPolicy($.NSApplicationActivationPolicyRegular);

        // Standard macOS Menu Bar (Quit Cmd+Q & Edit Cut/Copy/Paste/Undo/SelectAll for WKWebView)
        var menubar = $.NSMenu.alloc.init;
        var appMenuItem = $.NSMenuItem.alloc.init;
        menubar.addItem(appMenuItem);
        var appMenu = $.NSMenu.alloc.initWithTitle($('AirOffice'));
        appMenu.addItemWithTitleActionKeyEquivalent($('关于 AirOffice 轻氧办公'), 'orderFrontStandardAboutPanel:', $(''));
        appMenu.addItem($.NSMenuItem.separatorItem);
        appMenu.addItemWithTitleActionKeyEquivalent($('隐藏 AirOffice'), 'hide:', $('h'));
        appMenu.addItemWithTitleActionKeyEquivalent($('退出 AirOffice'), 'terminate:', $('q'));
        appMenuItem.setSubmenu(appMenu);

        var editMenuItem = $.NSMenuItem.alloc.init;
        menubar.addItem(editMenuItem);
        var editMenu = $.NSMenu.alloc.initWithTitle($('编辑'));
        editMenu.addItemWithTitleActionKeyEquivalent($('撤销'), 'undo:', $('z'));
        editMenu.addItemWithTitleActionKeyEquivalent($('重做'), 'redo:', $('Z'));
        editMenu.addItem($.NSMenuItem.separatorItem);
        editMenu.addItemWithTitleActionKeyEquivalent($('剪切'), 'cut:', $('x'));
        editMenu.addItemWithTitleActionKeyEquivalent($('复制'), 'copy:', $('c'));
        editMenu.addItemWithTitleActionKeyEquivalent($('粘贴'), 'paste:', $('v'));
        editMenu.addItemWithTitleActionKeyEquivalent($('全选'), 'selectAll:', $('a'));
        editMenuItem.setSubmenu(editMenu);
        app.mainMenu = menubar;

        var styleMask =
          $.NSWindowStyleMaskTitled |
          $.NSWindowStyleMaskClosable |
          $.NSWindowStyleMaskMiniaturizable |
          $.NSWindowStyleMaskResizable;
        var rect = $.NSMakeRect(0, 0, 1400, 880);
        var win = $.NSWindow.alloc.initWithContentRectStyleMaskBackingDefer(
          rect,
          styleMask,
          $.NSBackingStoreBuffered,
          false
        );
        win.center;
        win.title = $('AirOffice 轻氧办公 — 本地离线桌面版');
        win.minSize = $.NSMakeSize(900, 620);

        var cfg = $.WKWebViewConfiguration.alloc.init;
        var webview = $.WKWebView.alloc.initWithFrameConfiguration(rect, cfg);
        webview.autoresizingMask = $.NSViewWidthSizable | $.NSViewHeightSizable;
        var nsUrl = $.NSURL.URLWithString($(gTargetURL));
        webview.loadRequest($.NSURLRequest.requestWithURL(nsUrl));
        win.contentView = webview;

        gMainWindow = win;
        win.makeKeyAndOrderFront($());
        app.activateIgnoringOtherApps(true);
      }
    },
    'applicationShouldTerminateAfterLastWindowClosed:': {
      types: ['bool', ['id']],
      implementation: function(sender) {
        return true;
      }
    }
  }
});

function run(argv) {
  gTargetURL = argv[0];
  var app = $.NSApplication.sharedApplication;
  var delegate = $.AirOfficeAppDelegate.alloc.init;
  app.delegate = delegate;
  app.run;
}
`

func runPlatformNativeWindow(localURL string) {
	cmd := exec.Command("/usr/bin/osascript", "-l", "JavaScript", "-e", macCocoaWebKitScript, localURL)
	if err := cmd.Run(); err != nil {
		// Fallback to Chrome/Edge standalone app window if JXA/WebKit is restricted
		macBrowsers := []string{
			"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
			"/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
			"/Applications/Chromium.app/Contents/MacOS/Chromium",
		}
		for _, bin := range macBrowsers {
			if _, statErr := os.Stat(bin); statErr == nil {
				_ = exec.Command(bin, "--app="+localURL, "--window-size=1400,880").Run()
				return
			}
		}
		_ = exec.Command("open", localURL).Start()
		select {}
	}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	safeName := strings.ReplaceAll(defaultFilename, `"`, "")
	appleScript := fmt.Sprintf(`POSIX path of (choose file name with prompt "AirOffice 另存到本地磁盘:" default name "%s")`, safeName)
	out, err := exec.Command("/usr/bin/osascript", "-e", appleScript).CombinedOutput()
	if err != nil {
		msg := strings.TrimSpace(string(out))
		if strings.Contains(msg, "-128") || strings.Contains(strings.ToLower(msg), "cancel") {
			return "", true, nil
		}
		return "", false, fmt.Errorf("macOS 保存框调用失败: %s", msg)
	}
	return strings.TrimSpace(string(out)), false, nil
}

func platformOpenFileDialog(initialDir string) (string, bool, error) {
	appleScript := `POSIX path of (choose file with prompt "选择要打开的本地办公文档 (AirOffice):")`
	out, err := exec.Command("/usr/bin/osascript", "-e", appleScript).CombinedOutput()
	if err != nil {
		msg := strings.TrimSpace(string(out))
		if strings.Contains(msg, "-128") || strings.Contains(strings.ToLower(msg), "cancel") {
			return "", true, nil
		}
		return "", false, fmt.Errorf("macOS 打开框调用失败: %s", msg)
	}
	return strings.TrimSpace(string(out)), false, nil
}
