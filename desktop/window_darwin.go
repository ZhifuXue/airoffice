//go:build darwin

package main

import (
	"bufio"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"os/exec"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
)

type darwinDialogReq struct {
	ID          int64  `json:"id"`
	Kind        string `json:"kind"` // "open", "open-multi", "save"
	Title       string `json:"title,omitempty"`
	DefaultName string `json:"defaultName,omitempty"`
	InitialDir  string `json:"initialDir,omitempty"`
}

type darwinDialogResp struct {
	ID       int64    `json:"id"`
	Canceled bool     `json:"canceled"`
	Path     string   `json:"path,omitempty"`
	Paths    []string `json:"paths,omitempty"`
	Error    string   `json:"error,omitempty"`
}

type darwinCocoaBridge struct {
	stdin   io.WriteCloser
	writeMu sync.Mutex
	pendMu  sync.Mutex
	pending map[int64]chan darwinDialogResp
	readyCh chan struct{}
	doneCh  chan struct{}
	ready   atomic.Bool
	seq     atomic.Int64
}

var (
	darwinWinMu    sync.Mutex
	darwinWinCmd   *exec.Cmd
	darwinBridge   *darwinCocoaBridge
	darwinDialogMu sync.Mutex // serialize modal Finder panels
)

func setDarwinActiveWindow(cmd *exec.Cmd, bridge *darwinCocoaBridge) {
	darwinWinMu.Lock()
	darwinWinCmd = cmd
	darwinBridge = bridge
	darwinWinMu.Unlock()
	if cmd != nil && cmd.Process != nil {
		updateRunningWindowPID(cmd.Process.Pid)
	} else {
		updateRunningWindowPID(0)
	}
}

func getDarwinBridge() *darwinCocoaBridge {
	darwinWinMu.Lock()
	b := darwinBridge
	darwinWinMu.Unlock()
	return b
}

func (b *darwinCocoaBridge) call(req darwinDialogReq) (darwinDialogResp, bool) {
	if b == nil {
		return darwinDialogResp{}, false
	}
	// Wait briefly if window just started
	if !b.ready.Load() {
		select {
		case <-b.readyCh:
		case <-b.doneCh:
			return darwinDialogResp{}, false
		case <-time.After(1500 * time.Millisecond):
			return darwinDialogResp{}, false
		}
	}

	req.ID = b.seq.Add(1)
	ch := make(chan darwinDialogResp, 1)

	b.pendMu.Lock()
	b.pending[req.ID] = ch
	b.pendMu.Unlock()

	cleanup := func() {
		b.pendMu.Lock()
		delete(b.pending, req.ID)
		b.pendMu.Unlock()
	}

	raw, err := json.Marshal(req)
	if err != nil {
		cleanup()
		return darwinDialogResp{}, false
	}
	raw = append(raw, '\n')

	b.writeMu.Lock()
	_, wErr := b.stdin.Write(raw)
	b.writeMu.Unlock()
	if wErr != nil {
		cleanup()
		return darwinDialogResp{}, false
	}

	select {
	case resp := <-ch:
		return resp, true
	case <-b.doneCh:
		cleanup()
		return darwinDialogResp{}, false
	}
}

func closePlatformNativeWindow() {
	darwinWinMu.Lock()
	cmd := darwinWinCmd
	bridge := darwinBridge
	darwinWinCmd = nil
	darwinBridge = nil
	darwinWinMu.Unlock()

	if bridge != nil && bridge.stdin != nil {
		_ = bridge.stdin.Close()
	}
	if cmd != nil && cmd.Process != nil {
		_ = cmd.Process.Signal(syscall.SIGTERM)
		time.Sleep(120 * time.Millisecond)
		_ = cmd.Process.Kill()
	}
}

func terminatePlatformStaleInstances() {
	killedAny := false
	// Close any orphaned macOS Cocoa JXA window left behind by earlier versions (e.g. v1.3.3 / v1.3.4)
	if err := exec.Command("/usr/bin/pkill", "-f", "[A]irOfficeAppDelegate").Run(); err == nil {
		killedAny = true
	}
	// Close any other running AirOffice backend processes (excluding our own PID)
	if out, err := exec.Command("/usr/bin/pgrep", "-x", "AirOffice").Output(); err == nil {
		myPID := os.Getpid()
		for _, field := range strings.Fields(string(out)) {
			if pid, perr := strconv.Atoi(field); perr == nil && pid > 1 && pid != myPID {
				killProcessByPID(pid)
				killedAny = true
			}
		}
	}
	if killedAny {
		time.Sleep(180 * time.Millisecond)
	}
}

// Native macOS Cocoa NSWindow + WKWebView Application via built-in /usr/bin/osascript JXA Objective-C Bridge.
// Runs 100% natively on every Mac (macOS 11..15+, Apple Silicon & Intel) without opening Safari/Chrome
// and hosts in-process NSOpenPanel/NSSavePanel over stdin/stdout IPC so Finder opens instantaneously (~20ms).
const macCocoaWebKitScript = `
ObjC.import('Cocoa');
ObjC.import('WebKit');
ObjC.import('Foundation');

var gTargetURL = '';
var gMainWindow = null;
var gMainWebView = null;
var gStdinHandle = null;
var gStdoutHandle = null;
var gStdinBuf = '';

function aoEvalWebJS(js) {
  try {
    var app = $.NSApplication.sharedApplication;
    app.activateIgnoringOtherApps(true);
    if (gMainWindow) gMainWindow.makeKeyAndOrderFront($());
    if (gMainWebView) {
      gMainWebView.evaluateJavaScriptCompletionHandler($(js), $());
    }
  } catch (e) {}
}

function aoOpenExternalURL(urlStr) {
  try {
    var nsUrl = $.NSURL.URLWithString($(urlStr));
    if (nsUrl) $.NSWorkspace.sharedWorkspace.openURL(nsUrl);
  } catch (e) {}
}

function aoSendRawLine(line) {
  try {
    if (!gStdoutHandle) gStdoutHandle = $.NSFileHandle.fileHandleWithStandardOutput;
    var ns = $(line + '\n');
    var data = ns.dataUsingEncoding($.NSUTF8StringEncoding);
    if (data) gStdoutHandle.writeData(data);
  } catch (e) {}
}

function aoSendIpc(obj) {
  aoSendRawLine('AO_IPC:' + JSON.stringify(obj));
}

function aoHandleDialogRequest(req) {
  var id = req.id || 0;
  try {
    var app = $.NSApplication.sharedApplication;
    app.activateIgnoringOtherApps(true);
    if (gMainWindow) gMainWindow.makeKeyAndOrderFront($());

    if (req.kind === 'save') {
      var sp = $.NSSavePanel.savePanel;
      sp.canCreateDirectories = true;
      sp.showsTagField = false;
      sp.title = $(req.title || 'AirOffice 另存到本地磁盘');
      sp.prompt = $('存储');
      if (req.defaultName) sp.nameFieldStringValue = $(String(req.defaultName));
      if (req.initialDir) {
        var sUrl = $.NSURL.fileURLWithPath($(String(req.initialDir)));
        if (sUrl) sp.directoryURL = sUrl;
      }
      var sRes = sp.runModal;
      if (sRes === 1 || sRes === $.NSModalResponseOK) {
        var chosen = sp.URL;
        var outPath = (chosen && chosen.path) ? ObjC.unwrap(chosen.path) : '';
        aoSendIpc({ id: id, canceled: !outPath, path: outPath });
      } else {
        aoSendIpc({ id: id, canceled: true });
      }
      return;
    }

    var op = $.NSOpenPanel.openPanel;
    op.canChooseFiles = true;
    op.canChooseDirectories = false;
    op.allowsMultipleSelection = (req.kind === 'open-multi');
    op.resolvesAliases = true;
    op.canCreateDirectories = false;
    op.title = $(req.title || '选择要打开的本地办公文档');
    op.prompt = $('打开');
    if (req.initialDir) {
      var oUrl = $.NSURL.fileURLWithPath($(String(req.initialDir)));
      if (oUrl) op.directoryURL = oUrl;
    }
    var oRes = op.runModal;
    if (oRes === 1 || oRes === $.NSModalResponseOK) {
      var urls = op.URLs;
      var paths = [];
      var cnt = urls ? urls.count : 0;
      for (var i = 0; i < cnt; i++) {
        var u = urls.objectAtIndex(i);
        if (u && u.path) {
          var p = ObjC.unwrap(u.path);
          if (p) paths.push(p);
        }
      }
      if (paths.length === 0) {
        aoSendIpc({ id: id, canceled: true });
      } else {
        aoSendIpc({ id: id, canceled: false, path: paths[0], paths: paths });
      }
    } else {
      aoSendIpc({ id: id, canceled: true });
    }
  } catch (err) {
    aoSendIpc({ id: id, canceled: false, error: String(err) });
  }
}

ObjC.registerSubclass({
  name: 'AirOfficeAppDelegate',
  superclass: 'NSObject',
  methods: {
    'applicationDidFinishLaunching:': {
      types: ['void', ['id']],
      implementation: function(notification) {
        var app = $.NSApplication.sharedApplication;
        app.setActivationPolicy($.NSApplicationActivationPolicyRegular);

        var delegate = this;
        function addActionItem(menu, title, action, keyEq, mask) {
          var mi = $.NSMenuItem.alloc.initWithTitleActionKeyEquivalent($(title), action, $(keyEq || ''));
          mi.target = delegate;
          if (mask) mi.keyEquivalentModifierMask = mask;
          menu.addItem(mi);
          return mi;
        }

        // Standard macOS Top-Left Menu Bar: AirOffice (with Check for Updates!), File, Edit, Help
        var menubar = $.NSMenu.alloc.init;

        // 1. AirOffice Application Menu (top-left dropdown)
        var appMenuItem = $.NSMenuItem.alloc.init;
        menubar.addItem(appMenuItem);
        var appMenu = $.NSMenu.alloc.initWithTitle($('AirOffice'));
        addActionItem(appMenu, '关于 AirOffice 轻氧办公', 'menuShowAbout:', '');
        addActionItem(appMenu, '检查更新…', 'menuCheckUpdates:', '');
        appMenu.addItem($.NSMenuItem.separatorItem);
        addActionItem(appMenu, '命令面板…', 'menuOpenCommandPalette:', 'k');
        appMenu.addItem($.NSMenuItem.separatorItem);
        appMenu.addItemWithTitleActionKeyEquivalent($('隐藏 AirOffice'), 'hide:', $('h'));
        appMenu.addItemWithTitleActionKeyEquivalent($('退出 AirOffice'), 'terminate:', $('q'));
        appMenuItem.setSubmenu(appMenu);

        // 2. File Menu
        var fileMenuItem = $.NSMenuItem.alloc.init;
        menubar.addItem(fileMenuItem);
        var fileMenu = $.NSMenu.alloc.initWithTitle($('文件'));
        addActionItem(fileMenu, '首页 / 最近打开', 'menuGoHome:', '0');
        fileMenu.addItem($.NSMenuItem.separatorItem);
        addActionItem(fileMenu, '新建文字文档', 'menuNewWord:', '');
        addActionItem(fileMenu, '新建数据表格', 'menuNewExcel:', '');
        addActionItem(fileMenu, '新建演示文稿', 'menuNewPpt:', '');
        addActionItem(fileMenu, '新建 PDF 文档', 'menuNewPdf:', '');
        fileMenu.addItem($.NSMenuItem.separatorItem);
        addActionItem(fileMenu, '打开文件…', 'menuOpenFile:', 'o');
        addActionItem(fileMenu, '保存', 'menuSaveFile:', 's');
        addActionItem(fileMenu, '另存为…', 'menuSaveAs:', 's', $.NSEventModifierFlagCommand | $.NSEventModifierFlagShift);
        fileMenu.addItem($.NSMenuItem.separatorItem);
        addActionItem(fileMenu, '关闭当前页签', 'menuCloseTab:', 'w');
        fileMenuItem.setSubmenu(fileMenu);

        // 3. Edit Menu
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

        // 4. Help Menu
        var helpMenuItem = $.NSMenuItem.alloc.init;
        menubar.addItem(helpMenuItem);
        var helpMenu = $.NSMenu.alloc.initWithTitle($('帮助'));
        addActionItem(helpMenu, '检查更新…', 'menuCheckUpdates:', '');
        helpMenu.addItem($.NSMenuItem.separatorItem);
        addActionItem(helpMenu, '访问官方下载主页', 'menuOpenPortal:', '');
        addActionItem(helpMenu, '访问 GitHub 开源仓库', 'menuOpenGithub:', '');
        helpMenuItem.setSubmenu(helpMenu);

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
        gMainWebView = webview;
        win.makeKeyAndOrderFront($());
        app.activateIgnoringOtherApps(true);

        // Attach zero-polling Foundation stdin observer on main RunLoop for instant in-process Finder panels
        try {
          gStdoutHandle = $.NSFileHandle.fileHandleWithStandardOutput;
          gStdinHandle = $.NSFileHandle.fileHandleWithStandardInput;
          $.NSNotificationCenter.defaultCenter.addObserverSelectorNameObject(
            this,
            'handleStdinRead:',
            $.NSFileHandleReadCompletionNotification,
            gStdinHandle
          );
          gStdinHandle.readInBackgroundAndNotify;
          aoSendRawLine('AO_IPC_READY');
        } catch (e) {}
      }
    },
    'menuShowAbout:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.openCloudUpdateModal({ autoTriggered: false })');
      }
    },
    'menuCheckUpdates:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.openCloudUpdateModal({ autoTriggered: false })');
      }
    },
    'menuOpenCommandPalette:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.openCommandPalette && window.AirOfficeApp.openCommandPalette()');
      }
    },
    'menuGoHome:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.switchModule && window.AirOfficeApp.switchModule("templates")');
      }
    },
    'menuNewWord:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("word")');
      }
    },
    'menuNewExcel:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("excel")');
      }
    },
    'menuNewPpt:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("ppt")');
      }
    },
    'menuNewPdf:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("pdf")');
      }
    },
    'menuOpenFile:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('document.getElementById("btn-open-file") && document.getElementById("btn-open-file").click()');
      }
    },
    'menuSaveFile:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('document.getElementById("btn-save-file") && document.getElementById("btn-save-file").click()');
      }
    },
    'menuSaveAs:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('document.getElementById("btn-save-as") && document.getElementById("btn-save-as").click()');
      }
    },
    'menuCloseTab:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoEvalWebJS('window.AirOfficeApp && window.AirOfficeApp.activeTabId && window.AirOfficeApp.closeTab(window.AirOfficeApp.activeTabId)');
      }
    },
    'menuOpenPortal:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoOpenExternalURL('https://zhifuxue.github.io/airoffice/');
      }
    },
    'menuOpenGithub:': {
      types: ['void', ['id']],
      implementation: function(sender) {
        aoOpenExternalURL('https://github.com/ZhifuXue/airoffice');
      }
    },
    'handleStdinRead:': {
      types: ['void', ['id']],
      implementation: function(notification) {
        try {
          var userInfo = notification.userInfo;
          var data = userInfo ? userInfo.objectForKey($.NSFileHandleNotificationDataItem) : null;
          if (!data || data.length === 0) {
            return; // EOF when Go parent exits
          }
          var nsStr = $.NSString.alloc.initWithDataEncoding(data, $.NSUTF8StringEncoding);
          if (nsStr) gStdinBuf += ObjC.unwrap(nsStr);

          var idx = gStdinBuf.indexOf('\n');
          while (idx !== -1) {
            var line = gStdinBuf.slice(0, idx).trim();
            gStdinBuf = gStdinBuf.slice(idx + 1);
            if (line) {
              try {
                var req = JSON.parse(line);
                aoHandleDialogRequest(req);
              } catch (pe) {}
            }
            idx = gStdinBuf.indexOf('\n');
          }
          if (gStdinHandle) gStdinHandle.readInBackgroundAndNotify;
        } catch (e) {
          try { if (gStdinHandle) gStdinHandle.readInBackgroundAndNotify; } catch (_) {}
        }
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
	stdinPipe, errIn := cmd.StdinPipe()
	stdoutPipe, errOut := cmd.StdoutPipe()
	if errIn == nil && errOut == nil {
		if err := cmd.Start(); err == nil {
			bridge := &darwinCocoaBridge{
				stdin:   stdinPipe,
				pending: make(map[int64]chan darwinDialogResp),
				readyCh: make(chan struct{}),
				doneCh:  make(chan struct{}),
			}
			setDarwinActiveWindow(cmd, bridge)

			// Read AO_IPC_READY and AO_IPC:{...} responses from the running Cocoa process
			go func() {
				defer close(bridge.doneCh)
				scanner := bufio.NewScanner(stdoutPipe)
				scanner.Buffer(make([]byte, 64*1024), 4*1024*1024)
				for scanner.Scan() {
					line := strings.TrimSpace(scanner.Text())
					if line == "AO_IPC_READY" {
						if bridge.ready.CompareAndSwap(false, true) {
							close(bridge.readyCh)
						}
						continue
					}
					if strings.HasPrefix(line, "AO_IPC:") {
						var resp darwinDialogResp
						if jerr := json.Unmarshal([]byte(strings.TrimPrefix(line, "AO_IPC:")), &resp); jerr == nil {
							bridge.pendMu.Lock()
							ch, ok := bridge.pending[resp.ID]
							if ok {
								delete(bridge.pending, resp.ID)
							}
							bridge.pendMu.Unlock()
							if ok {
								ch <- resp
							}
						}
					}
				}
			}()

			waitErr := cmd.Wait()
			_ = stdinPipe.Close()
			setDarwinActiveWindow(nil, nil)
			if waitErr == nil {
				return
			}
		} else {
			_ = stdinPipe.Close()
			_ = stdoutPipe.Close()
		}
	}

	// Fallback to Chrome/Edge standalone app window if JXA/WebKit is restricted
	macBrowsers := []string{
		"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
		"/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
		"/Applications/Chromium.app/Contents/MacOS/Chromium",
	}
	for _, bin := range macBrowsers {
		if _, statErr := os.Stat(bin); statErr == nil {
			bCmd := exec.Command(bin, "--app="+localURL, "--window-size=1400,880")
			if err := bCmd.Start(); err == nil {
				setDarwinActiveWindow(bCmd, nil)
				_ = bCmd.Wait()
				setDarwinActiveWindow(nil, nil)
				return
			}
		}
	}
	_ = exec.Command("open", localURL).Start()
	select {}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	darwinDialogMu.Lock()
	defer darwinDialogMu.Unlock()

	// Fast path: in-process Cocoa NSSavePanel (~20ms, zero beachball)
	if resp, ok := getDarwinBridge().call(darwinDialogReq{
		Kind:        "save",
		Title:       "AirOffice 另存到本地磁盘",
		DefaultName: defaultFilename,
		InitialDir:  initialDir,
	}); ok {
		if resp.Error != "" {
			return "", false, fmt.Errorf("macOS 保存框调用失败: %s", resp.Error)
		}
		if resp.Canceled || strings.TrimSpace(resp.Path) == "" {
			return "", true, nil
		}
		return strings.TrimSpace(resp.Path), false, nil
	}

	// Fallback if Chrome/Edge standalone window is active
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
	darwinDialogMu.Lock()
	defer darwinDialogMu.Unlock()

	// Fast path: in-process Cocoa NSOpenPanel (~20ms, zero beachball)
	if resp, ok := getDarwinBridge().call(darwinDialogReq{
		Kind:       "open",
		Title:      "选择要打开的本地办公文档 (AirOffice)",
		InitialDir: initialDir,
	}); ok {
		if resp.Error != "" {
			return "", false, fmt.Errorf("macOS 打开框调用失败: %s", resp.Error)
		}
		if resp.Canceled || strings.TrimSpace(resp.Path) == "" {
			return "", true, nil
		}
		return strings.TrimSpace(resp.Path), false, nil
	}

	// Fallback if Chrome/Edge standalone window is active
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

func platformOpenFilesDialog(initialDir string) ([]string, bool, error) {
	darwinDialogMu.Lock()
	defer darwinDialogMu.Unlock()

	// Fast path: in-process Cocoa NSOpenPanel with multi-select (~20ms, zero beachball)
	if resp, ok := getDarwinBridge().call(darwinDialogReq{
		Kind:       "open-multi",
		Title:      "选择要打开的本地办公文档，可按 ⌘ 多选 (AirOffice)",
		InitialDir: initialDir,
	}); ok {
		if resp.Error != "" {
			return nil, false, fmt.Errorf("macOS 多选打开框调用失败: %s", resp.Error)
		}
		if resp.Canceled || len(resp.Paths) == 0 {
			return nil, true, nil
		}
		return resp.Paths, false, nil
	}

	// Fallback if Chrome/Edge standalone window is active
	appleScript := `set chosenFiles to choose file with prompt "选择要打开的本地办公文档，可按 ⌘ 多选 (AirOffice):" with multiple selections allowed
set outPaths to {}
repeat with f in chosenFiles
	set end of outPaths to POSIX path of f
end repeat
set AppleScript's text item delimiters to linefeed
return outPaths as text`
	out, err := exec.Command("/usr/bin/osascript", "-e", appleScript).CombinedOutput()
	if err != nil {
		msg := strings.TrimSpace(string(out))
		if strings.Contains(msg, "-128") || strings.Contains(strings.ToLower(msg), "cancel") {
			return nil, true, nil
		}
		return nil, false, fmt.Errorf("macOS 多选打开框调用失败: %s", msg)
	}
	var paths []string
	for _, line := range strings.Split(strings.TrimSpace(string(out)), "\n") {
		p := strings.TrimSpace(line)
		if p != "" {
			paths = append(paths, p)
		}
	}
	if len(paths) == 0 {
		return nil, true, nil
	}
	return paths, false, nil
}
