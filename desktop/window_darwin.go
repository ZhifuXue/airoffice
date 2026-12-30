//go:build darwin

package main

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
	"unsafe"

	"github.com/ebitengine/purego"
	"github.com/ebitengine/purego/objc"
)

// Lock the initial OS main thread (thread 0) so main() and AppKit/WKWebView run
// directly on macOS's process main thread without spawning /usr/bin/osascript.
// Because AirOffice.app/Contents/MacOS/AirOffice hosts NSApplication in-process,
// macOS natively shows "AirOffice" (from Info.plist CFBundleName) in the bold
// top-left menu bar, displays AppIcon.icns in the Dock and Cmd+Tab, and opens
// NSOpenPanel/NSSavePanel in ~1ms with zero child-process IPC overhead.
func init() {
	runtime.LockOSThread()
}

// Cocoa / AppKit / WebKit constants (64-bit macOS).
const (
	nsWindowStyleMaskTitled         uint = 1 << 0
	nsWindowStyleMaskClosable       uint = 1 << 1
	nsWindowStyleMaskMiniaturizable uint = 1 << 2
	nsWindowStyleMaskResizable      uint = 1 << 3

	nsBackingStoreBuffered uint = 2

	nsApplicationActivationPolicyRegular int = 0

	nsViewWidthSizable  uint = 1 << 1
	nsViewHeightSizable uint = 1 << 4

	nsEventTypeApplicationDefined int = 15

	nsModalResponseOK int = 1

	nsEventModifierFlagShift   uint = 1 << 17
	nsEventModifierFlagControl uint = 1 << 18
	nsEventModifierFlagOption  uint = 1 << 19
	nsEventModifierFlagCommand uint = 1 << 20
)

type cgPoint struct{ X, Y float64 }
type cgSize struct{ Width, Height float64 }
type cgRect struct {
	Origin cgPoint
	Size   cgSize
}

var (
	darwinCocoaOnce sync.Once
	darwinCocoaErr  error

	darwinSelCache sync.Map // string -> objc.SEL

	darwinDispatchAsyncF func(queue, context, work uintptr)
	darwinMainQueue      uintptr
	darwinDispatchWork   uintptr
	darwinDispatchMu     sync.Mutex
	darwinDispatchMap    = map[uintptr]func(){}
	darwinDispatchSeq    uintptr

	darwinAppDelegateClass objc.Class
	darwinMenuTargetClass  objc.Class
	darwinUIDelegateClass  objc.Class

	darwinTargetURL   string
	darwinMainApp     objc.ID
	darwinAppDelegate objc.ID
	darwinMenuTarget  objc.ID
	darwinUIDelegate  objc.ID
	darwinMainWindow  objc.ID
	darwinMainWebView objc.ID

	darwinNativeRunning atomic.Bool
	darwinShuttingDown  atomic.Bool
	darwinDialogMu      sync.Mutex

	darwinTerminateMu       sync.Mutex
	darwinWillTerminateHook func()

	darwinOpenFilesMu   sync.Mutex
	darwinOpenFilesHook func([]string)

	darwinMenuMu      sync.Mutex
	darwinMenuActions = map[int]func(){}
	darwinMenuSeq     int

	darwinFallbackMu  sync.Mutex
	darwinFallbackCmd *exec.Cmd
)

func setPlatformWillTerminateHook(fn func()) {
	darwinTerminateMu.Lock()
	darwinWillTerminateHook = fn
	darwinTerminateMu.Unlock()
}

func setPlatformOpenFilesHook(fn func([]string)) {
	darwinOpenFilesMu.Lock()
	darwinOpenFilesHook = fn
	darwinOpenFilesMu.Unlock()
}

func dispatchDarwinExternalOpenFiles(paths []string) {
	if len(paths) == 0 {
		return
	}
	darwinOpenFilesMu.Lock()
	hook := darwinOpenFilesHook
	darwinOpenFilesMu.Unlock()
	if hook != nil {
		hook(paths)
	}
}

func notifyPlatformPendingFiles() {
	if darwinShuttingDown.Load() || !darwinNativeRunning.Load() || darwinDispatchAsyncF == nil {
		return
	}
	darwinDispatchMain(func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.drainPendingExternalFiles && window.AirOfficeApp.drainPendingExternalFiles()`)
	})
}

func extractDarwinURLArrayPaths(urls objc.ID) []string {
	if urls == 0 {
		return nil
	}
	cnt := int(urls.Send(objcSel("count")))
	if cnt <= 0 {
		return nil
	}
	out := make([]string, 0, cnt)
	for i := 0; i < cnt; i++ {
		u := urls.Send(objcSel("objectAtIndex:"), uint(i))
		if u == 0 {
			continue
		}
		if u.Send(objcSel("isFileURL")) == 0 {
			continue
		}
		if pObj := u.Send(objcSel("path")); pObj != 0 {
			if p := strings.TrimSpace(cStr(pObj.Send(objcSel("UTF8String")))); p != "" {
				out = append(out, p)
			}
		}
	}
	return out
}

func extractDarwinStringArrayPaths(arr objc.ID) []string {
	if arr == 0 {
		return nil
	}
	cnt := int(arr.Send(objcSel("count")))
	if cnt <= 0 {
		return nil
	}
	out := make([]string, 0, cnt)
	for i := 0; i < cnt; i++ {
		sObj := arr.Send(objcSel("objectAtIndex:"), uint(i))
		if sObj == 0 {
			continue
		}
		if p := strings.TrimSpace(cStr(sObj.Send(objcSel("UTF8String")))); p != "" {
			out = append(out, p)
		}
	}
	return out
}

func objcSel(name string) objc.SEL {
	if v, ok := darwinSelCache.Load(name); ok {
		return v.(objc.SEL)
	}
	s := objc.RegisterName(name)
	darwinSelCache.Store(name, s)
	return s
}

func objcCls(name string) objc.ID {
	return objc.ID(objc.GetClass(name))
}

func nsStr(s string) objc.ID {
	return objcCls("NSString").Send(objcSel("stringWithUTF8String:"), s)
}

func cStr(id objc.ID) string {
	if id == 0 {
		return ""
	}
	ptr := *(*unsafe.Pointer)(unsafe.Pointer(&id))
	var n int
	for *(*byte)(unsafe.Add(ptr, n)) != 0 {
		n++
	}
	return string(unsafe.Slice((*byte)(ptr), n))
}

func darwinAutorelease(f func()) {
	runtime.LockOSThread()
	defer runtime.UnlockOSThread()
	pool := objcCls("NSAutoreleasePool").Send(objcSel("alloc")).Send(objcSel("init"))
	defer pool.Send(objcSel("drain"))
	f()
}

func darwinDispatchMain(f func()) {
	darwinDispatchMu.Lock()
	darwinDispatchSeq++
	id := darwinDispatchSeq
	darwinDispatchMap[id] = f
	darwinDispatchMu.Unlock()
	darwinDispatchAsyncF(darwinMainQueue, id, darwinDispatchWork)
}

func isDarwinMainThread() bool {
	return objcCls("NSThread").Send(objcSel("isMainThread")) != 0
}

func darwinPerformOnMain(f func()) {
	if isDarwinMainThread() {
		f()
		return
	}
	done := make(chan struct{})
	darwinDispatchMain(func() {
		defer close(done)
		f()
	})
	<-done
}

func postDarwinWakeEvent(app objc.ID) {
	if app == 0 {
		return
	}
	ev := objcCls("NSEvent").Send(
		objcSel("otherEventWithType:location:modifierFlags:timestamp:windowNumber:context:subtype:data1:data2:"),
		nsEventTypeApplicationDefined, cgPoint{0, 0}, uint(0), float64(0), 0, objc.ID(0), int16(0), 0, 0,
	)
	if ev != 0 {
		app.Send(objcSel("postEvent:atStart:"), ev, true)
	}
}

func darwinEvalWebJS(js string) {
	darwinAutorelease(func() {
		if darwinMainApp != 0 {
			darwinMainApp.Send(objcSel("activateIgnoringOtherApps:"), true)
		}
		if darwinMainWindow != 0 {
			if darwinMainWindow.Send(objcSel("isMiniaturized")) != 0 {
				darwinMainWindow.Send(objcSel("deminiaturize:"), objc.ID(0))
			}
			darwinMainWindow.Send(objcSel("makeKeyAndOrderFront:"), objc.ID(0))
		}
		if darwinMainWebView != 0 {
			darwinMainWebView.Send(objcSel("evaluateJavaScript:completionHandler:"), nsStr(js), objc.ID(0))
		}
	})
}

func darwinOpenExternalURL(rawURL string) {
	if strings.TrimSpace(rawURL) == "" {
		return
	}
	darwinAutorelease(func() {
		u := objcCls("NSURL").Send(objcSel("URLWithString:"), nsStr(rawURL))
		if u != 0 {
			objcCls("NSWorkspace").Send(objcSel("sharedWorkspace")).Send(objcSel("openURL:"), u)
		}
	})
}

func invokeObjCBlockWithObject(block objc.ID, obj objc.ID) {
	if block == 0 {
		return
	}
	sig := objcCls("NSMethodSignature").Send(objcSel("signatureWithObjCTypes:"), "v@?@")
	if sig == 0 {
		return
	}
	inv := objcCls("NSInvocation").Send(objcSel("invocationWithMethodSignature:"), sig)
	if inv == 0 {
		return
	}
	inv.Send(objcSel("setTarget:"), block)
	arg := obj
	inv.Send(objcSel("setArgument:atIndex:"), unsafe.Pointer(&arg), 1)
	inv.Send(objcSel("invoke"))
}

func ensureDarwinCocoaInit() error {
	darwinCocoaOnce.Do(func() {
		defer func() {
			if r := recover(); r != nil {
				darwinCocoaErr = fmt.Errorf("cocoa init panic: %v", r)
			}
		}()
		for _, fw := range []string{
			"/System/Library/Frameworks/Cocoa.framework/Cocoa",
			"/System/Library/Frameworks/WebKit.framework/WebKit",
		} {
			if _, err := purego.Dlopen(fw, purego.RTLD_GLOBAL|purego.RTLD_LAZY); err != nil {
				darwinCocoaErr = fmt.Errorf("dlopen %s: %w", fw, err)
				return
			}
		}

		sysLib, err := purego.Dlopen("/usr/lib/libSystem.B.dylib", purego.RTLD_GLOBAL|purego.RTLD_LAZY)
		if err != nil {
			sysLib = purego.RTLD_DEFAULT
		}
		q, err := purego.Dlsym(sysLib, "_dispatch_main_q")
		if err != nil && sysLib != purego.RTLD_DEFAULT {
			q, err = purego.Dlsym(purego.RTLD_DEFAULT, "_dispatch_main_q")
		}
		if err != nil {
			darwinCocoaErr = fmt.Errorf("resolve _dispatch_main_q: %w", err)
			return
		}
		darwinMainQueue = q

		dispatchSym, err := purego.Dlsym(sysLib, "dispatch_async_f")
		if err != nil && sysLib != purego.RTLD_DEFAULT {
			dispatchSym, err = purego.Dlsym(purego.RTLD_DEFAULT, "dispatch_async_f")
		}
		if err != nil {
			darwinCocoaErr = fmt.Errorf("resolve dispatch_async_f: %w", err)
			return
		}
		purego.RegisterFunc(&darwinDispatchAsyncF, dispatchSym)
		darwinDispatchWork = purego.NewCallback(func(ctx uintptr) uintptr {
			darwinDispatchMu.Lock()
			fn := darwinDispatchMap[ctx]
			delete(darwinDispatchMap, ctx)
			darwinDispatchMu.Unlock()
			if fn != nil {
				fn()
			}
			return 0
		})

		darwinMenuTargetClass, err = objc.RegisterClass(
			"AirOfficeMenuTarget",
			objc.GetClass("NSObject"),
			nil,
			nil,
			[]objc.MethodDef{
				{
					Cmd: objcSel("aoMenuAction:"),
					Fn: func(self objc.ID, _cmd objc.SEL, sender objc.ID) {
						tag := int(sender.Send(objcSel("tag")))
						darwinMenuMu.Lock()
						fn := darwinMenuActions[tag]
						darwinMenuMu.Unlock()
						if fn != nil {
							fn()
						}
					},
				},
			},
		)
		if err != nil {
			darwinCocoaErr = fmt.Errorf("register AirOfficeMenuTarget: %w", err)
			return
		}

		var uiProtocols []*objc.Protocol
		if p := objc.GetProtocol("WKUIDelegate"); p != nil {
			uiProtocols = append(uiProtocols, p)
		}
		darwinUIDelegateClass, err = objc.RegisterClass(
			"AirOfficeUIDelegate",
			objc.GetClass("NSObject"),
			uiProtocols,
			nil,
			[]objc.MethodDef{
				{
					Cmd: objcSel("webView:createWebViewWithConfiguration:forNavigationAction:windowFeatures:"),
					Fn: func(self objc.ID, _cmd objc.SEL, wv, cfg, action, features objc.ID) objc.ID {
						darwinAutorelease(func() {
							req := action.Send(objcSel("request"))
							if req == 0 {
								return
							}
							u := req.Send(objcSel("URL"))
							if u == 0 {
								return
							}
							urlStr := cStr(u.Send(objcSel("absoluteString")).Send(objcSel("UTF8String")))
							if (strings.HasPrefix(urlStr, "http://") || strings.HasPrefix(urlStr, "https://")) &&
								!strings.HasPrefix(urlStr, "http://127.0.0.1:") {
								objcCls("NSWorkspace").Send(objcSel("sharedWorkspace")).Send(objcSel("openURL:"), u)
							}
						})
						return 0
					},
				},
				{
					Cmd: objcSel("webView:runOpenPanelWithParameters:initiatedByFrame:completionHandler:"),
					Fn: func(self objc.ID, _cmd objc.SEL, wv, params, frame, completionHandler objc.ID) {
						darwinAutorelease(func() {
							allowsMultiple := params.Send(objcSel("allowsMultipleSelection")) != 0
							allowsDirs := params.Send(objcSel("allowsDirectories")) != 0
							panel := objcCls("NSOpenPanel").Send(objcSel("openPanel"))
							panel.Send(objcSel("setCanChooseFiles:"), true)
							panel.Send(objcSel("setCanChooseDirectories:"), allowsDirs)
							panel.Send(objcSel("setAllowsMultipleSelection:"), allowsMultiple)
							panel.Send(objcSel("setResolvesAliases:"), true)
							var urls objc.ID
							if int(panel.Send(objcSel("runModal"))) == nsModalResponseOK {
								urls = panel.Send(objcSel("URLs"))
							}
							invokeObjCBlockWithObject(completionHandler, urls)
						})
					},
				},
			},
		)
		if err != nil {
			darwinCocoaErr = fmt.Errorf("register AirOfficeUIDelegate: %w", err)
			return
		}

		var appProtocols []*objc.Protocol
		if p := objc.GetProtocol("NSApplicationDelegate"); p != nil {
			appProtocols = append(appProtocols, p)
		}
		darwinAppDelegateClass, err = objc.RegisterClass(
			"AirOfficeNativeAppDelegate",
			objc.GetClass("NSObject"),
			appProtocols,
			nil,
			[]objc.MethodDef{
				{
					Cmd: objcSel("applicationDidFinishLaunching:"),
					Fn: func(self objc.ID, _cmd objc.SEL, notification objc.ID) {
						onDarwinAppDidFinishLaunching()
					},
				},
				{
					Cmd: objcSel("applicationWillTerminate:"),
					Fn: func(self objc.ID, _cmd objc.SEL, notification objc.ID) {
						darwinShuttingDown.Store(true)
						darwinTerminateMu.Lock()
						hook := darwinWillTerminateHook
						darwinTerminateMu.Unlock()
						if hook != nil {
							hook()
						}
					},
				},
				{
					Cmd: objcSel("applicationShouldTerminateAfterLastWindowClosed:"),
					Fn: func(self objc.ID, _cmd objc.SEL, sender objc.ID) bool {
						return true
					},
				},
				{
					Cmd: objcSel("applicationShouldHandleReopen:hasVisibleWindows:"),
					Fn: func(self objc.ID, _cmd objc.SEL, sender objc.ID, hasVisible bool) bool {
						darwinAutorelease(func() {
							bringDarwinWindowFront()
						})
						return true
					},
				},
				{
					Cmd: objcSel("application:openURLs:"),
					Fn: func(self objc.ID, _cmd objc.SEL, app objc.ID, urls objc.ID) {
						darwinAutorelease(func() {
							paths := extractDarwinURLArrayPaths(urls)
							if len(paths) > 0 {
								dispatchDarwinExternalOpenFiles(paths)
							}
							bringDarwinWindowFront()
						})
					},
				},
				{
					Cmd: objcSel("application:openFiles:"),
					Fn: func(self objc.ID, _cmd objc.SEL, sender objc.ID, filenames objc.ID) {
						darwinAutorelease(func() {
							paths := extractDarwinStringArrayPaths(filenames)
							if len(paths) > 0 {
								dispatchDarwinExternalOpenFiles(paths)
							}
							if sender != 0 {
								// NSApplicationDelegateReplySuccess = 0
								sender.Send(objcSel("replyToOpenOrPrint:"), uint(0))
							}
							bringDarwinWindowFront()
						})
					},
				},
				{
					Cmd: objcSel("application:openFile:"),
					Fn: func(self objc.ID, _cmd objc.SEL, sender objc.ID, filename objc.ID) bool {
						darwinAutorelease(func() {
							if filename != 0 {
								if p := strings.TrimSpace(cStr(filename.Send(objcSel("UTF8String")))); p != "" {
									dispatchDarwinExternalOpenFiles([]string{p})
								}
							}
							bringDarwinWindowFront()
						})
						return true
					},
				},
			},
		)
		if err != nil {
			darwinCocoaErr = fmt.Errorf("register AirOfficeNativeAppDelegate: %w", err)
			return
		}
	})
	return darwinCocoaErr
}

func registerDarwinMenuAction(fn func()) int {
	darwinMenuMu.Lock()
	darwinMenuSeq++
	tag := darwinMenuSeq
	darwinMenuActions[tag] = fn
	darwinMenuMu.Unlock()
	return tag
}

func addDarwinCustomMenuItem(menu objc.ID, title, keyEq string, mask uint, fn func()) {
	mi := objcCls("NSMenuItem").Send(objcSel("alloc")).
		Send(objcSel("initWithTitle:action:keyEquivalent:"), nsStr(title), objcSel("aoMenuAction:"), nsStr(keyEq))
	mi.Send(objcSel("autorelease"))
	mi.Send(objcSel("setTarget:"), darwinMenuTarget)
	mi.Send(objcSel("setTag:"), registerDarwinMenuAction(fn))
	if mask != 0 {
		mi.Send(objcSel("setKeyEquivalentModifierMask:"), mask)
	}
	menu.Send(objcSel("addItem:"), mi)
}

func addDarwinSelectorMenuItem(menu objc.ID, title, selector, keyEq string, mask uint) {
	mi := objcCls("NSMenuItem").Send(objcSel("alloc")).
		Send(objcSel("initWithTitle:action:keyEquivalent:"), nsStr(title), objcSel(selector), nsStr(keyEq))
	mi.Send(objcSel("autorelease"))
	if mask != 0 {
		mi.Send(objcSel("setKeyEquivalentModifierMask:"), mask)
	}
	menu.Send(objcSel("addItem:"), mi)
}

func addDarwinSeparator(menu objc.ID) {
	menu.Send(objcSel("addItem:"), objcCls("NSMenuItem").Send(objcSel("separatorItem")))
}

func addDarwinSubmenu(menubar objc.ID, title string) objc.ID {
	item := objcCls("NSMenuItem").Send(objcSel("alloc")).
		Send(objcSel("initWithTitle:action:keyEquivalent:"), nsStr(title), objc.SEL(0), nsStr(""))
	item.Send(objcSel("autorelease"))
	sub := objcCls("NSMenu").Send(objcSel("alloc")).Send(objcSel("initWithTitle:"), nsStr(title))
	sub.Send(objcSel("autorelease"))
	item.Send(objcSel("setSubmenu:"), sub)
	menubar.Send(objcSel("addItem:"), item)
	return sub
}

func buildDarwinMainMenu(app objc.ID) {
	darwinMenuMu.Lock()
	darwinMenuActions = map[int]func(){}
	darwinMenuSeq = 0
	darwinMenuMu.Unlock()

	menubar := objcCls("NSMenu").Send(objcSel("alloc")).Send(objcSel("init"))
	menubar.Send(objcSel("autorelease"))

	// 1. AirOffice Application Menu (top-left bold "AirOffice" from Info.plist CFBundleName)
	appMenu := addDarwinSubmenu(menubar, "AirOffice")
	addDarwinCustomMenuItem(appMenu, "关于 AirOffice 轻氧办公", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.openCloudUpdateModal({ autoTriggered: false })`)
	})
	addDarwinCustomMenuItem(appMenu, "检查更新…", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.openCloudUpdateModal({ autoTriggered: false })`)
	})
	addDarwinCustomMenuItem(appMenu, "设为默认办公软件…", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.setAsDefaultOfficeApps && window.AirOfficeApp.setAsDefaultOfficeApps()`)
	})
	addDarwinSeparator(appMenu)
	addDarwinCustomMenuItem(appMenu, "命令面板…", "k", nsEventModifierFlagCommand, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.openCommandPalette && window.AirOfficeApp.openCommandPalette()`)
	})
	addDarwinSeparator(appMenu)
	addDarwinSelectorMenuItem(appMenu, "隐藏 AirOffice", "hide:", "h", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(appMenu, "隐藏其他", "hideOtherApplications:", "h", nsEventModifierFlagCommand|nsEventModifierFlagOption)
	addDarwinSelectorMenuItem(appMenu, "全部显示", "unhideAllApplications:", "", 0)
	addDarwinSeparator(appMenu)
	addDarwinSelectorMenuItem(appMenu, "退出 AirOffice", "terminate:", "q", nsEventModifierFlagCommand)

	// 2. File Menu
	fileMenu := addDarwinSubmenu(menubar, "文件")
	addDarwinCustomMenuItem(fileMenu, "首页 / 最近打开", "0", nsEventModifierFlagCommand, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.switchModule && window.AirOfficeApp.switchModule("templates")`)
	})
	addDarwinSeparator(fileMenu)
	addDarwinCustomMenuItem(fileMenu, "新建文字文档", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("word")`)
	})
	addDarwinCustomMenuItem(fileMenu, "新建 Markdown 笔记", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("md")`)
	})
	addDarwinCustomMenuItem(fileMenu, "新建 JSON 结构化文档", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("json")`)
	})
	addDarwinCustomMenuItem(fileMenu, "新建数据表格", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("excel")`)
	})
	addDarwinCustomMenuItem(fileMenu, "新建演示文稿", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("ppt")`)
	})
	addDarwinCustomMenuItem(fileMenu, "新建 PDF 文档", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.createBlankDocument && window.AirOfficeApp.createBlankDocument("pdf")`)
	})
	addDarwinSeparator(fileMenu)
	addDarwinCustomMenuItem(fileMenu, "打开文件…", "o", nsEventModifierFlagCommand, func() {
		darwinEvalWebJS(`document.getElementById("btn-open-file") && document.getElementById("btn-open-file").click()`)
	})
	addDarwinCustomMenuItem(fileMenu, "保存", "s", nsEventModifierFlagCommand, func() {
		darwinEvalWebJS(`document.getElementById("btn-save-file") && document.getElementById("btn-save-file").click()`)
	})
	addDarwinCustomMenuItem(fileMenu, "另存为…", "s", nsEventModifierFlagCommand|nsEventModifierFlagShift, func() {
		darwinEvalWebJS(`document.getElementById("btn-save-as") && document.getElementById("btn-save-as").click()`)
	})
	addDarwinSeparator(fileMenu)
	addDarwinCustomMenuItem(fileMenu, "关闭当前页签", "w", nsEventModifierFlagCommand, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.activeTabId && window.AirOfficeApp.closeTab(window.AirOfficeApp.activeTabId)`)
	})

	// 3. Edit Menu (responder chain selectors for native copy/paste/undo inside WKWebView)
	editMenu := addDarwinSubmenu(menubar, "编辑")
	addDarwinSelectorMenuItem(editMenu, "撤销", "undo:", "z", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(editMenu, "重做", "redo:", "z", nsEventModifierFlagCommand|nsEventModifierFlagShift)
	addDarwinSeparator(editMenu)
	addDarwinSelectorMenuItem(editMenu, "剪切", "cut:", "x", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(editMenu, "复制", "copy:", "c", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(editMenu, "粘贴", "paste:", "v", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(editMenu, "全选", "selectAll:", "a", nsEventModifierFlagCommand)

	// 4. Window Menu
	winMenu := addDarwinSubmenu(menubar, "窗口")
	addDarwinSelectorMenuItem(winMenu, "最小化", "performMiniaturize:", "m", nsEventModifierFlagCommand)
	addDarwinSelectorMenuItem(winMenu, "缩放", "performZoom:", "", 0)
	addDarwinSeparator(winMenu)
	addDarwinSelectorMenuItem(winMenu, "前置全部窗口", "arrangeInFront:", "", 0)

	// 5. Help Menu
	helpMenu := addDarwinSubmenu(menubar, "帮助")
	addDarwinCustomMenuItem(helpMenu, "检查更新…", "", 0, func() {
		darwinEvalWebJS(`window.AirOfficeApp && window.AirOfficeApp.openCloudUpdateModal({ autoTriggered: false })`)
	})
	addDarwinSeparator(helpMenu)
	addDarwinCustomMenuItem(helpMenu, "访问官方下载主页", "", 0, func() {
		darwinOpenExternalURL("https://zhifuxue.github.io/airoffice/")
	})
	addDarwinCustomMenuItem(helpMenu, "访问 GitHub 开源仓库", "", 0, func() {
		darwinOpenExternalURL("https://github.com/ZhifuXue/airoffice")
	})

	app.Send(objcSel("setMainMenu:"), menubar)
	app.Send(objcSel("setWindowsMenu:"), winMenu)
	app.Send(objcSel("setHelpMenu:"), helpMenu)
}

func onDarwinAppDidFinishLaunching() {
	darwinAutorelease(func() {
		app := objcCls("NSApplication").Send(objcSel("sharedApplication"))
		darwinMainApp = app
		app.Send(objcSel("setActivationPolicy:"), nsApplicationActivationPolicyRegular)

		if darwinMenuTarget == 0 {
			darwinMenuTarget = objc.ID(darwinMenuTargetClass).Send(objcSel("alloc")).Send(objcSel("init"))
		}
		buildDarwinMainMenu(app)

		styleMask := nsWindowStyleMaskTitled |
			nsWindowStyleMaskClosable |
			nsWindowStyleMaskMiniaturizable |
			nsWindowStyleMaskResizable
		rect := cgRect{Origin: cgPoint{0, 0}, Size: cgSize{1400, 880}}

		win := objcCls("NSWindow").Send(objcSel("alloc")).Send(
			objcSel("initWithContentRect:styleMask:backing:defer:"),
			rect,
			styleMask,
			nsBackingStoreBuffered,
			false,
		)
		win.Send(objcSel("setReleasedWhenClosed:"), false)
		win.Send(objcSel("setTitle:"), nsStr("AirOffice 轻氧办公 — 本地离线桌面版"))
		win.Send(objcSel("setContentMinSize:"), cgSize{900, 620})
		win.Send(objcSel("center"))

		cfg := objcCls("WKWebViewConfiguration").Send(objcSel("new"))
		cfg.Send(objcSel("autorelease"))
		prefs := cfg.Send(objcSel("preferences"))
		if prefs != 0 {
			yes := objcCls("NSNumber").Send(objcSel("numberWithBool:"), true)
			prefs.Send(objcSel("setValue:forKey:"), yes, nsStr("fullScreenEnabled"))
		}

		wv := objcCls("WKWebView").Send(objcSel("alloc")).Send(
			objcSel("initWithFrame:configuration:"),
			rect,
			cfg,
		)
		wv.Send(objcSel("setAutoresizingMask:"), nsViewWidthSizable|nsViewHeightSizable)

		if darwinUIDelegate == 0 {
			darwinUIDelegate = objc.ID(darwinUIDelegateClass).Send(objcSel("alloc")).Send(objcSel("init"))
		}
		wv.Send(objcSel("setUIDelegate:"), darwinUIDelegate)

		nsURL := objcCls("NSURL").Send(objcSel("URLWithString:"), nsStr(darwinTargetURL))
		req := objcCls("NSURLRequest").Send(objcSel("requestWithURL:"), nsURL)
		wv.Send(objcSel("loadRequest:"), req)

		win.Send(objcSel("setContentView:"), wv)

		darwinMainWindow = win
		darwinMainWebView = wv

		win.Send(objcSel("makeKeyAndOrderFront:"), objc.ID(0))
		win.Send(objcSel("makeFirstResponder:"), wv)
		app.Send(objcSel("activateIgnoringOtherApps:"), true)
	})
}

func runNativeCocoaWindow(localURL string) error {
	if err := ensureDarwinCocoaInit(); err != nil {
		return err
	}
	darwinTargetURL = localURL

	var app objc.ID
	darwinAutorelease(func() {
		app = objcCls("NSApplication").Send(objcSel("sharedApplication"))
		darwinMainApp = app
		darwinAppDelegate = objc.ID(darwinAppDelegateClass).Send(objcSel("alloc")).Send(objcSel("init"))
		app.Send(objcSel("setDelegate:"), darwinAppDelegate)
	})

	darwinNativeRunning.Store(true)
	updateRunningWindowPID(os.Getpid())
	defer func() {
		darwinNativeRunning.Store(false)
		updateRunningWindowPID(0)
	}()

	app.Send(objcSel("run"))
	return nil
}

func closePlatformNativeWindow() {
	darwinShuttingDown.Store(true)
	if darwinNativeRunning.Load() && darwinDispatchAsyncF != nil {
		darwinDispatchMain(func() {
			darwinAutorelease(func() {
				if darwinMainWindow != 0 {
					darwinMainWindow.Send(objcSel("orderOut:"), objc.ID(0))
				}
				if darwinMainApp != 0 {
					darwinMainApp.Send(objcSel("stop:"), objc.ID(0))
					postDarwinWakeEvent(darwinMainApp)
				}
			})
		})
	}

	darwinFallbackMu.Lock()
	cmd := darwinFallbackCmd
	darwinFallbackCmd = nil
	darwinFallbackMu.Unlock()
	if cmd != nil && cmd.Process != nil {
		_ = cmd.Process.Signal(syscall.SIGTERM)
		time.Sleep(120 * time.Millisecond)
		_ = cmd.Process.Kill()
	}
}

func terminatePlatformStaleInstances() {
	killedHost := false
	// 1. ALWAYS terminate other running AirOffice host processes FIRST!
	//    Legacy pre-v1.8.2 binaries treat child-window SIGTERM as a crash and spawn a dead
	//    Chrome --app=http://127.0.0.1 window if osascript is killed while AirOffice is still alive.
	if out, err := exec.Command("/usr/bin/pgrep", "-x", "AirOffice").Output(); err == nil {
		myPID := os.Getpid()
		for _, field := range strings.Fields(string(out)) {
			if pid, perr := strconv.Atoi(field); perr == nil && pid > 1 && pid != myPID {
				killProcessByPID(pid)
				killedHost = true
			}
		}
	}
	if killedHost {
		time.Sleep(150 * time.Millisecond)
	}
	// 2. Only AFTER old AirOffice hosts are gone, clean up any orphaned legacy osascript Cocoa window
	if err := exec.Command("/usr/bin/pkill", "-f", "[A]irOfficeAppDelegate").Run(); err == nil {
		time.Sleep(80 * time.Millisecond)
	}
}

func runPlatformNativeWindow(localURL string) {
	if darwinShuttingDown.Load() {
		return
	}
	err := runNativeCocoaWindow(localURL)
	if err == nil || darwinShuttingDown.Load() {
		return
	}

	// Record why native Cocoa failed so it is never silent
	profileDir := filepath.Join(os.TempDir(), "airoffice-browser-profile")
	if h, herr := os.UserHomeDir(); herr == nil && h != "" {
		appDir := filepath.Join(h, ".airoffice")
		_ = os.MkdirAll(appDir, 0o755)
		profileDir = filepath.Join(appDir, "browser-app-profile")
		_ = os.WriteFile(
			filepath.Join(appDir, "desktop-cocoa.log"),
			[]byte(fmt.Sprintf("%s native Cocoa/WKWebView fallback reason: %v\n", time.Now().Format(time.RFC3339), err)),
			0o600,
		)
	}
	_ = os.MkdirAll(profileDir, 0o755)

	// Fallback to Chrome/Edge standalone app window with isolated --user-data-dir
	// so launching never exits immediately into an existing Chrome instance (which would stop the local server).
	macBrowsers := []string{
		"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
		"/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
		"/Applications/Chromium.app/Contents/MacOS/Chromium",
	}
	for _, bin := range macBrowsers {
		if _, statErr := os.Stat(bin); statErr == nil {
			bCmd := exec.Command(bin, "--app="+localURL, "--user-data-dir="+profileDir, "--no-first-run", "--no-default-browser-check", "--window-size=1400,880")
			if startErr := bCmd.Start(); startErr == nil {
				darwinFallbackMu.Lock()
				darwinFallbackCmd = bCmd
				darwinFallbackMu.Unlock()
				updateRunningWindowPID(bCmd.Process.Pid)
				_ = bCmd.Wait()
				darwinFallbackMu.Lock()
				darwinFallbackCmd = nil
				darwinFallbackMu.Unlock()
				updateRunningWindowPID(0)
				return
			}
		}
	}
	if !darwinShuttingDown.Load() {
		_ = exec.Command("open", localURL).Start()
		select {}
	}
}

func applyDarwinPanelDirectory(panel objc.ID, initialDir string) {
	if strings.TrimSpace(initialDir) == "" {
		return
	}
	if st, err := os.Stat(initialDir); err == nil && st.IsDir() {
		if dirURL := objcCls("NSURL").Send(objcSel("fileURLWithPath:"), nsStr(initialDir)); dirURL != 0 {
			panel.Send(objcSel("setDirectoryURL:"), dirURL)
		}
	}
}

func bringDarwinWindowFront() {
	if darwinMainApp != 0 {
		darwinMainApp.Send(objcSel("activateIgnoringOtherApps:"), true)
	}
	if darwinMainWindow != 0 {
		if darwinMainWindow.Send(objcSel("isMiniaturized")) != 0 {
			darwinMainWindow.Send(objcSel("deminiaturize:"), objc.ID(0))
		}
		darwinMainWindow.Send(objcSel("makeKeyAndOrderFront:"), objc.ID(0))
	}
}

func platformSaveFileDialog(defaultFilename string, initialDir string) (string, bool, error) {
	darwinDialogMu.Lock()
	defer darwinDialogMu.Unlock()

	// Fast path: in-process Cocoa NSSavePanel (~1ms, zero beachball)
	if darwinNativeRunning.Load() {
		var chosenPath string
		var canceled = true
		darwinPerformOnMain(func() {
			darwinAutorelease(func() {
				bringDarwinWindowFront()
				sp := objcCls("NSSavePanel").Send(objcSel("savePanel"))
				sp.Send(objcSel("setCanCreateDirectories:"), true)
				sp.Send(objcSel("setShowsTagField:"), false)
				sp.Send(objcSel("setTitle:"), nsStr("AirOffice 另存到本地磁盘"))
				sp.Send(objcSel("setMessage:"), nsStr("AirOffice 另存到本地磁盘"))
				sp.Send(objcSel("setPrompt:"), nsStr("存储"))
				if strings.TrimSpace(defaultFilename) != "" {
					sp.Send(objcSel("setNameFieldStringValue:"), nsStr(defaultFilename))
				}
				applyDarwinPanelDirectory(sp, initialDir)
				if int(sp.Send(objcSel("runModal"))) == nsModalResponseOK {
					if u := sp.Send(objcSel("URL")); u != 0 {
						p := strings.TrimSpace(cStr(u.Send(objcSel("path")).Send(objcSel("UTF8String"))))
						if p != "" {
							chosenPath = p
							canceled = false
						}
					}
				}
			})
		})
		return chosenPath, canceled, nil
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

func presentDarwinOpenPanel(title, initialDir string, multiple bool) ([]string, bool) {
	var paths []string
	var canceled = true
	darwinPerformOnMain(func() {
		darwinAutorelease(func() {
			bringDarwinWindowFront()
			op := objcCls("NSOpenPanel").Send(objcSel("openPanel"))
			op.Send(objcSel("setCanChooseFiles:"), true)
			op.Send(objcSel("setCanChooseDirectories:"), false)
			op.Send(objcSel("setAllowsMultipleSelection:"), multiple)
			op.Send(objcSel("setResolvesAliases:"), true)
			op.Send(objcSel("setCanCreateDirectories:"), false)
			op.Send(objcSel("setTitle:"), nsStr(title))
			op.Send(objcSel("setMessage:"), nsStr(title))
			op.Send(objcSel("setPrompt:"), nsStr("打开"))
			applyDarwinPanelDirectory(op, initialDir)

			if int(op.Send(objcSel("runModal"))) == nsModalResponseOK {
				urls := op.Send(objcSel("URLs"))
				if urls != 0 {
					cnt := int(urls.Send(objcSel("count")))
					for i := 0; i < cnt; i++ {
						u := urls.Send(objcSel("objectAtIndex:"), uint(i))
						if u != 0 {
							p := strings.TrimSpace(cStr(u.Send(objcSel("path")).Send(objcSel("UTF8String"))))
							if p != "" {
								paths = append(paths, p)
							}
						}
					}
				}
				if len(paths) > 0 {
					canceled = false
				}
			}
		})
	})
	return paths, canceled
}

func platformOpenFileDialog(initialDir string) (string, bool, error) {
	darwinDialogMu.Lock()
	defer darwinDialogMu.Unlock()

	if darwinNativeRunning.Load() {
		paths, canceled := presentDarwinOpenPanel("选择要打开的本地办公文档 (AirOffice)", initialDir, false)
		if canceled || len(paths) == 0 {
			return "", true, nil
		}
		return paths[0], false, nil
	}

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

	if darwinNativeRunning.Load() {
		paths, canceled := presentDarwinOpenPanel("选择要打开的本地办公文档，可按 ⌘ 多选 (AirOffice)", initialDir, true)
		if canceled || len(paths) == 0 {
			return nil, true, nil
		}
		return paths, false, nil
	}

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
