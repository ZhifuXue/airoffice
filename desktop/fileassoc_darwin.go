//go:build darwin

package main

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"sync"

	"github.com/ebitengine/purego"
	"github.com/ebitengine/purego/objc"
)

const (
	kLSRolesAll = uint32(0xFFFFFFFF)
)

var (
	darwinLSSymOnce sync.Once
	darwinLSSymErr  error

	darwinLSRegisterURL       func(inURL uintptr, inUpdate uint8) int32
	darwinLSSetDefaultHandler func(inContentType uintptr, inRole uint32, inHandlerBundleID uintptr) int32
	darwinUTTypeForTag        func(inTagClass uintptr, inTag uintptr, inConformingTo uintptr) uintptr
	darwinCFRelease           func(cf uintptr)
)

var darwinCanonicalUTIs = []string{
	"org.openxmlformats.wordprocessingml.document",
	"com.microsoft.word.doc",
	"org.openxmlformats.wordprocessingml.document.macroenabled",
	"org.openxmlformats.spreadsheetml.sheet",
	"com.microsoft.excel.xls",
	"org.openxmlformats.spreadsheetml.sheet.macroenabled",
	"org.openxmlformats.presentationml.presentation",
	"com.microsoft.powerpoint.ppt",
	"org.openxmlformats.presentationml.presentation.macroenabled",
	"com.adobe.pdf",
	"net.daringfireball.markdown",
	"public.markdown",
	"public.comma-separated-values-text",
	"public.tab-separated-values-text",
	"public.json",
	"public.yaml",
	"public.xml",
	"public.sql",
	"public.toml",
	"public.rtf",
	"org.oasis-open.opendocument.text",
	"org.oasis-open.opendocument.spreadsheet",
	"org.oasis-open.opendocument.presentation",
}

var darwinGenericBlockedUTIs = map[string]bool{
	"public.data":              true,
	"public.item":              true,
	"public.content":           true,
	"public.text":              true,
	"public.plain-text":        true,
	"public.composite-content": true,
	"public.html":              true,
	"public.source-code":       true,
}

func initDarwinLaunchServices() error {
	darwinLSSymOnce.Do(func() {
		cfLib, err := purego.Dlopen("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation", purego.RTLD_GLOBAL|purego.RTLD_LAZY)
		if err != nil {
			darwinLSSymErr = fmt.Errorf("dlopen CoreFoundation: %w", err)
			return
		}
		csLib, err := purego.Dlopen("/System/Library/Frameworks/CoreServices.framework/CoreServices", purego.RTLD_GLOBAL|purego.RTLD_LAZY)
		if err != nil {
			darwinLSSymErr = fmt.Errorf("dlopen CoreServices: %w", err)
			return
		}
		// Ensure Foundation/NSString/NSURL classes are loaded even when called via --register-default-apps (without GUI init).
		_, _ = purego.Dlopen("/System/Library/Frameworks/Foundation.framework/Foundation", purego.RTLD_GLOBAL|purego.RTLD_LAZY)

		resolveSym := func(lib uintptr, name string) (uintptr, error) {
			s, serr := purego.Dlsym(lib, name)
			if serr != nil {
				s, serr = purego.Dlsym(purego.RTLD_DEFAULT, name)
			}
			return s, serr
		}

		cfRelSym, err := resolveSym(cfLib, "CFRelease")
		if err != nil {
			darwinLSSymErr = fmt.Errorf("resolve CFRelease: %w", err)
			return
		}
		lsSetSym, err := resolveSym(csLib, "LSSetDefaultRoleHandlerForContentType")
		if err != nil {
			darwinLSSymErr = fmt.Errorf("resolve LSSetDefaultRoleHandlerForContentType: %w", err)
			return
		}
		lsRegSym, _ := resolveSym(csLib, "LSRegisterURL")
		utTagSym, _ := resolveSym(csLib, "UTTypeCreatePreferredIdentifierForTag")

		purego.RegisterFunc(&darwinCFRelease, cfRelSym)
		purego.RegisterFunc(&darwinLSSetDefaultHandler, lsSetSym)
		if lsRegSym != 0 {
			purego.RegisterFunc(&darwinLSRegisterURL, lsRegSym)
		}
		if utTagSym != 0 {
			purego.RegisterFunc(&darwinUTTypeForTag, utTagSym)
		}
	})
	return darwinLSSymErr
}

func findDarwinAppBundlePaths() []string {
	seen := make(map[string]bool)
	var out []string
	addIfApp := func(p string) {
		p = filepath.Clean(strings.TrimSpace(p))
		if p == "" || seen[p] || !strings.HasSuffix(strings.ToLower(p), ".app") {
			return
		}
		if st, err := os.Stat(p); err == nil && st.IsDir() {
			seen[p] = true
			out = append(out, p)
		}
	}
	if exe := currentNormalizedExecPath(); exe != "" {
		dir := filepath.Dir(exe)
		for i := 0; i < 5; i++ {
			if strings.HasSuffix(strings.ToLower(dir), ".app") {
				addIfApp(dir)
				break
			}
			parent := filepath.Dir(dir)
			if parent == dir {
				break
			}
			dir = parent
		}
	}
	addIfApp("/Applications/AirOffice.app")
	return out
}

func registerPlatformDefaultFileAssociations() (int, string, error) {
	if err := initDarwinLaunchServices(); err != nil {
		return 0, "", err
	}

	var registered int
	var bundleIDStr = "app.airoffice.desktop"

	darwinAutorelease(func() {
		// 1. Register AirOffice.app bundle with LaunchServices so updated Info.plist UTIs are active immediately
		lsRegBin := "/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister"
		for _, appPath := range findDarwinAppBundlePaths() {
			if darwinLSRegisterURL != nil {
				if u := objcCls("NSURL").Send(objcSel("fileURLWithPath:"), nsStr(appPath)); u != 0 {
					_ = darwinLSRegisterURL(uintptr(u), 1)
				}
			}
			if _, serr := os.Stat(lsRegBin); serr == nil {
				_ = exec.Command(lsRegBin, "-f", appPath).Run()
			}
		}

		// Resolve actual bundle identifier if running inside .app bundle
		if mb := objcCls("NSBundle").Send(objcSel("mainBundle")); mb != 0 {
			if bidObj := mb.Send(objcSel("bundleIdentifier")); bidObj != 0 {
				if s := strings.TrimSpace(cStr(bidObj.Send(objcSel("UTF8String")))); s != "" {
					bundleIDStr = s
				}
			}
		}

		bundleIDNS := nsStr(bundleIDStr)
		extTagClassNS := nsStr("public.filename-extension")
		seen := make(map[string]bool)

		claimUTI := func(uti string, utiRef uintptr) {
			u := strings.TrimSpace(uti)
			if u == "" || seen[u] || darwinGenericBlockedUTIs[u] {
				return
			}
			seen[u] = true
			if utiRef == 0 {
				utiRef = uintptr(nsStr(u))
			}
			if status := darwinLSSetDefaultHandler(utiRef, kLSRolesAll, uintptr(bundleIDNS)); status == 0 {
				registered++
			}
		}

		// 2. Set AirOffice as default handler for all canonical Office / PDF / Markdown / Data UTIs
		for _, uti := range darwinCanonicalUTIs {
			claimUTI(uti, 0)
		}

		// 3. Also dynamically resolve each extension's active UTI on this Mac (covers dyn.* UTIs on fresh macOS!)
		if darwinUTTypeForTag != nil {
			for _, rawExt := range defaultAssociatedExtensions {
				ext := strings.TrimPrefix(strings.ToLower(strings.TrimSpace(rawExt)), ".")
				if ext == "" {
					continue
				}
				ref := darwinUTTypeForTag(uintptr(extTagClassNS), uintptr(nsStr(ext)), 0)
				if ref != 0 {
					utiStr := strings.TrimSpace(cStr(objc.ID(ref).Send(objcSel("UTF8String"))))
					claimUTI(utiStr, ref)
					darwinCFRelease(ref)
				}
			}
		}
	})

	msg := fmt.Sprintf("已将 AirOffice 设为 macOS 默认打开应用（已接管 %d 项 Word / Excel / PPT / PDF / Markdown / JSON / CSV / SQL 类型）", registered)
	return registered, msg, nil
}
