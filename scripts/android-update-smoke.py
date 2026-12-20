#!/usr/bin/env python3
"""Real APK upgrade and navigation smoke test, intended for a disposable Android emulator."""
import re
import subprocess
import sys
import time
import xml.etree.ElementTree as ET

PKG = "io.github.jkusa87art.office"
DRAFT = "PAKERUPDATESMOKE"
EDIT = "PAKERBACKSMOKE"
DOC = r"Dokumenty by Paker|Documents by Paker|Writer by Paker"
DIALOG = r"Niezapisane zmiany|Unsaved changes"
CANCEL = r"^(Anuluj|Cancel)$"
SAVE = r"^(Zachowaj szkic|Keep draft|Save draft)$"


def adb(*args):
    return subprocess.check_output(["adb", *args], text=True, stderr=subprocess.STDOUT, timeout=90).strip()


def eventually(test, seconds=25):
    deadline = time.monotonic() + seconds
    last = None
    while time.monotonic() < deadline:
        try:
            last = test()
            if last:
                return last
        except (subprocess.SubprocessError, ET.ParseError):
            pass
        time.sleep(1)
    return None


def view():
    adb("shell", "uiautomator", "dump", "/sdcard/paker-smoke.xml")
    return ET.fromstring(adb("exec-out", "cat", "/sdcard/paker-smoke.xml"))


def find(pattern, editable=False):
    for node in view().iter("node"):
        if node.get("package") != PKG:
            continue
        if editable and node.get("class") != "android.widget.EditText":
            continue
        if any(re.search(pattern, node.get(k, ""), re.I) for k in ("text", "content-desc", "resource-id")):
            return node
    return None


def require(pattern, editable=False, seconds=25):
    result = eventually(lambda: (node,) if (node := find(pattern, editable)) is not None else None, seconds)
    if result is None:
        raise AssertionError(f"UI element not found: {pattern}")
    return result[0]


def tap(node):
    x1, y1, x2, y2 = map(int, re.findall(r"\d+", node.get("bounds", "")))
    assert x2 > x1 and y2 > y1, "Element has no visible bounds"
    adb("shell", "input", "tap", str((x1+x2)//2), str((y1+y2)//2))


def start():
    adb("shell", "monkey", "-p", PKG, "-c", "android.intent.category.LAUNCHER", "1")
    require(DOC)


def edit_title(marker, previous=r"Dokument bez nazwy|Untitled document|document title"):
    tap(require(previous, editable=True))
    adb("shell", "input", "text", marker)
    require(marker, editable=True)


def back():
    adb("shell", "input", "keyevent", "4")


def keyboard_visible():
    state = adb("shell", "dumpsys", "input_method")
    return bool(re.search(r"\b(?:mInputShown|isInputViewShown|mIsInputViewShown)=true\b", state))


def dismiss_keyboard():
    if keyboard_visible():
        print("Dismissing visible IME before navigating", flush=True)
        back()
        assert eventually(lambda: not keyboard_visible(), 5), "Keyboard still visible"


def mode(name):
    overlay = "com.android.internal.systemui.navbar." + name
    adb("shell", "cmd", "overlay", "enable-exclusive", "--user", "0", "--category", overlay)
    assert eventually(lambda: re.search(r"\[x\]\s+" + re.escape(overlay), adb("shell", "cmd", "overlay", "list", "--user", "0"))), "Navigation overlay not enabled"
    time.sleep(2)


def gesture():
    size = adb("shell", "wm", "size")
    w, h = map(int, re.findall(r"(\d+)x(\d+)", size)[-1])
    adb("shell", "input", "swipe", "0", str(h//2), str(w//2), str(h//2), "500")


def foreground():
    lines = adb("shell", "dumpsys", "activity", "activities").splitlines()
    current = [line for line in lines if "topResumedActivity" in line or "mResumedActivity" in line]
    return bool(current) and any(PKG in line for line in current)


def exit_checked(action):
    assert foreground(), "Office not in foreground before Back"
    action()
    def left():
        lines = adb("shell", "dumpsys", "activity", "activities").splitlines()
        current = [line for line in lines if "topResumedActivity" in line or "mResumedActivity" in line]
        return bool(current) and all(PKG not in line for line in current)
    assert eventually(left), "Back did not leave Office"


def main(old, new):
    mode("threebutton")
    assert "Success" in adb("install", old)
    start()
    tap(require(DOC))
    edit_title(DRAFT)
    time.sleep(3)  # legacy autosave debounce
    adb("shell", "am", "force-stop", PKG)
    assert "Success" in adb("install", "-r", new), "In-place APK upgrade failed"
    start()
    tap(require(DOC))
    require(DRAFT, editable=True)
    print("PASS: signed APK upgraded in place; old draft retained", flush=True)

    edit_title(EDIT, DRAFT)
    back()  # close soft keyboard if open
    if not eventually(lambda: find(DIALOG) is not None, 4):
        back()
    require(DIALOG)
    tap(require(CANCEL))
    require(EDIT, editable=True)
    back()
    require(DIALOG)
    tap(require(SAVE))
    require(DOC)
    tap(require(DOC))
    require(EDIT, editable=True)
    dismiss_keyboard()
    # The restored draft may itself be marked dirty: save again if prompted.
    back()
    if eventually(lambda: find(DIALOG) is not None, 4):
        tap(require(SAVE))
    require(DOC)
    exit_checked(back)
    print("PASS: button Back, cancel, save and reopen retained draft; launcher Back exits", flush=True)

    mode("gestural")
    start()
    tap(require(DOC))
    require(EDIT, editable=True)
    dismiss_keyboard()
    gesture()
    if eventually(lambda: find(DIALOG) is not None, 5):
        tap(require(SAVE))
    require(DOC)
    exit_checked(gesture)
    print("PASS: edge gesture returns to launcher and exits application", flush=True)


if __name__ == "__main__":
    main(*sys.argv[1:])
