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


def mode(name):
    overlay = "com.android.internal.systemui.navbar." + name
    adb("shell", "cmd", "overlay", "enable-exclusive", "--user", "0", "--category", overlay)
    assert eventually(lambda: re.search(r"\[x\]\s+" + re.escape(overlay), adb("shell", "cmd", "overlay", "list", "--user", "0"))), "Navigation overlay not enabled"
    if name == "gestural":
        assert eventually(lambda: adb("shell", "settings", "get", "secure", "navigation_mode") == "2"), "Gesture mode inactive"
    time.sleep(2)


def gesture(left=True):
    size = adb("shell", "wm", "size")
    w, h = map(int, re.findall(r"(\d+)x(\d+)", size)[-1])
    # Cross the edge touch slop before Android's long-press timeout on small AVDs.
    start_x, end_x = (3, w*2//3) if left else (w-4, w//3)
    adb("shell", "input", "touchscreen", "swipe", str(start_x), str(h//2),
        str(end_x), str(h//2), "300")
    time.sleep(2)
    dump = adb("shell", "dumpsys", "activity", "service", "com.android.systemui/.SystemUIService", "EdgeBackGestureHandler")
    print("\n".join(line for line in dump.splitlines() if "gesture" in line.lower() or "back" in line.lower())[-1400:], flush=True)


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
    if action is gesture and foreground():
        gesture(left=False)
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
    # One Back must reach the save prompt or launcher without an automatic keyboard.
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
    gesture()
    if find(EDIT, editable=True) is not None and find(DIALOG) is None:
        gesture(left=False)
    if eventually(lambda: find(DIALOG) is not None, 5):
        tap(require(SAVE))
    require(DOC)
    exit_checked(gesture)
    print("PASS: edge gesture returns to launcher and exits application", flush=True)


if __name__ == "__main__":
    main(*sys.argv[1:])
