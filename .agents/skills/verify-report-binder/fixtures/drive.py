"""Drive the delivered ReportBinder against generated, one-page source documents."""
import base64
import ctypes
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import time
from urllib.error import HTTPError
from urllib.parse import quote, urlsplit
from urllib.request import Request, urlopen

from docx import Document
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject
from websocket import WebSocketConnectionClosedException, create_connection

WORK = Path(os.environ["RB_VERIFY_WORK"])
RELEASE = Path(os.environ["RB_VERIFY_RELEASE"])
EVIDENCE = Path(os.environ["RB_VERIFY_EVIDENCE"])
LOCAL = WORK / "local"
PACK = "Synthetic Fast"
MARKERS = ("ReportBinderExcel", "ReportBinderWord", "ReportBinderSlides", "ReportBinderPdf")


def require(condition, message):
    if not condition:
        raise RuntimeError(message)


def wait(check, label, seconds=35):
    until = time.monotonic() + seconds
    while time.monotonic() < until:
        result = check()
        if result:
            return result
        time.sleep(0.25)
    raise RuntimeError("Timed out: " + label)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def create_sources(folder):
    folder.mkdir()
    book = Workbook()
    book.active.title = "1"
    book.active["A1"] = MARKERS[0]
    book.save(folder / "01 合成 & 100% (1).xlsx")
    doc = Document()
    doc.add_paragraph(MARKERS[1])
    doc.save(folder / "02.docx")
    slides = Presentation()
    slide = slides.slides.add_slide(slides.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text = MARKERS[2]
    slides.save(folder / "03.pptx")
    writer = PdfWriter()
    page = writer.add_blank_page(595, 842)
    page[NameObject("/Resources")] = DictionaryObject({
        NameObject("/Font"): DictionaryObject({NameObject("/F1"): DictionaryObject({
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        })}),
    })
    stream = DecodedStreamObject()
    stream.set_data(f"BT /F1 24 Tf 50 730 Td ({MARKERS[3]}) Tj ET".encode("ascii"))
    page.replace_contents(stream)
    with (folder / "04.pdf").open("wb") as target:
        writer.write(target)


class Browser:
    def __init__(self, address):
        self.socket = create_connection(address, timeout=30, suppress_origin=True)
        self.sequence = 0
        self.errors = []

    def call(self, command, **params):
        self.sequence += 1
        self.socket.send(json.dumps({"id": self.sequence, "method": command, "params": params}))
        while True:
            data = json.loads(self.socket.recv())
            event = data.get("method")
            if event == "Runtime.exceptionThrown" or (
                event == "Runtime.consoleAPICalled" and data["params"]["type"] == "error"
            ):
                self.errors.append(data["params"])
            if data.get("id") == self.sequence:
                require("error" not in data, f"CDP command failed: {command}")
                return data.get("result", {})

    def evaluate(self, expression):
        reply = self.call("Runtime.evaluate", expression=expression, returnByValue=True, awaitPromise=True)
        require("exceptionDetails" not in reply, "Browser script failed")
        return reply["result"].get("value")

    def click(self, selector):
        query = f"document.querySelector({json.dumps(selector)})"
        wait(lambda: self.evaluate(f"!!({query}?.offsetWidth && !{query}?.disabled)"), selector)
        self.evaluate(f"{query}.click()")

    def screenshot(self, label):
        directory = EVIDENCE / "screenshots"
        directory.mkdir(exist_ok=True)
        name = "F-02-" + label + ".png"
        profile = json.dumps(os.environ["USERPROFILE"])
        self.evaluate(f"""(() => {{
            const nodes = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
            window.rbMasked = [];
            for (let n = nodes.nextNode(); n; n = nodes.nextNode()) {{
                if (!n.nodeValue.includes({profile})) continue;
                window.rbMasked.push([n, n.nodeValue]);
                n.nodeValue = n.nodeValue.replaceAll({profile}, '%USERPROFILE%');
            }}
        }})()""")
        try:
            image = self.call("Page.captureScreenshot", format="png")
        finally:
            self.evaluate("window.rbMasked.forEach(([n,v])=>n.nodeValue=v); delete window.rbMasked")
        (directory / name).write_bytes(base64.b64decode(image["data"]))
        return "screenshots/" + name


def read_startup():
    shortcut = LOCAL / "logs" / "ReportBinder-workspace.url"
    if shortcut.exists():
        for line in shortcut.read_text(encoding="utf-8-sig").splitlines():
            if not line.startswith("URL="):
                continue
            url = line[4:]
            parts = urlsplit(url)
            require(parts.hostname == "127.0.0.1" and parts.scheme == "http", "Unexpected startup URL")
            try:
                with urlopen(f"{parts.scheme}://{parts.netloc}/api/ping", timeout=2) as result:
                    if json.load(result)["ok"]:
                        return url
            except OSError:
                pass
    return None


def feature(number, title, started, checks, evidence=None, hashes=None):
    return {
        "id": f"F-{number:02}", "name": title, "status": "PASS",
        "duration_ms": round((time.monotonic() - started) * 1000),
        "assertions_passed": len(checks), "checks": checks, "evidence_files": evidence or [], "output_sha256": hashes or {},
    }


def challenge_lock(http, paths, pack):
    target = "/api/v2/packs/" + pack
    lock = Path(paths["dataDir"]) / "workspace" / "locks" / "structure.lock"
    require(lock.is_relative_to(LOCAL), "Unexpected lock path")
    release = WORK / "unlock"
    env = dict(os.environ, RB_VERIFY_LOCK=str(lock), RB_VERIFY_UNLOCK=str(release))
    command = (
        "$ErrorActionPreference='Stop'; "
        "$handle=[IO.File]::Open($env:RB_VERIFY_LOCK,'OpenOrCreate','ReadWrite','None'); "
        "try { Write-Output LOCKED; while (!(Test-Path -LiteralPath $env:RB_VERIFY_UNLOCK)) "
        "{ Start-Sleep -Milliseconds 100 } } finally { $handle.Dispose() }"
    )
    patch = {"displayName": PACK + " recovered"}
    before = http("/api/v2/packs")["packs"]
    with subprocess.Popen(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", command],
        env=env, stdout=subprocess.PIPE, creationflags=subprocess.CREATE_NO_WINDOW,
    ) as holder:
        try:
            require(holder.stdout.readline().strip() == b"LOCKED", "Lock holder failed")
            try:
                http(target, patch, "PATCH", timeout=12)
            except HTTPError as error:
                detail = json.load(error)
                require(error.code in (400, 409, 500) and "ロック中" in detail["error"], "Wrong lock error")
            else:
                raise RuntimeError("Lock contention allowed an update")
            require(http("/api/v2/packs")["packs"] == before, "Pack changed under held lock")
        finally:
            release.touch()
            require(holder.wait(timeout=8) == 0, "Lock holder did not exit")
    http(target, patch, "PATCH")
    require(any(p["displayName"] == patch["displayName"] for p in http("/api/v2/packs")["packs"]),
            "Update failed after lock release")


def main():
    started = time.monotonic() - int(os.environ["RB_VERIFY_LAUNCH_MS"]) / 1000
    url = wait(read_startup, "startup HTTP ping", 60)
    parts = urlsplit(url)
    origin = f"{parts.scheme}://{parts.netloc}"
    token = parts.query.partition("=")[2]

    def http(path, body=None, method=None, timeout=20):
        payload = json.dumps(body).encode() if body is not None else None
        request = Request(origin + path, payload, method=method, headers={
            "X-ReportBinder-Token": token, "Content-Type": "application/json",
        })
        with urlopen(request, timeout=timeout) as result:
            if result.headers.get_content_type() == "application/pdf":
                return result.read()
            value = json.load(result)
        require(value.get("ok", True), f"HTTP operation failed: {path.split('?')[0]}")
        return value

    marker, = (LOCAL / "runtime" / "versions").glob("*/installed.json")
    installed = json.loads(marker.read_text(encoding="utf-8-sig"))
    require(installed["integrityVerified"] and installed["integrityFileCount"] > 0, "Installer integrity failed")
    integrity = RELEASE / "app" / "integrity-manifest.json"
    require(digest(integrity) == digest(marker.parent / "app" / integrity.name), "Manifest changed in transit")
    features = [feature(1, "Offline distribution", started,
                        ["All files MOTW 3", "Distribution CMD launched", "Install manifest verified", "HTTP ping"],
                        ["drive.out.log"], {integrity.name: digest(integrity)})]
    print("F-01 distribution started and integrity verified", flush=True)
    started = time.monotonic()
    folder = WORK / "sources"
    create_sources(folder)
    paths = http("/api/paths", {"submissionDir": str(folder)})["paths"]

    profile = WORK / "edge"
    edge = subprocess.Popen([
        os.environ["RB_VERIFY_EDGE"], "--headless=new", "--remote-debugging-port=0",
        "--disable-background-networking", "--disable-sync", "--no-first-run", "--no-default-browser-check",
        "--window-size=1440,960", f"--user-data-dir={profile}", "about:blank",
    ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW)
    browser = None
    control = None
    try:
        port_file = profile / "DevToolsActivePort"
        wait(port_file.exists, "Edge debugger")
        port_number, browser_path = port_file.read_text().splitlines()
        port = int(port_number)
        control = Browser(f"ws://127.0.0.1:{port}{browser_path}")
        with urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as result:
            tab = next(x for x in json.load(result) if x["type"] == "page")
        browser = Browser(tab["webSocketDebuggerUrl"])
        browser.call("Runtime.enable")
        browser.call("Page.enable")
        browser.call("Page.navigate", url=url)
        wait(lambda: browser.evaluate("document.querySelectorAll('[data-file-check]').length === 4"), "application startup")
        browser.click("#pack-menu-button")
        wait(lambda: browser.evaluate("!!document.querySelector('#pack-editor-name')?.offsetWidth"), "pack editor")
        browser.evaluate(f"document.querySelector('#pack-editor-name').value={json.dumps(PACK)}")
        browser.click("#pack-editor-save")
        packs = wait(lambda: [p for p in http("/api/v2/packs")["packs"] if p["displayName"] == PACK], "synthetic pack")
        pack = packs[0]["packId"]
        wait(lambda: browser.evaluate(f"document.querySelector('#active-pack-name')?.textContent.trim() === {json.dumps(PACK)}"), "active synthetic pack")
        browser.click('.nav-menu [data-view-nav="excel"]')
        wait(lambda: browser.evaluate("document.querySelectorAll('[data-file-check]').length === 4"), "four candidate rows")
        screenshots = [browser.screenshot("01-candidates")]
        browser.click("[data-select-all-files]")
        browser.click("#register-selected-btn")
        wait(lambda: browser.evaluate("document.querySelectorAll('[data-workbook-row]').length === 4"), "four registered rows")
        screenshots.append(browser.screenshot("02-registered"))
        sources = http("/api/v2/state")["structure"]["sources"]
        for source in sources:
            http("/api/v2/sources/" + source["sourceId"], {"defaultTargetId": "main"}, "PATCH")
        browser.click("#render-selected-btn")
        print("F-02 Office conversion requested", flush=True)

        def rendered():
            state = http("/api/v2/state")["structure"]
            sources = [source for source in state["sources"] if source["packId"] == pack]
            if all(source["status"] not in ("new", "rendering") for source in sources):
                failures = [source["sourceType"] for source in sources if source["status"] == "render-error"]
                require(not failures, "Conversion failed: " + ", ".join(failures))
            items = [item for item in state["items"] if item["packId"] == pack]
            return items if len(items) == 4 else None

        wait(rendered, "four converted sources", 125)
        print("F-02 four source conversions verified", flush=True)
        browser.click('.nav-menu [data-view-nav="final"]')
        wait(lambda: browser.evaluate("!!document.querySelector('[data-final-build]')?.offsetWidth"), "final controls")
        screenshots.append(browser.screenshot("03-final-ready"))
        browser.click("[data-final-build]")

        def output_ready():
            targets = http("/api/v2/outputs/readiness?packId=" + quote(pack))["targets"]
            return targets["main"]["outputPdfExists"]

        wait(output_ready, "submitted PDF", 80)
        pdf = http("/api/v2/outputs/file", {"packId": pack, "targetId": "main"})
        saved_pdf = EVIDENCE / "synthetic-output.pdf"
        saved_pdf.write_bytes(pdf)
        reader = PdfReader(saved_pdf)
        require(len(reader.pages) == len(MARKERS), f"Wrong PDF page count: {len(reader.pages)}")
        require(bool(reader.outline), "Submitted PDF has no bookmarks")
        pages = [page.extract_text() for page in reader.pages]
        require(all(sum(marker in page for page in pages) == 1 for marker in MARKERS), "PDF text mismatch")
        wait(lambda: browser.evaluate("!!document.querySelector('[data-final-open]:not(.hidden)')?.offsetWidth"), "output displayed")
        screenshots.append(browser.screenshot("04-output"))
        require(not browser.errors, f"Browser errors: {len(browser.errors)}")
        features.append(feature(2, "Office and submitted PDF", started, [
            "Four registered formats", "Four converted sources", "Four PDF pages", "PDF bookmarks present",
            "Four expected markers extracted", "Browser console.error and exceptions: 0",
        ], screenshots + [saved_pdf.name], {saved_pdf.name: digest(saved_pdf)}))
        print("F-02 submitted PDF inspected: 4 pages, bookmarks, 4 text markers, 0 browser errors", flush=True)
        started = time.monotonic()
        challenge_lock(http, paths, pack)
        print("F-03 lock rejection and recovery verified", flush=True)
    except Exception:
        if browser:
            browser.screenshot("failed")
            summary = browser.evaluate("document.querySelector('#message-title')?.textContent || ''")
            if summary:
                print(summary, flush=True)
        raise
    finally:
        try:
            if browser:
                browser.socket.close()
            if control:
                try:
                    control.call("Browser.close")
                except WebSocketConnectionClosedException:
                    pass
                finally:
                    control.socket.close()
            try:
                edge.wait(timeout=20)
            except subprocess.TimeoutExpired:
                raise RuntimeError("Dedicated Edge did not exit after Browser.close") from None
        finally:
            server_pid = int((LOCAL / "logs" / "server-workspace-latest.pid").read_text(encoding="utf-8-sig"))
            kernel = ctypes.WinDLL("kernel32", use_last_error=True)
            kernel.OpenProcess.restype = ctypes.c_void_p
            handle = kernel.OpenProcess(0x00100000, False, server_pid)
            require(bool(handle), "Could not acquire isolated server process handle")
            try:
                http("/api/shutdown", {"reason": "verify-fast"})
                require(kernel.WaitForSingleObject(ctypes.c_void_p(handle), 20000) == 0, "Server did not exit")
            finally:
                kernel.CloseHandle(ctypes.c_void_p(handle))
    features.append(feature(3, "Lock and shutdown", started, [
        "Held lock rejected update", "No partial mutation", "Update succeeded after release", "HTTP shutdown and Edge exit",
    ], ["drive.out.log"]))
    entrypoint = "%TEMP%/" + RELEASE.relative_to(WORK.parent).as_posix() + "/資料をPDFにまとめる.cmd"
    (EVIDENCE / "features.json").write_text(json.dumps({"entrypoint": entrypoint, "features": features}), encoding="utf-8")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        if isinstance(error, HTTPError):
            print(f"HTTP request failed: {error.code}", file=sys.stderr)
        else:
            print(str(error).replace(str(WORK), "%TEMP%/" + WORK.name), file=sys.stderr)
        sys.exit(20 if str(error) == "Timed out: startup HTTP ping" else 30)
