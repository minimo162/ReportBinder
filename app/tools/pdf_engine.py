"""ReportBinder vector PDF import and composition. Only decode structural streams."""
import sys
sys.dont_write_bytecode = True

import base64
import json
import os
import re
import tempfile
import zlib
from pathlib import Path
from typing import NamedTuple


class PdfError(ValueError):
    def __init__(self, detail, code="CORRUPT_PDF"):
        super().__init__(detail)
        self.code = code


def require(ok, detail):
    if not ok:
        raise PdfError(detail)


class Ref(NamedTuple):
    number: int
    generation: int = 0


class Stream(NamedTuple):
    attrs: dict
    data: bytes


# Retain strings, names, and non-integer scalars in their original PDF syntax.
SPACE = re.compile(rb"(?:[\0\t\n\f\r ]++|%[^\r\n]*)*")
TOKEN = re.compile(rb"/?[^\0\t\n\f\r ()<>\[\]/%]++|/|<<|>>|\[|\]|<|\(")
REFERENCE = re.compile(rb"\s+(\d+)\s+R\b")
PARENS = re.compile(rb"[()\\]")


class Parser:
    def __init__(self, data, pos=0):
        self.data, self.pos = data, pos

    def token(self):
        start = SPACE.match(self.data, self.pos).end()
        match = TOKEN.match(self.data, start)
        require(match, f"Missing token at {start}")
        self.pos = match.end()
        return match[0]

    def value(self, token=None):
        t = token or self.token()
        if t == b"<<":
            obj = {}
            while (key := self.token()) != b">>":
                require(key.startswith(b"/"), "Dictionary key")
                obj[self.value(key)] = self.value()
            return obj
        if t == b"[":
            items = []
            while (part := self.token()) != b"]":
                items.append(self.value(part))
            return items
        if t == b"(":
            start = self.pos - 1
            depth = 1
            while depth:
                match = PARENS.search(self.data, self.pos)
                require(match, "Unclosed string")
                self.pos = match.end() + (match[0] == b"\\")
                depth += (match[0] == b"(") - (match[0] == b")")
            return self.data[start:self.pos]
        if t == b"<":
            start = self.pos - 1
            self.pos = self.data.index(b">", start) + 1
            return self.data[start:self.pos]
        if t.startswith(b"/"):
            return re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m[1], 16)]), t)
        if t.isdigit():
            if match := REFERENCE.match(self.data, self.pos):
                self.pos = match.end()
                return Ref(int(t), int(match[1]))
            return int(t)
        require(t in (b"null", b"true", b"false") or re.fullmatch(rb"[+-]?(?:\d+\.?\d*|\.\d+)", t), "Invalid object")
        return t


def predict(data, params):
    pred = params.get(b"/Predictor", 1)
    if pred == 1:
        return data
    colors = params.get(b"/Colors", 1)
    bits = params.get(b"/BitsPerComponent", 8)
    count = params.get(b"/Columns", 1) * colors
    width = (count * bits + 7) // 8
    stride = (colors * bits + 7) // 8
    require(0 < stride <= width <= len(data) and bits in (1, 2, 4, 8, 16), "Predictor dimensions")
    if pred == 2:
        require(len(data) % width == 0, "TIFF rows")
        out = bytearray()
        mask = (1 << bits) - 1
        for offset in range(0, len(data), width):
            row = bytearray(data[offset:offset + width])
            for i in range(colors, count):
                if bits == 16:
                    j = i * 2
                    k = j - stride
                    v = int.from_bytes(row[j:j+2]) + int.from_bytes(row[k:k+2])
                    row[j:j+2] = (v & mask).to_bytes(2)
                else:
                    j, a = divmod(i * bits, 8)
                    k, b = divmod((i - colors) * bits, 8)
                    shift = 8 - bits - a
                    v = (row[j] >> shift) + (row[k] >> (8 - bits - b))
                    row[j] = (row[j] & ~(mask << shift)) | ((v & mask) << shift)
            out.extend(row)
        return bytes(out)
    if not 10 <= pred <= 15:
        raise PdfError("Predictor", "UNSUPPORTED_PDF")
    require(len(data) % (width + 1) == 0, "PNG rows")
    prev = bytes(width)
    out = bytearray()
    for offset in range(0, len(data), width + 1):
        kind = data[offset]
        require(kind <= 4, "PNG filter")
        row = bytearray(data[offset+1:offset+1+width])
        for i, v in enumerate(row):
            a = row[i-stride] if i >= stride else 0
            b = prev[i]
            c = prev[i-stride] if i >= stride else 0
            if kind == 4:
                p = a + b - c
                delta = min((a, b, c), key=lambda x: abs(p-x))
            else:
                delta = (0, a, b, (a+b)//2)[kind]
            row[i] = (v + delta) & 255
        out.extend(row)
        prev = row
    return bytes(out)


def decode(stream):
    attrs, data = stream
    filters = attrs.get(b"/Filter", [])
    params = attrs.get(b"/DecodeParms", [])
    if not isinstance(params, list):
        params = [params]
    for i, name in enumerate(filters if isinstance(filters, list) else [filters]):
        if name in (b"/FlateDecode", b"/Fl"):
            data = zlib.decompress(data)
            if i < len(params) and isinstance(params[i], dict):
                data = predict(data, params[i])
        elif name in (b"/ASCIIHexDecode", b"/AHx"):
            raw = b"".join(data.split()).rstrip(b">")
            data = bytes.fromhex(raw.decode() + "0" * (len(raw) % 2))
        elif name in (b"/ASCII85Decode", b"/A85"):
            data = base64.a85decode(data.strip().removeprefix(b"<~").removesuffix(b"~>"))
        else:
            raise PdfError(str(name), "UNSUPPORTED_PDF")
    return data


class Document:
    def __init__(self, path):
        self.data = Path(path).read_bytes()
        self.index, self.objects, self.groups = {}, {}, {}
        self.pages = []
        # Ignore trailing bytes, but never roll back a broken incremental xref.
        tail = self.data[-65536:]
        end = next(reversed(list(re.finditer(rb"startxref\s+(\d+)\s+%%EOF", tail))), None)
        require(end and b"%PDF-" in self.data[:1024], "Invalid PDF header or trailer")
        offset = int(end[1])
        root = None
        visited = set()
        while offset:
            require(offset not in visited and 0 < offset < len(self.data), "Invalid Prev")
            visited.add(offset)
            entries = {}
            if self.data.startswith(b"xref", offset):
                p = Parser(self.data, offset + 4)
                while (start := p.token()) != b"trailer":
                    first, size = int(start), int(p.token())
                    for n in range(first, first + size):
                        pos, gen, flag = int(p.token()), int(p.token()), p.token()
                        require(flag in (b"n", b"f"), "Bad xref")
                        entries[n] = (int(flag == b"n"), pos, gen)
                trailer = p.value()
                self.check(trailer)
                if b"/XRefStm" in trailer:
                    self.xref(trailer[b"/XRefStm"], entries)
            else:
                trailer = self.xref(offset, entries)
            for n, entry in entries.items():
                self.index.setdefault(n, entry)
            root = root or trailer.get(b"/Root")
            offset = trailer.get(b"/Prev")
        for n in {pos for kind, pos, _ in self.index.values() if kind == 2}:
            self.group(Ref(n))
        catalog = self.get(root)
        require(isinstance(catalog, dict), "Missing catalog")
        self.walk(catalog[b"/Pages"], {}, set())
        require(self.pages, "Empty document")

    @staticmethod
    def check(attrs):
        if b"/Encrypt" in attrs:
            raise PdfError("Encrypt", "ENCRYPTED_PDF")

    def indirect(self, offset, ref=None):
        p = Parser(self.data, offset)
        actual = Ref(int(p.token()), int(p.token()))
        require((not ref or actual == ref) and p.token() == b"obj", "Object mismatch")
        obj = p.value()
        end = p.token()
        if end == b"stream":
            line = re.compile(rb"[ \t]*(?:\r\n?|\n)").match(self.data, p.pos)
            length = self.get(obj[b"/Length"])
            require(line and isinstance(length, int), "Stream length")
            p.pos = line.end() + length
            obj = Stream(obj, self.data[line.end():p.pos])
            require(p.token() == b"endstream", "Stream end")
            end = p.token()
        require(end == b"endobj", "Object end")
        return obj

    def xref(self, offset, entries):
        stream = self.indirect(offset)
        attrs = stream.attrs
        self.check(attrs)
        require(attrs[b"/Type"] == b"/XRef", "Missing XRef")
        data = decode(stream)
        widths = attrs[b"/W"]
        spans = attrs.get(b"/Index", [0, attrs[b"/Size"]])
        require(len(widths) == 3 and sum(widths) and len(spans) % 2 == 0, "XRef dimensions")
        cursor = 0
        for first, size in zip(spans[::2], spans[1::2]):
            require(cursor + size * sum(widths) <= len(data), "Short xref")
            for n in range(first, first + size):
                fields = []
                for w in widths:
                    fields.append(int.from_bytes(data[cursor:cursor+w]))
                    cursor += w
                if not widths[0]:
                    fields[0] = 1
                entries[n] = tuple(fields)
        return attrs

    def group(self, ref):
        if ref not in self.groups:
            stream = self.get(ref)
            attrs = stream.attrs
            require(attrs[b"/Type"] == b"/ObjStm", "Missing ObjStm")
            data = decode(stream)
            header = Parser(data)
            offsets = [(int(header.token()), attrs[b"/First"] + int(header.token()))
                       for _ in range(attrs[b"/N"])]
            self.groups[ref] = data, offsets
            if b"/Extends" in attrs:
                self.group(attrs[b"/Extends"])
        return self.groups[ref]

    def get(self, ref):
        if not isinstance(ref, Ref):
            return ref
        if ref not in self.objects:
            # ISO 32000-1 7.3.10: an undefined reference denotes the null object.
            kind, pos, field = self.index.get(ref.number, (0, 0, 0))
            if kind == 0 or (kind == 1 and field != ref.generation) or (kind == 2 and ref.generation):
                return b"null"
            if kind == 1:
                obj = self.indirect(pos, ref)
            else:
                require(kind == 2, "Invalid reference")
                data, offsets = self.group(Ref(pos))
                number, at = offsets[field]
                require(number == ref.number, "Object stream index")
                obj = Parser(data, at).value()
            self.objects[ref] = obj
        return self.objects[ref]

    def walk(self, ref, inherited, seen):
        require(ref not in seen, "Page tree cycle")
        seen.add(ref)
        node = self.get(ref)
        require(isinstance(node, dict), "Missing page tree node")
        page = {**inherited, **node}
        if node[b"/Type"] == b"/Pages":
            props = {k: page[k] for k in (b"/Resources", b"/MediaBox", b"/CropBox", b"/Rotate") if k in page}
            for child in self.get(node[b"/Kids"]):
                self.walk(child, props, seen)
            return
        require(node[b"/Type"] == b"/Page", "Invalid page")
        self.meta(page)
        for item in self.contents(page):
            require(isinstance(self.get(item), Stream), "Bad page contents")
        self.pages.append(page)

    def contents(self, page):
        source = page.get(b"/Contents", [])
        items = self.get(source)
        return items if isinstance(items, list) else ([] if items == b"null" else [source])

    def meta(self, page):
        def box(key):
            values = [float(self.get(x)) for x in self.get(page[key])]
            require(len(values) == 4, "Page box")
            return values
        media = box(b"/MediaBox")
        crop = box(b"/CropBox") if b"/CropBox" in page else media
        rotation = int(self.get(page.get(b"/Rotate", 0))) % 360
        require(rotation % 90 == 0, "Rotation")
        return dict(mediaBox=media, cropBox=crop, rotate=rotation)


def encode(obj):
    if isinstance(obj, Ref):
        return b"%d 0 R" % obj.number
    if isinstance(obj, Stream):
        return encode({**obj.attrs, b"/Length": len(obj.data)}) + b"\nstream\n" + obj.data + b"\nendstream"
    if isinstance(obj, dict):
        return b"<< " + b" ".join(encode(k) + b" " + encode(v) for k, v in obj.items()) + b" >>"
    if isinstance(obj, list):
        return b"[" + b" ".join(map(encode, obj)) + b"]"
    if isinstance(obj, int):
        return str(obj).encode()
    if obj.startswith(b"/"):
        return b"/" + re.sub(rb"[^!-~]|[#%()/<>\[\]]", lambda m: b"#%02X" % m[0][0], obj[1:])
    return obj


class Writer:
    def __init__(self):
        self.objects, self.pages, self.bookmarks = [], [], []
        self.copied = {}
        self.parent = self.add({})

    def add(self, obj):
        self.objects.append(obj)
        return Ref(len(self.objects))

    def copy(self, doc, obj):
        if isinstance(obj, Ref):
            key = doc, obj
            if key not in self.copied:
                target = doc.get(obj)
                if target == b"null":
                    return b"null"
                if isinstance(target, dict) and target.get(b"/Type") in (b"/Page", b"/Pages", b"/Catalog"):
                    return b"null"
                ref = self.copied[key] = self.add(b"null")
                self.objects[ref.number-1] = self.copy(doc, target)
            return self.copied[key]
        if isinstance(obj, Stream):
            attrs = {k: v for k, v in obj.attrs.items() if k != b"/Length"}
            return Stream(self.copy(doc, attrs), obj.data)
        if isinstance(obj, dict):
            return {k: self.copy(doc, v) for k, v in obj.items()
                    if k not in (b"/StructParent", b"/StructParents")}
        if isinstance(obj, list):
            return [self.copy(doc, v) for v in obj]
        return obj

    def annotations(self, doc, source):
        result = []
        try:
            items = doc.get(source.get(b"/Annots", []))
            if not isinstance(items, list):
                return result
        except (LookupError, ValueError, TypeError, AttributeError, RecursionError):
            return result
        for item in items:
            try:
                annot = dict(doc.get(item))
                for k in (b"/P", b"/Parent", b"/Popup", b"/AA", b"/IRT", b"/Dest"):
                    annot.pop(k, None)
                action = doc.get(annot.pop(b"/A", None))
                if isinstance(action, dict) and action.get(b"/S") == b"/URI" and b"/URI" in action:
                    annot[b"/A"] = {b"/S": b"/URI", b"/URI": action[b"/URI"]}
                elif annot.get(b"/Subtype") == b"/Link":
                    continue
                if b"/Rect" in annot:
                    result.append(self.add(self.copy(doc, annot)))
            except (LookupError, ValueError, TypeError, AttributeError, RecursionError):
                continue
        return result

    def page(self, doc, source, spec=None, style=None):
        page = self.copy(doc, {k: v for k, v in source.items()
                               if k not in (b"/Parent", b"/Annots", b"/B", b"/AA", b"/PieceInfo", b"/Thumb")})
        page[b"/Parent"] = self.parent
        self.pages.append(self.add(page))
        if annotations := self.annotations(doc, source):
            page[b"/Annots"] = annotations
        if spec is None:
            return
        number = len(self.pages)
        info = doc.meta(source)
        media, crop = info["mediaBox"], info["cropBox"]
        l, b, r, t = [(max if i < 2 else min)(media[i], crop[i]) for i in range(4)]
        require(l < r and b < t, "Empty visible box")
        # Basis and origin of upright display coordinates in PDF user space.
        x, y, ox, oy = [(1, 0, l, b), (0, 1, r, b), (-1, 0, r, t), (0, -1, l, t)][info["rotate"]//90]
        unit = float(doc.get(source.get(b"/UserUnit", 1)))
        shift = float(spec.get("punchShiftPt") or 0) * (1 if number % 2 else -1) / unit
        before = b"q\n" + (b"1 0 0 1 %.5f %.5f cm\n" % (x*shift, y*shift) if shift else b"")
        after = b"\nQ\n"
        if spec.get("numberingMode", "visible") == "visible":
            resources = dict(doc.get(source.get(b"/Resources", {})))
            fonts = dict(doc.get(resources.get(b"/Font", {})))
            name = b"/F_RB_PG"
            while name in fonts:
                name += b"_"
            fonts[name] = {b"/Type": b"/Font", b"/Subtype": b"/Type1", b"/BaseFont": b"/Helvetica"}
            resources[b"/Font"] = fonts
            page[b"/Resources"] = self.copy(doc, resources)
            size = float(style.get("fontSize", 8)) / unit
            bottom = float(style.get("bottomPt", 18)) / unit
            plain = style.get("format") == "plain"
            text = str(number) if plain else f"- {number} -"
            width = size * (0.556 * len(str(number)) + (0 if plain else 1.222))
            center = ((r-l if x else t-b) - width) / 2
            after += b"q BT %s %.5f Tf %d %d %d %d %.5f %.5f Tm (%s) Tj ET Q\n" % (
                name, size, x, y, -y, x, ox+x*center-y*bottom, oy+y*center+x*bottom, text.encode())
        page[b"/Contents"] = [self.add(Stream({}, before)), *self.copy(doc, doc.contents(source)),
                              self.add(Stream({}, after))]

    def save(self, path):
        require(self.pages, "No output pages")
        self.objects[0] = {b"/Type": b"/Pages", b"/Kids": self.pages, b"/Count": len(self.pages)}
        catalog = {b"/Type": b"/Catalog", b"/Pages": self.parent}
        if self.bookmarks:
            tree = {b"/Type": b"/Outlines", b"/Count": len(self.bookmarks)}
            parent = catalog[b"/Outlines"] = self.add(tree)
            prev = None
            for title, index in self.bookmarks:
                item = {b"/Title": b"<FEFF" + title.encode("utf-16-be").hex().encode() + b">",
                        b"/Parent": parent, b"/Dest": [self.pages[index], b"/Fit"]}
                ref = self.add(item)
                if prev:
                    prev[b"/Next"] = ref
                    item[b"/Prev"] = tree[b"/Last"]
                else:
                    tree[b"/First"] = ref
                tree[b"/Last"] = ref
                prev = item
        root = self.add(catalog)
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
            try:
                f.write(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
                offsets = []
                for n, obj in enumerate(self.objects, 1):
                    offsets.append(f.tell())
                    f.write(b"%d 0 obj\n" % n)
                    f.write(encode(obj))
                    f.write(b"\nendobj\n")
                start = f.tell()
                f.write(b"xref\n0 %d\n0000000000 65535 f \n" % (len(offsets)+1))
                for offset in offsets:
                    f.write(b"%010d 00000 n \n" % offset)
                f.write(b"trailer\n" + encode({b"/Size": len(offsets)+1, b"/Root": root}))
                f.write(b"\nstartxref\n%d\n%%%%EOF\n" % start)
                f.close()
                os.replace(f.name, path)
            finally:
                f.close()
                Path(f.name).unlink(missing_ok=True)


def load(path):
    return json.loads(Path(path).read_text("utf-8-sig"))


def execute(command, opts, cache):
    def document(path):
        key = Path(path).resolve()
        if key not in cache:
            cache[key] = Document(key)
        return cache[key]

    if command == "batch":
        jobs = load(opts["manifest"])
        return dict(results=[execute(j["command"], j, cache) for j in jobs])
    if command == "compose":
        manifest = load(opts["manifest"])
        writer = Writer()
        for spec in manifest["pages"]:
            doc = document(spec["sourcePdf"])
            first = int(spec.get("sourcePageStart") or 1)
            last = int(spec.get("sourcePageEnd") or len(doc.pages))
            require(1 <= first <= last <= len(doc.pages), "Composition range")
            if title := spec.get("bookmarkTitle"):
                writer.bookmarks.append((title, len(writer.pages)))
            for page in doc.pages[first-1:last]:
                writer.page(doc, page, spec, manifest.get("pageNumber", {}))
        writer.save(manifest["outputPdf"])
        return dict(pageCount=len(writer.pages))
    doc = document(opts["source"])
    count = len(doc.pages)
    if command == "inspect":
        return dict(pageCount=count, pages=[doc.meta(p) for p in doc.pages])
    if command == "split-batch":
        path = Path(opts["map"])
        if path.suffix.lower() == ".json":
            ranges = [(r["outputPdf"], int(r["start"]), int(r["count"])) for r in load(path)]
        else:
            ranges = [(name, int(start), int(size)) for name, start, size in
                      (line.split("\t") for line in path.read_text("utf-8-sig").splitlines() if line)]
    elif command == "split" and "directory" in opts:
        require(count <= 2000, "Page limit")
        ranges = [(Path(opts["directory"]) / f"page-{i}.pdf", i, 1) for i in range(1, count+1)]
    elif command == "split":
        ranges = [(opts["output"], int(opts.get("start", 1)), int(opts.get("count", 1)))]
    else:
        raise ValueError("Unknown command")
    require(ranges and all(1 <= a <= a+n-1 <= count for _, a, n in ranges), "Split range")
    for target, start, size in ranges:
        if count == 1 and "directory" in opts:
            Path(target).parent.mkdir(parents=True, exist_ok=True)
            Path(target).write_bytes(doc.data)
        else:
            writer = Writer()
            for page in doc.pages[start-1:start-1+size]:
                writer.page(doc, page)
            writer.save(target)
    return dict(pageCount=count, files=len(ranges))


if __name__ == "__main__":
    try:
        args = dict(zip((k.removeprefix("--") for k in sys.argv[2::2]), sys.argv[3::2], strict=True))
        result = dict(ok=True, **execute(sys.argv[1], args, {}))
    except Exception as exc:
        code = getattr(exc, "code", "IO_ERROR" if isinstance(exc, OSError) else "CORRUPT_PDF")
        message = ("PDFファイルを読み書きできません。保存先やファイルの使用状況を確認してください。"
                   if code == "IO_ERROR" else
                   "暗号化（保護）または非対応形式のPDFのため取り込めません。保護を解除するか、Edge／ブラウザで『PDFとして印刷』してから登録してください。")
        result = dict(ok=False, code=code, message=message, detail=f"{type(exc).__name__}: {exc}")
    print(json.dumps(result))
    sys.exit(0 if result["ok"] else 1)
