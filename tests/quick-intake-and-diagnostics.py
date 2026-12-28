#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""フォルダー選択からの取り込み・配置・診断を、起動した実サーバーで確かめる。

文字列の検査ではない。app/server.ps1 を powershell.exe で起動し、画面と同じHTTP要求を
送って、応答と保存結果を見る。原稿・管理データ・出力はすべて %TEMP% の下に作り、
成否にかかわらず最後に片付ける。

    python tests/quick-intake-and-diagnostics.py          すべて
    python tests/quick-intake-and-diagnostics.py 3 4b     番号のものだけ

Excelの無いPCでは、Excelの起動が要る確認だけを省略し、そう表示する。
環境変数 REPORTBINDER_TEST_ROOT に別のフォルダーを指定すると、そこの app/server.ps1 を
調べる（わざと壊した写しで、この検査が失敗することを確かめるときに使う）。
"""
import sys

sys.dont_write_bytecode = True

import contextlib
import ctypes
import hashlib
import http.client
import io
import json
import os
import re
import secrets
import shutil
import socket
import struct
import subprocess
import tempfile
import time
import traceback
import urllib.parse
import winreg
import zipfile
from ctypes import wintypes
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
ROOT = Path(os.environ.get('REPORTBINDER_TEST_ROOT') or REPO).resolve()
OUTPUT_LOCKED = '出力先のPDFが閲覧ソフト（EdgeやAcrobatなど）で開かれているため上書き保存できません。PDFを閉じてからもう一度「作成」を押してください。'
FOLDER_NOT_FOUND = '指定されたフォルダーが見つかりません。場所を確認してください。'
HINTS = {
    'ok': '',
    'open-in-app': '{app}で開かれている可能性があります。編集中の内容を反映するには上書き保存してください。',
    'locked': '別のアプリで使用中のため読み取れません。ファイルを閉じてから再度お試しください。',
    'empty': 'ファイルの中身が空（0バイト）のため取り込めません。',
    'missing': '元のファイルが見つかりません。移動または名前変更された場合は「付け替え」を行ってください。',
}
APP_NAMES = {'.xlsx': 'Excel', '.xlsm': 'Excel', '.docx': 'Word', '.pptx': 'PowerPoint'}


def hint_for(name, status):
    return HINTS[status].format(app=APP_NAMES.get(Path(name).suffix.lower(), ''))


# 画面の主メッセージに出してはいけないもの（例外の型名・HRESULT・.NETやPythonの英文）。
TECHNICAL = re.compile(r'Exception|HRESULT|0x[0-9A-Fa-f]{6,}|\bat line\b|argument\(s\)|個の引数を指定して|being used by another process|Traceback|元のエラー|(?:型|type) "System\.')


# ---------------------------------------------------------------- 合否の記録
class Checks:
    def __init__(self):
        self.passed = 0
        self.failures = []
        self.skipped = []

    def ok(self, condition, label, detail=''):
        if condition:
            self.passed += 1
            return True
        text = f'{label}' + (f' / {detail}' if detail != '' else '')
        self.failures.append(text)
        print('  NG ' + text)
        return False

    def equal(self, actual, expected, label):
        return self.ok(actual == expected, label, f'期待={expected!r} 実際={actual!r}')

    def skip(self, label):
        self.skipped.append(label)
        print('  省略 ' + label)


CHECK = Checks()


# ---------------------------------------------------------------- Windows の部品
kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
kernel32.CreateFileW.restype = wintypes.HANDLE
kernel32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.CreateJobObjectW.restype = wintypes.HANDLE
kernel32.CreateJobObjectW.argtypes = [wintypes.LPVOID, wintypes.LPCWSTR]
kernel32.AssignProcessToJobObject.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
kernel32.SetInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD]
kernel32.QueryInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD, wintypes.LPVOID]
kernel32.TerminateJobObject.argtypes = [wintypes.HANDLE, wintypes.UINT]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
kernel32.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
INVALID_HANDLE = wintypes.HANDLE(-1).value
SHARE_NONE, SHARE_READ = 0, 1


@contextlib.contextmanager
def held_open(path, share):
    """別のアプリがファイルを開いている状態を作る。share=0 は読み取りもさせない開き方。"""
    handle = kernel32.CreateFileW(str(path), 0x80000000, share, None, 3, 0x80, None)
    if handle == INVALID_HANDLE:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        yield
    finally:
        kernel32.CloseHandle(handle)


class OwnedProcesses:
    """このテストが起こしたプロセスだけを数え、終わらせるための入れ物（ジョブオブジェクト）。

    サーバーから起きる変換ワーカーやPythonも自動で入る。ExcelはCOMが別の親から起こすため、
    サーバーが REPORTBINDER_OFFICE_CLAIM_DIR に残す「自分のExcel」の記録で見分ける。
    PCで元から動いているExcelには触らない。
    """

    def __init__(self, claim_dir):
        self.claim_dir = Path(claim_dir)
        self.job = kernel32.CreateJobObjectW(None, None)
        # テスト自体が落ちても子プロセスを残さない（最後のハンドルが閉じたら終了させる）。
        limits = (ctypes.c_byte * 144)()
        struct.pack_into('<I', limits, 16, 0x2000)
        if not kernel32.SetInformationJobObject(self.job, 9, limits, 144):
            raise ctypes.WinError(ctypes.get_last_error())

    def add(self, process):
        if not kernel32.AssignProcessToJobObject(self.job, int(process._handle)):
            raise ctypes.WinError(ctypes.get_last_error())

    def active_count(self):
        accounting = (ctypes.c_byte * 48)()
        if not kernel32.QueryInformationJobObject(self.job, 1, accounting, 48, None):
            raise ctypes.WinError(ctypes.get_last_error())
        return struct.unpack_from('<I', accounting, 40)[0]

    def excel_handles(self):
        """記録にあり、まだ生きている自分のExcel。PIDの使い回しは開始時刻で見分ける。"""
        for claim in sorted(self.claim_dir.glob('EXCEL-*.txt')):
            handle = kernel32.OpenProcess(0x1001, False, int(claim.stem.split('-')[1]))
            if not handle:
                continue
            size = wintypes.DWORD(1024)
            name = ctypes.create_unicode_buffer(1024)
            times = [wintypes.FILETIME() for _ in range(4)]
            alive = (kernel32.QueryFullProcessImageNameW(handle, 0, name, ctypes.byref(size))
                     and kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]))
            started = (times[0].dwHighDateTime << 32) + times[0].dwLowDateTime
            exited = (times[1].dwHighDateTime << 32) + times[1].dwLowDateTime
            # .NET の Ticks は西暦1年、FILETIME は1601年から数える。
            claimed = int(claim.read_text(encoding='utf-8-sig').strip() or '0') - 504911232000000000
            if alive and exited == 0 and name.value.lower().endswith('\\excel.exe') and abs(started - claimed) < 10_000_000:
                yield handle
            else:
                kernel32.CloseHandle(handle)

    def remaining(self):
        handles = list(self.excel_handles())
        for handle in handles:
            kernel32.CloseHandle(handle)
        return self.active_count() + len(handles)

    def terminate(self):
        kernel32.TerminateJobObject(self.job, 1)
        for handle in self.excel_handles():
            kernel32.TerminateProcess(handle, 1)
            kernel32.CloseHandle(handle)


def excel_available():
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Excel.Application\CLSID'):
            return True
    except OSError:
        return False


# ---------------------------------------------------------------- 原稿ファイルを作る部品
def pdf_file(objects, trailer_extra=b''):
    body = io.BytesIO()
    body.write(b'%PDF-1.4\n%\xe2\xe3\xcf\xd3\n')
    offsets = []
    for number, content in enumerate(objects, 1):
        offsets.append(body.tell())
        body.write(b'%d 0 obj\n' % number + content + b'\nendobj\n')
    start = body.tell()
    body.write(b'xref\n0 %d\n0000000000 65535 f \n' % (len(objects) + 1))
    for offset in offsets:
        body.write(b'%010d 00000 n \n' % offset)
    body.write(b'trailer\n<< /Size %d /Root 1 0 R %s>>\nstartxref\n%d\n%%%%EOF\n' % (len(objects) + 1, trailer_extra, start))
    return body.getvalue()


def pdf_objects(pages, label):
    kids = b' '.join(b'%d 0 R' % (4 + index * 2) for index in range(pages))
    objects = [b'<< /Type /Catalog /Pages 2 0 R >>',
               b'<< /Type /Pages /Kids [%s] /Count %d >>' % (kids, pages),
               b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
    for index in range(pages):
        stream = f'BT /F1 28 Tf 72 700 Td ({label} p{index + 1}) Tj ET'.encode('ascii')
        objects.append(b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> >> /Contents %d 0 R >>' % (5 + index * 2))
        objects.append(b'<< /Length %d >>\nstream\n%s\nendstream' % (len(stream), stream))
    return objects


def write_pdf(path, pages=1, label='page'):
    Path(path).write_bytes(pdf_file(pdf_objects(pages, label)))


def write_password_pdf(path):
    """開くのにパスワードが要るPDF（標準セキュリティハンドラー、40ビットRC4）。"""
    pad = bytes.fromhex('28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A')

    def rc4(key, data):
        state, j, out = list(range(256)), 0, bytearray()
        for i in range(256):
            j = (j + state[i] + key[i % len(key)]) % 256
            state[i], state[j] = state[j], state[i]
        i = j = 0
        for value in data:
            i = (i + 1) % 256
            j = (j + state[i]) % 256
            state[i], state[j] = state[j], state[i]
            out.append(value ^ state[(state[i] + state[j]) % 256])
        return bytes(out)

    user, owner = (b'user-secret' + pad)[:32], (b'owner-secret' + pad)[:32]
    file_id, permissions = b'0123456789abcdef', -44
    owner_entry = rc4(hashlib.md5(owner).digest()[:5], user)
    key = hashlib.md5(user + owner_entry + struct.pack('<i', permissions) + file_id).digest()[:5]
    objects = pdf_objects(1, 'secret')
    objects.append(b'<< /Filter /Standard /V 1 /R 2 /O <%s> /U <%s> /P %d >>' % (owner_entry.hex().encode(), rc4(key, pad).hex().encode(), permissions))
    ident = file_id.hex().encode()
    Path(path).write_bytes(pdf_file(objects, b'/Encrypt %d 0 R /ID [<%s> <%s>] ' % (len(objects), ident, ident)))


def write_xlsx(path, sheets, chart_sheet=''):
    """sheets は (シート名, 表示するか) の並び。Excelが開ける最小構成のブックを作る。
    chart_sheet を渡すと、その名前のグラフシート（ワークシートではないシート）を最後に足す。"""
    main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    package = 'http://schemas.openxmlformats.org/package/2006'
    numbers = range(1, len(sheets) + 1)
    parts = {
        '[Content_Types].xml': f'<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' + ''.join(f'<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for n in numbers) + '</Types>',
        '_rels/.rels': f'<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        'xl/workbook.xml': f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>' + ''.join(f'<sheet name="{name}" sheetId="{n}"{"" if visible else " state=" + chr(34) + "hidden" + chr(34)} r:id="rId{n}"/>' for n, (name, visible) in zip(numbers, sheets)) + '</sheets></workbook>',
        'xl/_rels/workbook.xml.rels': f'<Relationships xmlns="{package}/relationships">' + ''.join(f'<Relationship Id="rId{n}" Type="{rel}/worksheet" Target="worksheets/sheet{n}.xml"/>' for n in numbers) + '</Relationships>',
    }
    for n, (name, _) in zip(numbers, sheets):
        parts[f'xl/worksheets/sheet{n}.xml'] = f'<worksheet xmlns="{main}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{name} の内容</t></is></c></row></sheetData></worksheet>'
    if chart_sheet:
        drawing, kind, n = 'http://schemas.openxmlformats.org/drawingml/2006', 'application/vnd.openxmlformats-officedocument', len(sheets) + 1
        link = lambda name, target: f'<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{rel}/{name}" Target="{target}"/></Relationships>'
        for part, end, extra in (
                ('[Content_Types].xml', '</Types>', f'<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="{kind}.spreadsheetml.chartsheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="{kind}.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="{kind}.drawingml.chart+xml"/>'),
                # 手前のシートが非表示だと、Excelは開くときに表示へ変えてしまう。グラフシートを手前にする。
                ('xl/workbook.xml', '<sheets>', f'<bookViews><workbookView activeTab="{n - 1}"/></bookViews>'),
                ('xl/workbook.xml', '</sheets>', f'<sheet name="{chart_sheet}" sheetId="{n}" r:id="rId{n}"/>'),
                ('xl/_rels/workbook.xml.rels', '</Relationships>', f'<Relationship Id="rId{n}" Type="{rel}/chartsheet" Target="chartsheets/sheet1.xml"/>')):
            parts[part] = parts[part].replace(end, extra + end)
        parts.update({
            'xl/chartsheets/sheet1.xml': f'<chartsheet xmlns="{main}" xmlns:r="{rel}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>',
            'xl/chartsheets/_rels/sheet1.xml.rels': link('drawing', '../drawings/drawing1.xml'),
            'xl/drawings/drawing1.xml': f'<d:wsDr xmlns:d="{drawing}/spreadsheetDrawing" xmlns:a="{drawing}/main"><d:absoluteAnchor><d:pos x="0" y="0"/><d:ext cx="9000000" cy="6000000"/><d:graphicFrame macro=""><d:nvGraphicFramePr><d:cNvPr id="2" name="g"/><d:cNvGraphicFramePr/></d:nvGraphicFramePr><d:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></d:xfrm><a:graphic><a:graphicData uri="{drawing}/chart"><c:chart xmlns:c="{drawing}/chart" xmlns:r="{rel}" r:id="rId1"/></a:graphicData></a:graphic></d:graphicFrame><d:clientData/></d:absoluteAnchor></d:wsDr>',
            'xl/drawings/_rels/drawing1.xml.rels': link('chart', '../charts/chart1.xml'),
            'xl/charts/chart1.xml': f'<c:chartSpace xmlns:c="{drawing}/chart"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>',
        })
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as archive:
        for part, text in parts.items():
            archive.writestr(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + text)


# ---------------------------------------------------------------- サーバー
class Server:
    def __init__(self, app_dir, work_dir, name, extra_env=None):
        self.base = Path(work_dir) / name
        self.temp = self.base / 'tmp'
        self.claims = self.base / 'own'
        self.config = self.base / 'cfg'
        for folder in (self.temp, self.claims, self.config):
            folder.mkdir(parents=True)
        self.token = secrets.token_hex(16)
        with socket.socket() as probe:
            probe.bind(('127.0.0.1', 0))
            self.port = probe.getsockname()[1]
        env = dict(os.environ)
        env.update({'REPORTBINDER_LOCAL_CONFIG_ROOT': str(self.config), 'REPORTBINDER_NO_BROWSER': '1',
                    'REPORTBINDER_OFFICE_CLAIM_DIR': str(self.claims), 'TEMP': str(self.temp), 'TMP': str(self.temp)})
        env.update(extra_env or {})
        self.owned = OwnedProcesses(self.claims)
        self.log_path = self.base / 'server.log'
        self.log = open(self.log_path, 'wb')
        self.process = subprocess.Popen(
            ['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(Path(app_dir) / 'server.ps1'),
             '-Mode', 'ja', '-Port', str(self.port), '-Token', self.token, '-NoOpen'],
            stdin=subprocess.DEVNULL, stdout=self.log, stderr=subprocess.STDOUT, env=env, cwd=str(self.base),
            creationflags=0x08000000)
        self.owned.add(self.process)

    def request(self, method, path, body=None, timeout=300):
        connection = http.client.HTTPConnection('127.0.0.1', self.port, timeout=timeout)
        try:
            headers = {'X-ReportBinder-Token': self.token}
            data = None
            if body is not None:
                data = json.dumps(body, ensure_ascii=False).encode('utf-8')
                headers['Content-Type'] = 'application/json; charset=utf-8'
            connection.request(method, path, body=data, headers=headers)
            response = connection.getresponse()
            return response.status, json.loads(response.read().decode('utf-8'))
        finally:
            connection.close()

    def get(self, path, **query):
        status, data = self.request('GET', path + ('?' + urllib.parse.urlencode(query) if query else ''))
        if status != 200:
            raise AssertionError(f'GET {path} が {status}: {data}')
        return data

    def post(self, path, body, expect=200):
        status, data = self.request('POST', path, body)
        if status != expect:
            raise AssertionError(f'POST {path} が {status}（期待 {expect}）: {json.dumps(data, ensure_ascii=False)[:1500]}')
        return data

    def patch(self, path, body, expect=200):
        status, data = self.request('PATCH', path, body)
        if status != expect:
            raise AssertionError(f'PATCH {path} が {status}（期待 {expect}）: {json.dumps(data, ensure_ascii=False)[:1500]}')
        return data

    def wait_ready(self):
        deadline = time.monotonic() + 90
        while time.monotonic() < deadline:
            if self.process.poll() is not None:
                raise AssertionError(f'サーバーが起動中に終了しました: {self.log_path.read_text(encoding="utf-8", errors="replace")[-3000:]}')
            try:
                if self.request('GET', '/api/ping', timeout=5)[1].get('ok'):
                    return
            except (OSError, ValueError, http.client.HTTPException):
                time.sleep(0.2)
        raise AssertionError('サーバーが90秒以内に応答しませんでした。')

    def close(self):
        """終了要求 → 終了待ち → 残っていれば自分のプロセスだけを終わらせる。戻り値は残っていた数。"""
        deadline = time.monotonic() + 60
        with contextlib.suppress(OSError, ValueError, http.client.HTTPException):
            if self.process.poll() is None:
                self.request('POST', '/api/shutdown', {'reason': 'test-finished'}, timeout=30)
        while self.owned.remaining() and time.monotonic() < deadline:
            time.sleep(0.2)
        left = self.owned.remaining()
        if left:
            self.owned.terminate()
        self.process.wait(timeout=30)
        self.log.close()
        return left


# ---------------------------------------------------------------- 画面と同じ操作
def wait_job(read):
    """ジョブが終わるまで待つ。進捗ファイルの書き換えに重なると、サーバーは一瞬だけ
    status='missing' を返すことがある。それは終わったとはみなさない。
    固まったExcelは、進捗が止まって5分たつとサーバーが止め、理由を記録する。起動と、ブックを
    開くところで続けて固まっても、その理由が出るまで待てる長さにする。"""
    deadline = time.monotonic() + 900
    while time.monotonic() < deadline:
        job = read()
        if job['status'] in ('completed', 'completed-with-errors', 'failed', 'cancelled'):
            return job
        time.sleep(0.4)
    raise AssertionError(f'ジョブが終わりません: {job}')


def wait_render(server, job_id):
    return wait_job(lambda: server.get('/api/jobs/status', jobId=job_id))


def rendered(server, job_id, label):
    """変換がすべて成功したことを確かめる。一時フォルダーは最後に消すので、失敗した理由はここで表示する。"""
    job = wait_render(server, job_id)
    reasons = [(error.get('workbookName'), error.get('code'), error.get('error'), str(error.get('detail'))[:600]) for error in job['errors']]
    CHECK.equal((job['status'], reasons), ('completed', []), label)
    return job


def build(server, pack_id, target_id):
    job_id = server.post('/api/v2/outputs/build', {'packId': pack_id, 'targetIds': [target_id]})['job']['jobId']
    return wait_job(lambda: server.get('/api/v2/outputs/build/status', jobId=job_id)['job'])


def quick_start(server, folder, **extra):
    return server.post('/api/v2/quick-start-folder', {'openDialog': False, 'sourceDir': str(folder), 'outputDir': '', 'autoCreatePack': True, **extra})


def register(server, pack_id, names, **flags):
    data = server.post('/api/v2/sources/register-batch', {'packId': pack_id, 'relativePaths': list(names), **flags})
    CHECK.equal(data['result']['errors'], [], f'登録でエラーが出ない（{"・".join(names)}）')
    return data


def sources_by_name(state):
    records = state['structure'].get('workbooks') or state['structure'].get('sources')
    return {Path(record['relativePath']).name: record for record in records}


def pages_of(state, workbook_id):
    pages = [page for page in state['structure']['pages'] if page['workbookId'] == workbook_id]
    return sorted(pages, key=lambda page: (page['order'], page['pageId']))


def placement(state):
    return {page['pageId']: (page['volume'], page['enabled'], page['excludedByUser']) for page in state['structure']['pages']}


def readable(text, label):
    CHECK.ok(bool(text) and not TECHNICAL.search(text), f'{label} が平易な日本語になっている', repr(text))


# ---------------------------------------------------------------- 1. フォルダーを選んですぐ始める
def test_quick_start(server, area):
    folder = area / '営業部 2026年12月'
    (folder / '中のフォルダー').mkdir(parents=True)
    write_pdf(folder / '1_表紙.pdf', 1, 'cover')
    write_xlsx(folder / '集計.xlsx', [('1', True), ('参考', True)])
    (folder / '空.xlsx').write_bytes(b'')
    (folder / 'メモ.txt').write_text('対象外', encoding='utf-8')
    write_pdf(folder / '中のフォルダー' / '対象外.pdf')

    CHECK.equal(server.get('/api/state')['configured'], False, '開始前は未設定')
    for bad in (area / '無いフォルダー', folder / '1_表紙.pdf', r'相対\パス', 'C:\\a|b'):
        answer = server.post('/api/v2/quick-start-folder', {'openDialog': False, 'sourceDir': str(bad)}, expect=400)
        CHECK.equal(answer, {'ok': False, 'error': FOLDER_NOT_FOUND}, f'使えない場所を断る（{bad}）')
    server.post('/api/v2/quick-start-folder', {'openDialog': False, 'sourceDir': ''}, expect=400)
    CHECK.equal(server.get('/api/state')['configured'], False, '断ったあとも未設定のまま')

    first = quick_start(server, folder)
    CHECK.equal((first['ok'], first['cancelled'], first['configured'], first['autoCreatedPack']), (True, False, True, True), '一式を自動で作って始められる')
    CHECK.equal(first['packName'], '営業部 2026年12月', '一式名はフォルダー名')
    CHECK.ok(os.path.samefile(first['sourceDir'], folder), '原稿フォルダーが指定どおり', first['sourceDir'])
    CHECK.ok(server.config in Path(first['outputDir']).parents and Path(first['outputDir']).is_dir(), '出力先は利用者ローカルの既定の場所', first['outputDir'])
    CHECK.equal(sorted(item['fileName'] for item in first['candidates']), ['1_表紙.pdf', '空.xlsx', '集計.xlsx'], '候補は直下の対応形式だけ')
    CHECK.equal({item['fileName']: item['lockStatus'] for item in first['candidates']}, {'1_表紙.pdf': 'ok', '空.xlsx': 'empty', '集計.xlsx': 'ok'}, '候補にファイルの状態が付く')
    CHECK.equal([(pack['packId'], pack['displayName'], pack['templateId']) for pack in first['state']['packs']],
                [(first['packId'], '営業部 2026年12月', 'builtin-generic-department-pack')], '状態にも作った一式（部門一式）が入っている')
    CHECK.equal(server.get('/api/state')['configured'], True, '設定が保存されている')

    again = quick_start(server, folder)
    CHECK.equal((again['packId'], again['autoCreatedPack'], len(again['state']['packs'])), (first['packId'], False, 1), '一式があれば作り足さない')

    server.post(f'/api/v2/packs/{first["packId"]}/archive', {})
    third = quick_start(server, folder)
    CHECK.equal((third['autoCreatedPack'], third['packName']), (True, '営業部 2026年12月 (2)'), 'アーカイブ済みと同じ名前にはしない')

    odd = area / '第3回 {最終} 資料'
    odd.mkdir()
    started = quick_start(server, odd)
    CHECK.equal((started['packName'], started['candidates']), ('第3回 最終 資料', []), 'ファイル名の型に使う記号は除き、空のフォルダーは空の一覧')

    plain = area / '一式は作らない'
    plain.mkdir()
    started = quick_start(server, plain, autoCreatePack=False)
    CHECK.equal((started['autoCreatedPack'], started['packId'], started['state']['packs']), (False, '', []), 'autoCreatePack:false では作らない')


def copy_app(target):
    """一部だけ差し替えて動かすための、サーバーの写し（画面と同梱のPythonは入れない）。"""
    (target / 'tools').mkdir(parents=True)
    for name in ('server.ps1', 'default-config.json', 'runtime-version.json'):
        shutil.copy2(ROOT / 'app' / name, target / name)
    for name in ('PdfEngine.ps1', 'WinPdfEngine.cs', 'DiffImageEngine.cs'):
        shutil.copy2(ROOT / 'app/tools' / name, target / 'tools' / name)
    return target


def test_folder_dialog(work, area):
    """フォルダー選択画面だけを差し替えた写しで、キャンセルと選択の両方を確かめる。"""
    app = copy_app(work / 'dialog-app')
    answer = work / 'picked.txt'
    answer.write_text('', encoding='utf-8')
    (app / 'tools' / 'select-folder.ps1').write_text(
        "$out = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($env:REPORTBINDER_PICKER_OUTPUT_B64))\r\n"
        "$picked = [IO.File]::ReadAllText($env:REPORTBINDER_TEST_PICKED, [Text.Encoding]::UTF8)\r\n"
        "Set-Content -LiteralPath $out -Value $picked -Encoding UTF8\r\n", encoding='utf-8-sig')
    folder = area / '選んだフォルダー'
    folder.mkdir()
    write_pdf(folder / '原稿.pdf')
    server = Server(app, work, 's2', {'REPORTBINDER_TEST_PICKED': str(answer)})
    try:
        server.wait_ready()
        cancelled = server.post('/api/v2/quick-start-folder', {'openDialog': True, 'sourceDir': '', 'autoCreatePack': True})
        CHECK.equal(cancelled, {'ok': True, 'cancelled': True}, '選ばずに閉じたら cancelled だけを返す')
        CHECK.equal(server.get('/api/state')['configured'], False, '閉じただけでは設定が変わらない')
        answer.write_text(str(folder), encoding='utf-8')
        picked = server.post('/api/v2/quick-start-folder', {'openDialog': True, 'sourceDir': '', 'autoCreatePack': True})
        CHECK.equal((picked['cancelled'], picked['packName'], [item['fileName'] for item in picked['candidates']]), (False, '選んだフォルダー', ['原稿.pdf']), '選んだフォルダーで始まる')
    finally:
        CHECK.equal(server.close(), 0, '差し替えサーバーのプロセスが残らない')


# ---------------------------------------------------------------- 2. 取り込みと配置先の優先順位
def make_pack(server, name, targets, new_items='unassigned', requirements=()):
    template = server.post('/api/v2/pack-templates', {
        'displayName': name + 'のひな形', 'acceptedSourceTypes': ['excel', 'word', 'pdf', 'powerpoint'],
        'targets': [{'targetId': target_id, 'displayName': label, 'required': False} for target_id, label in targets],
        'sourceRequirements': [{'requirementId': rid, 'displayName': label, 'required': False, 'defaultTargetId': target} for rid, label, target in requirements],
        'rules': {'newItemDestination': new_items}}, expect=201)['result']
    return server.post('/api/v2/packs', {'templateId': template['templateId'], 'displayName': name}, expect=201)['result']['packId']


def test_register_targets(server, area):
    folder = area / '取り込み'
    folder.mkdir()
    for name in ('一般資料.pdf', '参考.pdf', '決算短信_2026年12月.pdf', '第2四半期 補足資料.pdf', '仕様説明.pdf'):
        write_pdf(folder / name, 1, 'doc')
    standard = quick_start(server, folder)['packId']
    two = [('main', '本体'), ('supplement', '補足')]
    by_requirement = make_pack(server, '必要原稿の配置先', two, requirements=[('req_hosoku', '補足資料', 'supplement'), ('req_betten', '別添', 'supplement')])
    by_template = make_pack(server, 'ひな形の配置先', two, 'supplement', [('req_tanshin', '決算短信', 'main')])
    by_first = make_pack(server, '自作の出力先', [('output_a1b2c3d4', 'A編'), ('output_e5f6a7b8', 'B編')])
    fallback = {'autoFallbackToFirstTarget': True}

    def resolved(data):
        return {Path(row['relativePath']).name: (row['targetId'], row['resolvedBy']) for row in data['resolvedTargets']}

    # 指定なし: 従来どおり未振り分けで、変換も始めない。
    plain = register(server, standard, ['参考.pdf'])
    CHECK.equal([source['defaultTargetId'] for source in plain['state']['structure']['sources']], ['unassigned'], '指定なしなら配置先は未振り分けのまま')
    CHECK.equal((plain['jobId'], plain['job']), ('', None), '指定なしなら変換を始めない')
    plain_first = register(server, by_first, ['参考.pdf'])
    absent = server.post('/api/v2/sources/register-batch', {'packId': 'pack_0000000000000000', 'relativePaths': ['参考.pdf']})
    CHECK.equal((absent['result']['registeredCount'], [row['relativePath'] for row in absent['result']['errors']], absent['resolvedTargets']), (0, ['参考.pdf'], []), '一式が見つからないときは、これまでどおり原稿ごとの理由を返す')

    # 優先順位: 必要原稿 → ひな形の新規ページの配置先 → 先頭の出力先
    answer = register(server, standard, ['一般資料.pdf'], **fallback)
    CHECK.equal(resolved(answer), {'一般資料.pdf': ('main', 'first-target')}, '標準の一式は先頭の main')
    answer = register(server, by_requirement, ['第2四半期 補足資料.pdf', '一般資料.pdf', '決算短信_2026年12月.pdf'], **fallback)
    CHECK.equal(resolved(answer), {'第2四半期 補足資料.pdf': ('supplement', 'requirement'), '一般資料.pdf': ('main', 'first-target'), '決算短信_2026年12月.pdf': ('main', 'first-target')}, '必要原稿の配置先が先頭の出力先より優先')
    CHECK.equal(linked_requirements(answer), {'第2四半期 補足資料.pdf': 'req_hosoku', '一般資料.pdf': '', '決算短信_2026年12月.pdf': ''}, '名前の合う原稿は必要原稿にも紐付く')
    answer = register(server, by_template, ['一般資料.pdf', '決算短信_2026年12月.pdf'], **fallback)
    CHECK.equal(resolved(answer), {'一般資料.pdf': ('supplement', 'template-default'), '決算短信_2026年12月.pdf': ('main', 'requirement')}, 'ひな形の配置先が先頭より優先、必要原稿はさらに優先')

    # 登録と同時に変換まで始める。main の無い自作ひな形は先頭の出力先へ。
    answer = register(server, by_first, ['一般資料.pdf', '仕様説明.pdf'], autoStartRender=True, **fallback)
    CHECK.equal(resolved(answer), {'一般資料.pdf': ('output_a1b2c3d4', 'first-target'), '仕様説明.pdf': ('output_a1b2c3d4', 'first-target')}, 'main の無い一式は先頭の output_xxxx')
    CHECK.equal(sorted(answer['registeredSourceIds']), sorted(row['sourceId'] for row in answer['result']['registered']), '登録した原稿のIDを返す')
    CHECK.ok(answer['renderStarted'] and answer['jobId'] and answer['job']['jobId'] == answer['jobId'], '登録に続けて変換ジョブを始める', answer.get('renderMessage'))
    CHECK.equal(rendered(server, answer['jobId'], '登録に続けた変換が終わる')['total'], 2, '今回登録した2件だけを変換する')
    rest = [record['workbookId'] for record in server.get('/api/state')['structure']['workbooks'] if record['status'] == 'new']
    rendered(server, server.post('/api/v2/sources/render/start', {'sourceIds': rest})['jobId'], '残りの原稿も変換できる')

    # 変換したページが、実際にその出力先へ入っている。
    state = server.get('/api/state')
    names = {record['workbookId']: (record['packId'], record['fileName']) for record in state['structure']['workbooks']}
    landed = {names[page['workbookId']]: (page['volume'], page['enabled'], page['excludedByUser']) for page in state['structure']['pages']}
    CHECK.equal(landed, {
        (standard, '参考.pdf'): ('none', False, False),
        (standard, '一般資料.pdf'): ('ja-main', True, False),
        (by_requirement, '第2四半期 補足資料.pdf'): ('ja-supplement', True, False),
        (by_requirement, '一般資料.pdf'): ('ja-main', True, False),
        (by_requirement, '決算短信_2026年12月.pdf'): ('ja-main', True, False),
        (by_template, '一般資料.pdf'): ('ja-supplement', True, False),
        (by_template, '決算短信_2026年12月.pdf'): ('ja-main', True, False),
        (by_first, '参考.pdf'): ('none', False, False),
        (by_first, '一般資料.pdf'): ('ja-output_a1b2c3d4', True, False),
        (by_first, '仕様説明.pdf'): ('ja-output_a1b2c3d4', True, False),
    }, '変換したページが決めた配置先に入る')

    # 仮に決めた配置先は、あとから割り当てた必要原稿の配置先を邪魔しない。人が選んだ配置先は変えない。
    def source_id(pack_id, name):
        return next(key for key, value in names.items() if value == (pack_id, name))

    linked = server.patch('/api/v2/sources/' + urllib.parse.quote(source_id(by_requirement, '一般資料.pdf')), {'requirementId': 'req_betten'})
    CHECK.equal(linked['source']['defaultTargetId'], 'supplement', '必要原稿を割り当てると、その配置先になる')
    chosen = '/api/v2/sources/' + urllib.parse.quote(source_id(by_requirement, '決算短信_2026年12月.pdf'))
    server.patch('/api/v2/sources/' + urllib.parse.quote(source_id(by_requirement, '第2四半期 補足資料.pdf')), {'requirementId': ''})
    server.patch(chosen, {'defaultTargetId': 'main'})
    CHECK.equal(server.patch(chosen, {'requirementId': 'req_hosoku'})['source']['defaultTargetId'], 'main', '人が選んだ配置先は必要原稿を割り当てても変えない')

    # 登録済みの原稿を選び直しても、設定を上書きせず、変換済みなら作り直さない。
    server.patch('/api/v2/sources/' + urllib.parse.quote(source_id(standard, '一般資料.pdf')), {'defaultTargetId': 'appendix'})
    answer = register(server, standard, ['一般資料.pdf'], autoStartRender=True, **fallback)
    CHECK.equal((resolved(answer), answer['jobId']), ({'一般資料.pdf': ('appendix', 'existing-settings')}, ''), '選び直しても配置先を変えず、変換し直さない')

    # 不正なシート指定は、1件も登録しないうちに断る。
    before = len(server.get('/api/state')['structure']['workbooks'])
    server.post('/api/v2/sources/register-batch', {'packId': standard, 'relativePaths': ['仕様説明.pdf'], 'excelSheetSelectionMode': 'first-sheet'}, expect=400)
    CHECK.equal(len(server.get('/api/state')['structure']['workbooks']), before, '不正なシート指定では登録しない')

    # 一括配置で配置先を省略したときも、ひな形の配置先 → 先頭の出力先の順。
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': by_first, 'targetId': ''})
    CHECK.equal((answer['movedCount'], answer['targetId'], answer['targetName']), (1, 'output_a1b2c3d4', 'A編'), '配置先の省略時は先頭の出力先')
    page = pages_of(server.get('/api/state'), source_id(by_template, '一般資料.pdf'))[0]['pageId']
    server.patch('/api/v2/items/' + urllib.parse.quote(page), {'packId': by_template, 'targetId': 'unassigned'})
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': by_template, 'includeExcludedByUser': True})
    CHECK.equal((answer['movedPageIds'], answer['targetId']), ([page], 'supplement'), '配置先の省略時はひな形の配置先を優先')
    CHECK.ok(plain_first['resolvedTargets'][0]['targetId'] == 'unassigned', '自作の一式も指定なしなら未振り分け')


def linked_requirements(answer):
    """応答の resolvedTargets と、保存された原稿の両方で紐付けを読む（食い違えば分かるように）。"""
    stored = {source['sourceId']: source.get('requirementId') or '' for source in answer['state']['structure']['sources']}
    found = {}
    for row in answer['resolvedTargets']:
        name, answered = Path(row['relativePath']).name, row.get('requirementId') or ''
        found[name] = answered if answered == stored[row['sourceId']] else (answered, stored[row['sourceId']])
    return found


def test_requirement_links(server, area):
    folder = area / '必要原稿'
    folder.mkdir()
    for name in ('決算短信.pdf', '決算短信_詳細.pdf', '補足資料_A部.pdf', '補足資料_B部.pdf', '一般資料.pdf'):
        write_pdf(folder / name, 1, 'req')
    quick_start(server, folder)
    pack = make_pack(server, '必要原稿の紐付け', [('main', '本体'), ('supplement', '補足')],
                     requirements=[('req_tanshin', '決算短信', 'main'), ('req_hosoku', '補足資料', 'supplement')])
    fallback = {'autoFallbackToFirstTarget': True}
    answer = register(server, pack, ['決算短信.pdf', '決算短信_詳細.pdf', '補足資料_A部.pdf', '補足資料_B部.pdf', '一般資料.pdf'], **fallback)
    CHECK.equal(linked_requirements(answer), {'決算短信.pdf': 'req_tanshin', '決算短信_詳細.pdf': '', '補足資料_A部.pdf': '', '補足資料_B部.pdf': '', '一般資料.pdf': ''},
                '同じ枠に2件当てはまるときは名前がそのまま同じ1件だけを紐付け、決まらなければ選ばない')
    # 埋まっている枠を、あとから取り込んだ原稿が奪わない。
    write_pdf(folder / '決算短信_改訂.pdf', 1, 'req')
    answer = register(server, pack, ['決算短信_改訂.pdf'], **fallback)
    CHECK.equal(linked_requirements(answer), {'決算短信_改訂.pdf': ''}, '割り当て済みの必要原稿には重ねて紐付けない')
    held = {source['displayName']: source.get('requirementId') or '' for source in answer['state']['structure']['sources'] if source.get('requirementId')}
    CHECK.equal(sorted(held.values()), ['req_tanshin'], '先に紐付いた原稿の割り当てが残る')


# ---------------------------------------------------------------- 3. 未振り分けの一括配置
def test_assign_unassigned(server, area):
    folder = area / '一括配置'
    folder.mkdir()
    write_pdf(folder / 'まとめ.pdf', 9, 'bulk')
    pack = quick_start(server, folder)['packId']
    source = register(server, pack, ['まとめ.pdf'], autoStartRender=True)
    rendered(server, source['jobId'], '9ページのPDFを変換できる')
    source_id = source['registeredSourceIds'][0]
    state = server.get('/api/state')
    CHECK.equal([page['sheetIndex'] for page in pages_of(state, source_id)], list(range(1, 10)), '変換したページは原稿のページ順に並ぶ')
    ids = [page['pageId'] for page in pages_of(state, source_id)]
    CHECK.equal(placement(state), {page_id: ('none', False, False) for page_id in ids}, '変換しただけのページは「外した」扱いにしない')
    p1, p2, p3, p4, p5, p6, p7, p8, p9 = ids

    def item(page_id):
        return '/api/v2/items/' + urllib.parse.quote(page_id)

    # いったん配置してから、画面にある4通りの操作で外す。
    server.post('/api/v2/items/reorder', {'packId': pack, 'targets': {'main': [p1, p2, p3, p4], 'unassigned': [p5, p6, p7, p8, p9]}})
    server.post('/api/v2/items/reorder', {'packId': pack, 'targets': {'main': [p2, p3, p4], 'unassigned': [p5, p6, p7, p8, p9, p1]}})
    server.patch(item(p2), {'packId': pack, 'targetId': 'unassigned'})
    server.patch(item(p3), {'packId': pack, 'enabled': False})
    server.post('/api/pages/update', {'packId': pack, 'pageId': p4, 'volume': 'none'})
    server.patch(item(p5), {'packId': pack, 'targetId': 'unassigned'})
    server.patch(item(p6), {'packId': pack, 'enabled': False})
    before = server.get('/api/state')
    flags = {page['pageId']: page['excludedByUser'] for page in before['structure']['pages']}
    CHECK.equal(flags, {p1: True, p2: True, p3: True, p4: True, p5: True, p6: True, p7: False, p8: False, p9: False}, '外したページにだけ印が付く')
    CHECK.equal({entry['itemId']: entry['excludedByUser'] for entry in server.get('/api/v2/state')['structure']['items']}, flags, 'v2の状態でも同じ印が読める')

    def snapshots():
        return [entry['snapshotId'] for entry in server.get('/api/v2/layout/snapshots', packId=pack)['snapshots']]

    saved = snapshots()
    moved = server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'targetId': '', 'includeExcludedByUser': False, 'pageIds': None})
    CHECK.equal((moved['ok'], moved['movedCount'], moved['movedPageIds'], moved['skippedExcludedCount']), (True, 3, [p7, p8, p9], 6), '新しいページだけを配置し、外したページは数えて飛ばす')
    CHECK.equal(moved['targetId'], 'main', '配置先の省略時は先頭の出力先')
    CHECK.ok(moved['targetName'] and moved['targetName'] != 'main', '出力先の表示名を返す', moved['targetName'])
    after = server.get('/api/state')
    expected = dict(placement(before))
    expected.update({page_id: ('ja-main', True, False) for page_id in (p7, p8, p9)})
    CHECK.equal(placement(after), expected, '配置後の状態')
    CHECK.equal(placement(moved['state']), expected, '応答の状態も配置後のもの')
    CHECK.equal([page['pageId'] for page in pages_of(after, source_id) if page['volume'] == 'ja-main' and page['enabled']], [p7, p8, p9], '原稿のページ順のまま並ぶ')
    CHECK.equal(sorted(set(snapshots()) - set(saved)), [moved['snapshotId']], '移動前の復元ポイントを1件だけ保存')
    CHECK.equal(moved['state']['finalReadiness'][pack]['volumes']['ja-main']['pageCount'], 3, '応答の出力準備も配置後の枚数')

    server.post('/api/v2/layout/restore', {'packId': pack, 'snapshotId': moved['snapshotId']})
    restored = server.get('/api/state')
    CHECK.equal(placement(restored), placement(before), '復元ポイントから元に戻せる（外した印も含めて）')
    CHECK.equal([page['pageId'] for page in pages_of(restored, source_id)], [page['pageId'] for page in pages_of(before, source_id)], '並び順も元に戻る')

    saved = snapshots()
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'pageIds': []})
    CHECK.equal((answer['movedCount'], answer['snapshotId'], snapshots() == saved), (0, '', True), '空の指定では何も動かさず、復元ポイントも作らない')
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'targetId': 'appendix', 'pageIds': [p1, p8]})
    CHECK.equal((answer['movedPageIds'], answer['skippedExcludedCount'], answer['targetId']), ([p8], 1, 'appendix'), 'ページを指定しても、外したページは許可なしに戻さない')
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'pageIds': [p1, p3], 'includeExcludedByUser': True})
    CHECK.equal((sorted(answer['movedPageIds']), answer['skippedExcludedCount']), (sorted([p1, p3]), 0), '含めると明示したときだけ、外したページも配置する')
    # 元に戻したら「外した」印も戻る。戻らないと、次の一括配置がわざと外したページを巻き込む。
    server.post('/api/v2/layout/restore', {'packId': pack, 'snapshotId': answer['snapshotId']})
    now = placement(server.get('/api/state'))
    CHECK.equal([now[p1], now[p3]], [('none', False, True)] * 2, '外したページまで配置したあとで元に戻すと、外した印も戻る')
    server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'pageIds': [p1, p3], 'includeExcludedByUser': True})
    server.patch(item(p2), {'packId': pack, 'targetId': 'main'})
    now = placement(server.get('/api/state'))
    CHECK.equal([now[p1], now[p2], now[p3], now[p8], now[p9]], [('ja-main', True, False)] * 3 + [('ja-appendix', True, False), ('none', False, False)], '出力先へ戻したページは印が消える')
    for target in ('unassigned', 'no-such-target'):
        readable(server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'targetId': target}, expect=400)['error'], f'使えない配置先（{target}）の説明')

    # 未振り分けの中を手で並べ替えてあれば、見えている順のまま、いまの並びの後ろに入る。
    def main_order():
        return [page['pageId'] for page in pages_of(server.get('/api/state'), source_id) if page['volume'] == 'ja-main' and page['enabled']]

    placed = main_order()
    server.post('/api/v2/items/reorder', {'packId': pack, 'targets': {'unassigned': [p9, p4, p7, p5, p6]}})
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': pack})
    CHECK.equal((answer['movedPageIds'], answer['skippedExcludedCount'], main_order()), ([p9, p7], 3, placed + [p9, p7]), '手で並べた順を変えずに後ろへ入れる')
    return folder, p4, p5


def test_older_data(server, work, placed_then_removed, never_placed):
    """「外した印」が無い版で作ったデータでも、出力先から外したページを見分けられる。"""
    def without_mark(value):
        if isinstance(value, dict):
            return {key: without_mark(entry) for key, entry in value.items() if key != 'excludedByUser'}
        return [without_mark(entry) for entry in value] if isinstance(value, list) else value

    data_dir = Path(json.loads((server.config / 'config.json').read_text(encoding='utf-8-sig'))['lastDataDir'])
    for path in [data_dir / 'workspace' / 'structure.json', data_dir / 'workspace' / 'structure.json.last-good']:
        if path.exists():
            path.write_text(json.dumps(without_mark(json.loads(path.read_text(encoding='utf-8-sig'))), ensure_ascii=False), encoding='utf-8')
    older = Server(ROOT / 'app', work, 's3', {'REPORTBINDER_LOCAL_CONFIG_ROOT': str(server.config)})
    try:
        older.wait_ready()
        flags = {page['pageId']: page['excludedByUser'] for page in older.get('/api/state')['structure']['pages']}
        CHECK.equal([flags[placed_then_removed], flags[never_placed]], [True, False],
                    '以前に出力先へ置いてから外したページに印が付き、置いたことのないページには付かない')
    finally:
        CHECK.equal(older.close(), 0, '確認用サーバーのプロセスが残らない')


# ---------------------------------------------------------------- 4. ファイルの状態・点検・人が読めるエラー
def write_docx(path):
    package = 'http://schemas.openxmlformats.org/package/2006'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as archive:
        archive.writestr('[Content_Types].xml', f'<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        archive.writestr('_rels/.rels', f'<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        archive.writestr('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>')


def test_file_health(server, area):
    folder = area / '診断'
    folder.mkdir()
    for name in ('正常.pdf', '使用中.pdf', '消える.pdf', '空になる.pdf', '更新する.pdf', '壊れる.pdf', '鍵付きになる.pdf'):
        write_pdf(folder / name, 1, 'health')
    write_xlsx(folder / 'test.xlsx', [('1', True)])
    (folder / '~$test.xlsx').write_bytes(b'\x05owner' + b' ' * 159)
    write_docx(folder / 'monthly-report.docx')
    (folder / '~$nthly-report.docx').write_bytes(b'\x05owner' + b' ' * 156)
    (folder / 'kickoff.pptx').write_bytes(b'PK')
    (folder / '~$kickoff.pptx').write_bytes(b'\x05owner' + b' ' * 159)
    write_xlsx(folder / 'Sheet1だけ.xlsx', [('Sheet1', True)])
    (folder / '空.xlsx').write_bytes(b'')
    (folder / '空.pdf').write_bytes(b'')
    write_password_pdf(folder / '鍵付き.pdf')
    pack = quick_start(server, folder)['packId']

    # 候補一覧: 開いている・使用中・空を、取り込む前に知らせる。
    expected = {'test.xlsx': 'open-in-app', 'monthly-report.docx': 'open-in-app', 'kickoff.pptx': 'open-in-app', '使用中.pdf': 'locked', '空.xlsx': 'empty', '空.pdf': 'empty'}
    with held_open(folder / '使用中.pdf', SHARE_NONE):
        listed = {item['fileName']: item for item in server.get('/api/v2/source-candidates')['candidates']}
        legacy = {item['fileName']: item['lockStatus'] for item in server.get('/api/submission-files')['files']}
        rejected = server.post('/api/v2/sources/register-batch', {'packId': pack, 'relativePaths': ['使用中.pdf', '空.pdf', '鍵付き.pdf']})['result']
    CHECK.ok(not any(name.startswith('~$') for name in listed), 'Officeの一時ファイルは候補に出さない')
    CHECK.equal({name: item['lockStatus'] for name, item in listed.items()}, {name: expected.get(name, 'ok') for name in listed}, '候補の lockStatus')
    CHECK.equal({name: item['humanHint'] for name, item in listed.items()}, {name: hint_for(name, expected.get(name, 'ok')) for name in listed}, '候補の humanHint は実際のアプリ名で案内する')
    CHECK.equal(legacy, {name: item['lockStatus'] for name, item in listed.items()}, '旧APIの候補にも同じ状態が付く')
    CHECK.equal({row['relativePath']: row['code'] for row in rejected['errors']}, {'使用中.pdf': 'file-locked', '空.pdf': 'empty-file', '鍵付き.pdf': 'ENCRYPTED_PDF'}, '登録できない理由を分類する')
    CHECK.equal([row['error'] for row in rejected['errors'][:2]], [HINTS['locked'], HINTS['empty']], '登録できない理由は候補一覧と同じ文面')
    for row in rejected['errors']:
        readable(row['error'], f'登録エラー（{row["relativePath"]}）')

    # 登録済み原稿: 変換に失敗した理由と、いまのファイルの状態。
    pdfs = ['正常.pdf', '使用中.pdf', '消える.pdf', '空になる.pdf', '更新する.pdf', '壊れる.pdf', '鍵付きになる.pdf']
    registered = register(server, pack, pdfs + ['test.xlsx', 'Sheet1だけ.xlsx'])
    by_name = {Path(row['relativePath']).name: row['sourceId'] for row in registered['result']['registered']}
    write_password_pdf(folder / '鍵付きになる.pdf')
    (folder / '壊れる.pdf').write_bytes(b'%PDF-1.4\nbroken')
    (folder / '空になる.pdf').write_bytes(b'')
    failing = {'使用中.pdf': 'file-locked', '空になる.pdf': 'empty-file', '壊れる.pdf': 'CORRUPT_PDF', '鍵付きになる.pdf': 'ENCRYPTED_PDF'}
    with held_open(folder / '使用中.pdf', SHARE_NONE):
        job = wait_render(server, server.post('/api/v2/sources/render/start', {'packId': pack, 'sourceIds': [by_name[name] for name in pdfs]})['jobId'])
    CHECK.equal(job['status'], 'completed-with-errors', '読めない原稿があっても、ほかの原稿は変換する')
    records = sources_by_name(server.get('/api/state'))
    CHECK.equal({name: records[name]['lastRenderErrorCode'] or '' for name in pdfs}, {name: failing.get(name, '') for name in pdfs}, '変換に失敗した理由の分類')
    CHECK.equal(records['正常.pdf']['lastRenderHumanError'] or '', '', '成功した原稿に理由は残らない')
    for name in failing:
        readable(records[name]['lastRenderHumanError'], f'変換エラー（{name}）')
        CHECK.ok(name in records[name]['lastRenderHumanError'], 'どの原稿の話かが分かる', records[name]['lastRenderHumanError'])
    CHECK.equal(sorted(error['error'] for error in job['errors']), sorted(records[name]['lastRenderHumanError'] for name in failing), 'ジョブの結果と原稿の記録が同じ文面')
    CHECK.ok(all(error.get('detail') for error in job['errors']), '生のエラーは detail に残す')

    (folder / '消える.pdf').unlink()
    write_pdf(folder / '更新する.pdf', 2, 'changed')
    now = {'正常.pdf': 'ok', '使用中.pdf': 'locked', '消える.pdf': 'missing', '空になる.pdf': 'empty', '更新する.pdf': 'ok', '壊れる.pdf': 'ok', '鍵付きになる.pdf': 'ok', 'test.xlsx': 'open-in-app', 'Sheet1だけ.xlsx': 'ok'}
    with held_open(folder / '使用中.pdf', SHARE_NONE):
        states = {'v1': sources_by_name(server.get('/api/state')), 'v2': sources_by_name(server.get('/api/v2/state'))}
        report = server.get('/api/v2/sources/preflight', packId=pack)
    for version, found in states.items():
        CHECK.equal({name: (found[name]['lockStatus'], found[name]['humanHint']) for name in now}, {name: (status, hint_for(name, status)) for name, status in now.items()}, f'登録済み原稿の状態（{version}）')
    CHECK.equal(sorted((issue['relativePath'], issue['code'], issue['severity']) for issue in report['issues']), sorted([
        ('使用中.pdf', 'locked', 'error'), ('消える.pdf', 'missing', 'error'), ('空になる.pdf', 'empty', 'error'),
        ('更新する.pdf', 'stale', 'warning'), ('壊れる.pdf', 'stale', 'error'), ('鍵付きになる.pdf', 'stale', 'error'),
        ('test.xlsx', 'open-in-app', 'warning'), ('test.xlsx', 'stale', 'warning'), ('Sheet1だけ.xlsx', 'no-numeric-sheets', 'error')]), '点検で見つかる問題（正常な原稿は出ない）')
    CHECK.ok(report['ok'] is True and report['packId'] == pack, '点検の応答')
    for issue in report['issues']:
        CHECK.equal(sorted(issue), ['code', 'message', 'nextAction', 'relativePath', 'severity', 'sourceId', 'targetId'], '問題の項目名')
        CHECK.equal(issue['sourceId'], by_name[issue['relativePath']], 'どの原稿の問題かが分かる')
        readable(issue['message'], f'点検の説明（{issue["relativePath"]}）')
        readable(issue['nextAction'], f'点検の次の一手（{issue["relativePath"]}）')
    CHECK.equal(server.request('GET', '/api/v2/sources/preflight')[0], 400, '一式を指定しない点検は断る')

    # 日本語のWindowsでは、.NET の例外も「値 "x" を型 "System.Int32" に変換できません」のような日本語で来る。
    status, answer = server.request('PATCH', '/api/auto/settings', {'quietPeriodSeconds': 'なし'})
    CHECK.ok(status >= 400 and 'System.Int32' in answer.get('detail', ''), '生のエラーは detail に残す', (status, answer))
    readable(answer['error'], '型の名前が出る例外')


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def test_output_locked(server, area):
    folder = area / '出力'
    folder.mkdir()
    write_pdf(folder / '本文.pdf', 2, 'body')
    started = quick_start(server, folder)
    pack = started['packId']
    registered = register(server, pack, ['本文.pdf'], autoFallbackToFirstTarget=True, autoStartRender=True)
    rendered(server, registered['jobId'], '出力する原稿を変換できる')
    CHECK.equal(server.get('/api/v2/sources/preflight', packId=pack)['issues'], [], '問題が無ければ点検は空の一覧')
    first = build(server, pack, 'main')
    CHECK.equal((first['status'], first['errors']), ('completed', []), '提出用PDFを作成できる')
    output = Path(first['built'][0]['outputPdf'])
    original = (digest(output), output.stat().st_mtime_ns)

    # 閲覧ソフトは、ほかのアプリの読み取りだけを許して開いたままにする。
    with held_open(output, SHARE_READ):
        report = server.get('/api/v2/sources/preflight', packId=pack)
        CHECK.equal([(issue['severity'], issue['code'], issue['targetId'], issue['sourceId']) for issue in report['issues']], [('error', 'output-locked', 'main', '')], '開いたままの出力PDFを作成前に見つける')
        if report['issues']:
            CHECK.ok(output.name in report['issues'][0]['message'] and '開かれているため上書き保存できません。' in report['issues'][0]['message'], 'どのPDFが開いているかが分かる', report['issues'][0]['message'])
            CHECK.equal(report['issues'][0]['nextAction'], 'PDFを閉じてからもう一度「作成」を押してください。', '点検の次の一手')
        blocked = build(server, pack, 'main')
        CHECK.equal((digest(output), output.stat().st_mtime_ns), original, '開いたままのPDFを壊さない')
    CHECK.equal([(error['targetId'], error['code'], error['error'], error['userError']) for error in blocked['errors']], [('main', 'output-locked', OUTPUT_LOCKED, OUTPUT_LOCKED)], '出力エラーは原因と次の一手だけを言う')
    CHECK.ok('IOException' in blocked['errors'][0]['detail'], '生のエラーは detail に残す')
    readable(blocked['message'], '出力ジョブの概要')

    CHECK.equal(server.get('/api/v2/sources/preflight', packId=pack)['issues'], [], '閉じたら問題は消える')
    CHECK.equal((digest(output), output.stat().st_mtime_ns), original, '点検は出力PDFに触れない')
    with held_open(output, SHARE_NONE):
        pass  # 点検が開いたままにしていれば、ここで失敗する。
    CHECK.equal(build(server, pack, 'main')['status'], 'completed', '閉じれば、同じ操作で作成できる')

    # 変換済みPDFが壊れていて組版が失敗しても、Pythonの例外を主メッセージに出さない。
    workspace = Path(started['outputDir']).parent / 'data' / 'workspace'
    page = server.get('/api/state')['structure']['pages'][0]
    content = workspace / page['contentPdf']
    stat = content.stat()
    content.write_bytes(b'x' * stat.st_size)
    os.utime(content, ns=(stat.st_atime_ns, stat.st_mtime_ns))
    broken = build(server, pack, 'main')
    CHECK.equal([error['code'] for error in broken['errors']], ['compose-failed'], '組版の失敗を分類する')
    readable(broken['errors'][0]['error'], '組版の失敗')
    CHECK.ok('CORRUPT_PDF' in broken['errors'][0]['detail'], '組版の生のエラーは detail に残す')


# ---------------------------------------------------------------- 5. Excelのシートの選び方
def no_numeric_message(name, sheets):
    return f'「{name}」に半角数字名のシート（1, 2 など）が見つかりませんでした（見つかったシート：{sheets}）。「表示中の全シートを含める」に切り替えると取り込めます。'


def test_excel_sheets(server, area, with_excel):
    folder = area / 'エクセル'
    folder.mkdir()
    write_xlsx(folder / 'Sheet1だけ.xlsx', [('Sheet1', True)])
    write_xlsx(folder / '混在.xlsx', [('10', True), ('参考', True), ('2', True), ('1', True), ('集計', True), ('控え', False)])
    write_xlsx(folder / '全部.xlsx', [('表紙', True), ('控え', False)])
    write_xlsx(folder / 'グラフだけ.xlsx', [('元データ', False)], chart_sheet='グラフ')
    write_pdf(folder / '原稿.pdf')
    pack = quick_start(server, folder)['packId']
    register(server, pack, ['Sheet1だけ.xlsx', '混在.xlsx', 'グラフだけ.xlsx', '原稿.pdf'])
    every = register(server, pack, ['全部.xlsx', '混在.xlsx'], excelSheetSelectionMode='all_visible')
    ids = {name: record['workbookId'] for name, record in sources_by_name(server.get('/api/state')).items()}

    def diagnosis(name):
        found = []
        for path in ('/api/state', '/api/v2/state'):
            record = sources_by_name(server.get(path))[name]
            found.append((record['excelSheetSelectionMode'].replace('_', '-').replace('-only', ''), record['matchedSheetCount'], record['excludedVisibleSheets'], record['availableVisibleSheets']))
        CHECK.equal(found[0], found[1], f'v1とv2で同じ診断（{name}）')
        return found[0]

    # Excelを起動しなくても、登録した時点でどのシートが対象かが分かる。
    CHECK.equal(diagnosis('Sheet1だけ.xlsx'), ('numeric', 0, ['Sheet1'], ['Sheet1']), '数字名のシートが無いブック')
    CHECK.equal(diagnosis('混在.xlsx'), ('numeric', 3, ['参考', '集計'], ['10', '参考', '2', '1', '集計']), '登録済みの原稿は選び直しても既定のまま、除外シートが分かる')
    CHECK.equal(diagnosis('全部.xlsx'), ('all-visible', 1, [], ['表紙']), '新しく登録する原稿にだけ、指定した選び方が付く')
    CHECK.equal(diagnosis('グラフだけ.xlsx'), ('numeric', 0, [], []), 'グラフシートと非表示のシートは、対象にも除外にも数えない')
    CHECK.equal(every['job'], None, 'シート指定だけでは変換を始めない')
    issues = [issue for issue in server.get('/api/v2/sources/preflight', packId=pack)['issues'] if issue['code'] == 'no-numeric-sheets']
    CHECK.equal([(issue['relativePath'], issue['message'] + issue['nextAction']) for issue in issues], [('Sheet1だけ.xlsx', no_numeric_message('Sheet1だけ.xlsx', 'Sheet1'))], '変換する前に点検で分かる')

    switch = {'packId': pack, 'sourceId': ids['Sheet1だけ.xlsx']}
    if with_excel:
        job = wait_render(server, server.post('/api/v2/sources/render/start', {'packId': pack, 'sourceIds': [ids['Sheet1だけ.xlsx'], ids['混在.xlsx']]})['jobId'])
        record = sources_by_name(server.get('/api/state'))['Sheet1だけ.xlsx']
        CHECK.equal((record['status'], record['lastRenderErrorCode'], record['lastRenderHumanError']), ('render-error', 'no-numeric-sheets', no_numeric_message('Sheet1だけ.xlsx', 'Sheet1')), '数字名のシートが無い失敗を、直し方つきで記録する')
        CHECK.equal([(error['code'], error['error']) for error in job['errors']], [('no-numeric-sheets', record['lastRenderHumanError'])], 'ジョブの結果も同じ文面')

        switched = server.post('/api/v2/sources/switch-sheet-mode', {**switch, 'excelSheetSelectionMode': 'all_visible'})
        CHECK.equal((switched['ok'], switched['sourceId'], switched['excelSheetSelectionMode']), (True, ids['Sheet1だけ.xlsx'], 'all_visible'), '切り替えの応答')
        CHECK.ok(switched['jobId'] and switched['job']['jobId'] == switched['jobId'], '切り替えると変換ジョブが始まる', switched.get('renderMessage'))
        rendered(server, switched['jobId'], '1回の操作で取り込める')
        state = server.get('/api/state')
        record = sources_by_name(state)['Sheet1だけ.xlsx']
        CHECK.equal((record['lastRenderErrorCode'] or '', record['lastRenderHumanError'] or '', record['lastError'] or ''), ('', '', ''), '直ったらエラーが消える')
        CHECK.equal([page['sheetName'] for page in pages_of(state, record['workbookId'])], ['Sheet1'], 'Sheet1 がページになる')
        CHECK.equal(diagnosis('Sheet1だけ.xlsx'), ('all-visible', 1, [], ['Sheet1']), '切り替え後の診断')

        # 数字名のシートは、ブック内の並びではなく数字の順。まとめて配置しても崩れない。
        server.post('/api/v2/items/assign-unassigned', {'packId': pack, 'pageIds': [page['pageId'] for page in pages_of(state, ids['混在.xlsx'])]})
        placed = [page['sheetName'] for page in pages_of(server.get('/api/state'), ids['混在.xlsx']) if page['volume'] == 'ja-main']
        CHECK.equal(placed, ['1', '2', '10'], '数字シートは数字の順に並ぶ')

        # 表示中のワークシートが無くなったブック。選び方を切り替えても取り込めないので、切り替えは勧めない。
        write_xlsx(folder / '混在.xlsx', [('1', False)], chart_sheet='グラフ')
        server.post('/api/v2/sources/scan-updates', {})
        job = wait_render(server, server.post('/api/v2/sources/render/start', {'packId': pack, 'sourceIds': [ids['混在.xlsx']]})['jobId'])
        CHECK.equal([(error['code'], error['error']) for error in job['errors']], [('no-visible-sheets', 'PDF化対象の表示シートがありません。Excelで少なくとも1つのワークシートを表示してください。')], '表示中のワークシートが無い失敗')
        state = server.get('/api/state')
        CHECK.ok('半角数字' not in sources_by_name(state)['混在.xlsx']['lastError'], '画面が「シートを選ぶ」操作を出す文面にしない', sources_by_name(state)['混在.xlsx']['lastError'])
        CHECK.equal([(page['sheetName'], page['volume'], page['status'] == 'render-error') for page in pages_of(state, ids['混在.xlsx'])], [(name, 'ja-main', False) for name in placed], '前に取り込んだページは残す')
    else:
        CHECK.skip('Excelが無いため、変換を伴う切り替えとシートの並び順は確かめていません。')
        server.post('/api/v2/sources/switch-sheet-mode', {**switch, 'excelSheetSelectionMode': 'all_visible', 'autoStartRender': False})
        CHECK.equal(diagnosis('Sheet1だけ.xlsx'), ('all-visible', 1, [], ['Sheet1']), '切り替え後の診断')

    # 変換を始めない指定と、既定へ戻す切り替え。どちらの綴りでも受け付ける。
    back = server.post('/api/v2/sources/switch-sheet-mode', {**switch, 'excelSheetSelectionMode': 'numeric', 'autoStartRender': False})
    CHECK.equal((back['excelSheetSelectionMode'], back['jobId'], back['job']), ('numeric', '', None), 'autoStartRender:false なら変換を始めない')
    CHECK.equal(diagnosis('Sheet1だけ.xlsx'), ('numeric', 0, ['Sheet1'], ['Sheet1']), '既定に戻した診断')
    server.post('/api/v2/sources/switch-sheet-mode', {**switch, 'excelSheetSelectionMode': 'all-visible', 'autoStartRender': False})
    CHECK.equal(diagnosis('Sheet1だけ.xlsx')[0], 'all-visible', '保存時の綴りでも切り替えられる')

    for bad in ({'sourceId': 'no-such-source'}, {'excelSheetSelectionMode': 'first'}, {'sourceId': ids['原稿.pdf']}, {'packId': 'pack_0000000000000000'}):
        status, answer = server.request('POST', '/api/v2/sources/switch-sheet-mode', {**switch, 'excelSheetSelectionMode': 'numeric', **bad})
        CHECK.equal(status, 400, f'使えない指定を断る（{bad}）')
        readable(answer['error'], f'使えない指定の説明（{bad}）')

    patched = server.patch('/api/v2/sources/' + urllib.parse.quote(ids['原稿.pdf']), {'ownerDepartment': '経理部', 'autoStartRender': True})
    CHECK.ok(patched['renderStarted'] and patched['jobId'], '原稿設定の変更からも変換を始められる', patched.get('renderMessage'))
    rendered(server, patched['jobId'], '設定変更に続けた変換が終わる')
    CHECK.ok('jobId' not in server.patch('/api/v2/sources/' + urllib.parse.quote(ids['原稿.pdf']), {'ownerDepartment': '総務部'}), '指定しなければ従来の応答のまま')


def test_page_order(server, area, with_excel):
    """出力先へ直接入れても、未振り分けからまとめて配置しても、同じ自然な順に並ぶ。"""
    folder = area / '並び順'
    folder.mkdir()
    # 名前の中の数字は数として比べる（10 は 3 の後）。番号の位置が全角数字の名前でも変換できる。
    write_pdf(folder / '1_表紙.pdf', 1, 'cover')
    write_pdf(folder / '3_補足.pdf', 2, 'extra')
    write_pdf(folder / '10_別紙_１２_参考.pdf', 1, 'last')
    names = ['1_表紙.pdf', '3_補足.pdf', '10_別紙_１２_参考.pdf']
    natural = [('1_表紙.pdf', 1), ('3_補足.pdf', 1), ('3_補足.pdf', 2), ('10_別紙_１２_参考.pdf', 1)]
    if with_excel:
        write_xlsx(folder / '2_決算.xlsx', [('10', True), ('2', True), ('1', True)])
        names.insert(1, '2_決算.xlsx')
        natural[1:1] = [('2_決算.xlsx', '1'), ('2_決算.xlsx', '2'), ('2_決算.xlsx', '10')]
    else:
        CHECK.skip('Excelが無いため、数字シートが表紙と補足の間に入ることは確かめていません。')
    straight = quick_start(server, folder)['packId']
    later = make_pack(server, 'あとで配置', [('main', '本体')])
    # 出力先へ直接入れるほうは、選んだ順が並びに影響しないことも見るため、逆の順で渡す。
    sources = register(server, straight, names[::-1], autoFallbackToFirstTarget=True)['registeredSourceIds'] + register(server, later, names)['registeredSourceIds']
    rendered(server, server.post('/api/v2/sources/render/start', {'sourceIds': sources})['jobId'], '並び順を見る原稿を変換できる')

    def order(pack_id, volume):
        structure = server.get('/api/state')['structure']
        names_by_id = {record['workbookId']: record['fileName'] for record in structure['workbooks'] if record['packId'] == pack_id}
        pages = sorted((page for page in structure['pages'] if page['workbookId'] in names_by_id and page['volume'] == volume), key=lambda page: page['order'])
        return [(names_by_id[page['workbookId']], page['sheetName'] if names_by_id[page['workbookId']].endswith('.xlsx') else page['sheetIndex']) for page in pages]

    CHECK.equal(order(straight, 'ja-main'), natural, '取り込みと同時に出力先へ入れたページは、選んだ順によらずファイル名の順')
    CHECK.equal(order(later, 'none'), natural, '未振り分けでも同じ順')
    answer = server.post('/api/v2/items/assign-unassigned', {'packId': later})
    CHECK.equal((answer['movedCount'], order(later, 'ja-main')), (len(natural), natural), 'まとめて配置しても同じ順')
    if not with_excel:
        return

    # 1枚だけ先に手で動かしてから、残りをまとめて配置する。数字シートは数字の順にそろい、ほかのページは後ろに入る。
    server.post('/api/v2/layout/restore', {'packId': later, 'snapshotId': answer['snapshotId']})
    CHECK.equal(order(later, 'none'), natural, '元に戻すと未振り分けの順も戻る')
    structure = server.get('/api/state')['structure']
    owned = {record['workbookId'] for record in structure['workbooks'] if record['packId'] == later}
    second = next(page['pageId'] for page in structure['pages'] if page['workbookId'] in owned and page['sheetName'] == '2')
    others = [page['pageId'] for page in sorted(structure['pages'], key=lambda page: page['order']) if page['workbookId'] in owned and page['pageId'] != second]
    server.post('/api/v2/items/reorder', {'packId': later, 'targets': {'main': [second], 'unassigned': others}})
    server.post('/api/v2/items/assign-unassigned', {'packId': later})
    CHECK.equal(order(later, 'ja-main'), natural[1:4] + natural[:1] + natural[4:], '手で動かしたあとでも、数字シートは数字の順に入る')


def test_excel_lost(work, area):
    """変換の途中でExcelが終わっても、原稿やほかの資料のせいにせず、やり直せば取り込める。

    Excelが終わる瞬間は外から狙えないので、ブックを開いた直後に自分のExcelを終わらせる行を足した写しで
    確かめる。指示ファイルの中身が stopped なら、固まったExcelを監視が止めたときと同じ印も残す。"""
    app = copy_app(work / 'lost-excel-app')
    opened = b'$book = Open-ExcelWorkbookSafe $excel $tmpPath $true'
    lose = (b"; if ((Test-Path -LiteralPath $env:REPORTBINDER_TEST_LOSE_EXCEL) -and $Script:OwnedExcelProcessId -gt 0) {"
            b" if ([IO.File]::ReadAllText($env:REPORTBINDER_TEST_LOSE_EXCEL) -eq 'stopped') { [IO.File]::WriteAllText($Script:ExcelWatchdogKilledPath, 'timeout') };"
            b" Stop-Process -Id $Script:OwnedExcelProcessId -Force; Wait-Process -Id $Script:OwnedExcelProcessId -Timeout 30 -ErrorAction SilentlyContinue }")
    source = (app / 'server.ps1').read_bytes()
    CHECK.equal(source.count(opened), 1, 'ブックを開く行が1つだけある（無ければ、この検査の差し込み位置を直す）')
    (app / 'server.ps1').write_bytes(source.replace(opened, opened + lose))
    order = work / 'lose-excel.txt'
    folder = area / '途中で終わるExcel'
    folder.mkdir()
    write_xlsx(folder / '1_決算.xlsx', [('1', True), ('参考', True)])
    write_xlsx(folder / '2_内訳.xlsx', [('1', True)])
    write_docx(folder / '3_説明.docx')
    server = Server(app, work, 's4', {'REPORTBINDER_TEST_LOSE_EXCEL': str(order)})
    try:
        server.wait_ready()
        pack = quick_start(server, folder)['packId']
        ids = {Path(row['relativePath']).name: row['sourceId'] for row in register(server, pack, ['1_決算.xlsx', '2_内訳.xlsx', '3_説明.docx'])['result']['registered']}

        def convert(*names):
            return server.post('/api/v2/sources/render/start', {'packId': pack, 'sourceIds': [ids[name] for name in names]})['jobId']

        def outcome(name):
            record = sources_by_name(server.get('/api/state'))[name]
            return record['lastRenderErrorCode'] or '', record['lastRenderHumanError'] or '', (record['matchedSheetCount'], record['excludedVisibleSheets'], record['availableVisibleSheets'])

        order.write_text('crashed', encoding='ascii')
        wait_render(server, convert('1_決算.xlsx'))
        CHECK.equal(outcome('1_決算.xlsx'), ('render-failed', 'Excelが途中で終了したため、シートを読み取れませんでした。もう一度変換してください。', (1, ['参考'], ['1', '参考'])), 'Excelが落ちたとき、数字名のシートが無いとは言わない')

        order.write_text('stopped', encoding='ascii')
        with held_open(folder / '3_説明.docx', SHARE_NONE):
            wait_render(server, convert('1_決算.xlsx', '2_内訳.xlsx', '3_説明.docx'))
        found = {name: outcome(name) for name in ids}
        CHECK.equal({name: code for name, (code, _, _) in found.items()}, {'1_決算.xlsx': 'timeout', '2_内訳.xlsx': 'timeout', '3_説明.docx': 'file-locked'}, 'Excelを止めたあとでも、ほかの形式の失敗は本来の理由')
        CHECK.ok('進まなくなったため中止しました' in found['1_決算.xlsx'][1], '止めた理由が分かる', found['1_決算.xlsx'][1])
        CHECK.equal(found['1_決算.xlsx'][2], (1, ['参考'], ['1', '参考']), '読めなかった結果で、シートの診断を上書きしない')
        for name, (_, message, _) in found.items():
            readable(message, f'途中で終わったときの説明（{name}）')

        order.unlink()
        rendered(server, convert('1_決算.xlsx', '2_内訳.xlsx'), '原因が無くなれば、同じ操作で取り込める')
        CHECK.equal([outcome(name)[:2] for name in ('1_決算.xlsx', '2_内訳.xlsx')], [('', '')] * 2, '取り込めたら失敗の表示が消える')
    finally:
        CHECK.equal(server.close(), 0, '途中で終わったExcelの確認用サーバーのプロセスが残らない')


# ---------------------------------------------------------------- 実行
def repo_status():
    """リポジトリに何か残していないかを、実行の前後で比べる。"""
    result = subprocess.run(['git', '-C', str(REPO), 'status', '--porcelain', '--ignored'], capture_output=True, creationflags=0x08000000)
    if result.returncode != 0:
        return None
    return sorted(line for line in result.stdout.decode('utf-8', 'replace').splitlines() if line[3:].startswith(('tests/', 'app/')) and line[:2] in ('??', '!!'))


def run(label, action, *args):
    print(label)
    started = time.monotonic()
    try:
        return action(*args)
    except Exception:
        CHECK.ok(False, f'{label} が途中で止まった', traceback.format_exc())
        return None
    finally:
        print(f'  {time.monotonic() - started:.0f}秒')


def main(wanted):
    started, status_before = time.monotonic(), repo_status()
    work = Path(tempfile.mkdtemp(prefix='rb-qi-'))
    server, bulk = None, None

    def chosen(number):
        return not wanted or number in wanted

    try:
        area = work / '原稿'
        area.mkdir()
        server = Server(ROOT / 'app', work, 's1')
        server.wait_ready()
        if chosen('1'):
            run('1. フォルダーを選んですぐ始める', test_quick_start, server, area)
        if chosen('1b'):
            run('1b. フォルダー選択画面から始める', test_folder_dialog, work, area)
        if chosen('2'):
            run('2. 取り込みと配置先の優先順位', test_register_targets, server, area)
        if chosen('2b'):
            run('2b. 必要原稿との自動紐付け', test_requirement_links, server, area)
        if chosen('3') or chosen('6'):
            bulk = run('3. 未振り分けの一括配置', test_assign_unassigned, server, area)
        if chosen('4'):
            run('4. ファイルの状態と点検', test_file_health, server, area)
        if chosen('4b'):
            run('4b. 開いたままの出力PDF', test_output_locked, server, area)
        if chosen('5'):
            run('5. Excelのシートの選び方', test_excel_sheets, server, area, excel_available())
        if chosen('5b'):
            run('5b. ページの並び順', test_page_order, server, area, excel_available())
        if chosen('5c') and excel_available():
            run('5c. 変換の途中でExcelが終わったとき', test_excel_lost, work, area)
        elif chosen('5c'):
            CHECK.skip('Excelが無いため、変換の途中でExcelが終わったときの案内は確かめていません。')
        if bulk and chosen('6'):
            quick_start(server, bulk[0])
        CHECK.equal(server.close(), 0, '終了後にサーバー・変換・Excelのプロセスが残らない')
        if bulk and chosen('6'):
            run('6. 以前の版のデータ', test_older_data, server, work, *bulk[1:])
    except Exception:
        CHECK.ok(False, 'テストが途中で止まった', traceback.format_exc())
    finally:
        if server is not None and not server.log.closed:
            CHECK.equal(server.close(), 0, '中断時もプロセスが残らない')
        for _ in range(20):
            # 変更点画像の置き場所は260文字を超えるため、長いパスのまま消せる書き方で渡す。
            shutil.rmtree('\\\\?\\' + str(work), ignore_errors=True)
            if not work.exists():
                break
            time.sleep(0.5)
        CHECK.ok(not work.exists(), '一時フォルダーを片付けた', str(work))
        CHECK.equal(repo_status(), status_before, 'リポジトリに何も残していない')
    for text in CHECK.failures:
        print('NG: ' + text)
    print(f'quick-intake-and-diagnostics: 合格 {CHECK.passed} / 失敗 {len(CHECK.failures)} / 省略 {len(CHECK.skipped)}（{time.monotonic() - started:.0f}秒）')
    return 1 if CHECK.failures else 0


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace', line_buffering=True)
    sys.exit(main(set(sys.argv[1:])))
