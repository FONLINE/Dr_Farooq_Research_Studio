"""Cross-platform unit tests for Dr. Farooq Research Studio."""

from __future__ import annotations

import base64
import http.client
import io
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import unittest
from unittest import mock
import urllib.parse

# Ensure src/ is importable when running unittest from repository root
REPO_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from dr_farooq_research_studio import paths


class IsolatedAppEnvMixin:
    """Safely redirect all module-level data/output/token paths into a temporary directory."""

    _PATCH_ATTRS = (
        "DATA_DIR",
        "ACTIVE_DB_CFG",
        "DB_FILE",
        "HTML_OUTPUT",
        "DOSSIER_OUTPUT",
        "OCR_CACHE_FILE",
        "BRIDGE_TOKEN_FILE",
        "BRIDGE_TOKEN",
        "TRASH_FOLDER",
        "QUARANTINE_FOLDER",
        "TESSDATA_DIR",
    )

    def _setup_isolated_app(self):
        self._tmp = tempfile.TemporaryDirectory()
        self._prev_data_dir = os.environ.get("DRFAROOQ_DATA_DIR")
        os.environ["DRFAROOQ_DATA_DIR"] = self._tmp.name
        from dr_farooq_research_studio import app

        self.app = app
        self._saved_attrs = {k: getattr(app, k) for k in self._PATCH_ATTRS}

        base = Path(self._tmp.name)
        app.DATA_DIR = base
        app.ACTIVE_DB_CFG = base / ".active_database_path"
        app.DB_FILE = base / "library_database.json"
        app.HTML_OUTPUT = base / "My_Ultimate_Library.html"
        app.DOSSIER_OUTPUT = base / "Conceptual_Research_Dossier.html"
        app.OCR_CACHE_FILE = base / "ocr_text_cache.json"
        app.BRIDGE_TOKEN_FILE = base / ".studio_bridge_token"
        app.TRASH_FOLDER = base / "Deleted_Files_Bin"
        app.QUARANTINE_FOLDER = base / "Duplicate_Books_Quarantine"
        app.TESSDATA_DIR = base / "tessdata"
        app.BRIDGE_TOKEN = app.get_or_create_bridge_token()
        app.DB_INDEX.invalidate()
        with app.MUPDF_LOCK:
            for _, (_, doc) in list(app.PDF_CACHE._docs.items()):
                try:
                    doc.close()
                except Exception:
                    pass
            app.PDF_CACHE._docs.clear()
            app.PDF_CACHE._pages.clear()

    def _teardown_isolated_app(self):
        self.app.DB_INDEX.invalidate()
        with self.app.MUPDF_LOCK:
            for _, (_, doc) in list(self.app.PDF_CACHE._docs.items()):
                try:
                    doc.close()
                except Exception:
                    pass
            self.app.PDF_CACHE._docs.clear()
            self.app.PDF_CACHE._pages.clear()
        for k, val in self._saved_attrs.items():
            setattr(self.app, k, val)
        if self._prev_data_dir is None:
            os.environ.pop("DRFAROOQ_DATA_DIR", None)
        else:
            os.environ["DRFAROOQ_DATA_DIR"] = self._prev_data_dir
        self._tmp.cleanup()


class TestCrossPlatformPaths(unittest.TestCase):
    def test_data_dir_override_creates_writable_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            custom_dir = Path(tmp) / "studio_data"
            prev = os.environ.get("DRFAROOQ_DATA_DIR")
            os.environ["DRFAROOQ_DATA_DIR"] = str(custom_dir)
            try:
                resolved = paths.get_data_dir()
                self.assertEqual(resolved, custom_dir.resolve())
                self.assertTrue(resolved.is_dir())
                probe = resolved / "write_test.txt"
                probe.write_text("ok", encoding="utf-8")
                self.assertEqual(probe.read_text(encoding="utf-8"), "ok")
            finally:
                if prev is None:
                    os.environ.pop("DRFAROOQ_DATA_DIR", None)
                else:
                    os.environ["DRFAROOQ_DATA_DIR"] = prev

    def test_path_to_file_uri_handles_spaces_and_unicode(self):
        with tempfile.TemporaryDirectory() as tmp:
            sample = Path(tmp) / "کتاب research #1.pdf"
            sample.write_bytes(b"%PDF-1.4")
            uri = paths.path_to_file_uri(sample)
            self.assertTrue(uri.startswith("file:///"))
            self.assertNotIn(" ", uri)
            self.assertNotIn("#", uri)

    def test_get_all_drives_returns_non_empty_list(self):
        drives = paths.get_all_drives()
        self.assertIsInstance(drives, list)
        self.assertGreater(len(drives), 0)
        for d in drives:
            self.assertTrue(Path(d).exists())

    def test_get_drive_label_returns_string(self):
        label = paths.get_drive_label(Path.home())
        self.assertIsInstance(label, str)
        self.assertTrue(len(label) > 0)

    def test_is_path_online_for_existing_path(self):
        drives = paths.get_all_drives()
        self.assertTrue(paths.is_path_online(Path.home(), drives))

    def test_get_ui_fonts_returns_pair(self):
        sans, mono = paths.get_ui_fonts()
        self.assertTrue(isinstance(sans, str) and sans)
        self.assertTrue(isinstance(mono, str) and mono)

    def test_bundled_assets_exist(self):
        self.assertTrue(paths.get_resource_path("assets", "app_icon.ico").is_file())
        self.assertTrue(paths.get_resource_path("assets", "app_icon.png").is_file())
        self.assertTrue(paths.get_resource_path("assets", "author_photo.jpg").is_file())
        self.assertTrue(paths.get_resource_path("docs", "User_Guide.html").is_file())


class TestAppCoreFunctions(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()

    def tearDown(self):
        self._teardown_isolated_app()

    def test_atomic_database_save_and_load(self):
        db_file = Path(self._tmp.name) / "test_db.json"
        payload = {"/books/sample.pdf": {"title": "اردو کتاب", "pages": 12}}
        self.app.save_database(payload, db_file)
        loaded = self.app.load_database(db_file)
        self.assertEqual(loaded, payload)

    def test_file_hash_is_sha256_hex(self):
        sample = Path(self._tmp.name) / "note.txt"
        sample.write_text("Research notes on philosophy", encoding="utf-8")
        digest = self.app.get_file_hash(sample)
        self.assertIsNotNone(digest)
        self.assertEqual(len(digest), 64)

    def test_extract_context_windows(self):
        text = "In this chapter Hegel discusses dialectics and history in detail."
        snips = self.app.extract_context_windows(text, "Hegel", window=20)
        self.assertEqual(len(snips), 1)
        self.assertIn("Hegel", snips[0])


class TestDatabaseDiscovery(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()

    def tearDown(self):
        self._teardown_isolated_app()

    def test_validate_database_dict_accepts_library_and_rejects_arbitrary_json(self):
        self.assertEqual(self.app.validate_database_dict({}), (False, 0))
        self.assertEqual(self.app.validate_database_dict(["not", "a", "dict"]), (False, 0))
        self.assertEqual(self.app.validate_database_dict({"name": "pkg", "version": "1.0"}), (False, 0))

        valid = {
            "C:\\Books\\sample.pdf": {"title": "Philosophy", "path": "C:\\Books\\sample.pdf", "type": "pdf"}
        }
        self.assertEqual(self.app.validate_database_dict(valid), (True, 1))

    def test_inspect_database_file_filters_ocr_cache_and_non_db_json(self):
        base = Path(self._tmp.name)
        valid_db = base / "library_database.json"
        self.app.save_database(
            {"C:\\Books\\a.pdf": {"title": "A", "path": "C:\\Books\\a.pdf", "folder": "Books", "type": "pdf"}},
            valid_db,
        )
        ocr_file = base / "ocr_text_cache.json"
        ocr_file.write_text(json.dumps({"a.pdf::p1": "text"}), encoding="utf-8")
        other_json = base / "settings.json"
        other_json.write_text(json.dumps({"theme": "dark", "port": 8765}), encoding="utf-8")
        hidden_json = base / ".hidden_db.json"
        hidden_json.write_text(valid_db.read_text(encoding="utf-8"), encoding="utf-8")

        info = self.app.inspect_database_file(valid_db)
        self.assertIsNotNone(info)
        self.assertEqual(info["entry_count"], 1)
        self.assertIsNone(self.app.inspect_database_file(ocr_file))
        self.assertIsNone(self.app.inspect_database_file(other_json))
        self.assertIsNone(self.app.inspect_database_file(hidden_json))

    def test_discover_existing_databases_finds_temp_db_and_marks_active(self):
        base = Path(self._tmp.name)
        active_db = base / "library_database.json"
        self.app.save_database(
            {"C:\\Books\\one.pdf": {"title": "One", "path": "C:\\Books\\one.pdf", "type": "pdf"}},
            active_db,
        )
        extra_dir = base / "BackupProfiles"
        extra_dir.mkdir()
        extra_db = extra_dir / "urdu_library_backup.json"
        self.app.save_database(
            {"C:\\Books\\two.pdf": {"title": "Two", "path": "C:\\Books\\two.pdf", "type": "pdf"}},
            extra_db,
        )

        found = self.app.discover_existing_databases(extra_roots=[extra_dir], deep=False)
        found_names = [d["name"] for d in found]
        self.assertIn("library_database.json", found_names)
        self.assertIn("urdu_library_backup.json", found_names)
        self.assertTrue(found[0]["is_active"])


class TestFastScanner(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()

    def tearDown(self):
        self._teardown_isolated_app()

    def test_fast_scan_files_skips_ignored_dirs_and_honors_cancel(self):
        base = Path(self._tmp.name) / "scan_root"
        (base / "Sub").mkdir(parents=True)
        (base / "node_modules").mkdir()
        (base / "__pycache__").mkdir()

        pdf_file = base / "Sub" / "research_book.pdf"
        txt_file = base / "notes.txt"
        img_file = base / "cover.jpg"
        ignored_1 = base / "node_modules" / "skip.pdf"
        ignored_2 = base / "__pycache__" / "skip2.pdf"

        pdf_file.write_bytes(b"%PDF-1.4")
        txt_file.write_text("hello", encoding="utf-8")
        img_file.write_bytes(b"img")
        ignored_1.write_bytes(b"%PDF-1.4")
        ignored_2.write_bytes(b"%PDF-1.4")

        found = self.app.fast_scan_files([str(base)], {".pdf": "pdf", ".txt": "text"})
        names = sorted(item[1] for item in found)
        self.assertEqual(names, ["notes.txt", "research_book.pdf"])
        for item in found:
            self.assertGreater(item[4], 0)
            self.assertGreater(item[5], 0)

        cancel_evt = threading.Event()
        cancel_evt.set()
        cancelled = self.app.fast_scan_files([str(base)], {".pdf": "pdf"}, cancel_event=cancel_evt)
        self.assertEqual(cancelled, [])


class TestHtmlAndBibliography(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()
        self.node_bin = shutil.which("node")

    def tearDown(self):
        self._teardown_isolated_app()

    def test_generated_library_and_dossier_scripts_pass_node_syntax_check(self):
        if not self.node_bin:
            self.skipTest("Node.js not installed")

        sample_pdf = Path(self._tmp.name) / "sample.pdf"
        sample_pdf.write_bytes(b"%PDF-1.4")
        db = {
            str(sample_pdf): {
                "title": "ردِ تشکیل اور جدید ادب",
                "path": str(sample_pdf),
                "folder": "UrduStudies",
                "drive_label": "Local",
                "type": "pdf",
                "pages": 120,
                "size_mb": 2.5,
                "hash": "a" * 64,
                "mtime": 1700000000.0,
                "thumb": self.app.make_badge_svg_b64("PDF", "#263238", "PDF"),
                "snippet": "ردِ تشکیل پر ایک اہم تحقیق",
                "tag": "Criticism",
                "note": "Chapter 1",
            }
        }
        self.app.generate_html_interface(db)
        self.app.build_research_dossier_html(
            ["ردِ تشکیل", "Hegel"],
            {"ردِ تشکیل": 1, "Hegel": 0},
            {},
            [
                {
                    "term": "ردِ تشکیل",
                    "title": "ردِ تشکیل اور جدید ادب",
                    "folder": "UrduStudies",
                    "date": "2023-11-14",
                    "path": str(sample_pdf),
                    "url": paths.path_to_file_uri(sample_pdf) + "#page=1",
                    "page": 1,
                    "mode": "unicode",
                    "snippet": "ردِ تشکیل پر ایک اہم تحقیق",
                }
            ],
        )

        for html_path in (self.app.HTML_OUTPUT, self.app.DOSSIER_OUTPUT):
            html_text = html_path.read_text(encoding="utf-8")
            scripts = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", html_text, flags=re.DOTALL)
            self.assertGreaterEqual(len(scripts), 1)
            for idx, body in enumerate(scripts):
                js_probe = Path(self._tmp.name) / f"{html_path.stem}_{idx}.js"
                js_probe.write_text(body, encoding="utf-8")
                res = subprocess.run([self.node_bin, "--check", str(js_probe)], capture_output=True, text=True)
                self.assertEqual(res.returncode, 0, msg=f"Syntax check failed in {html_path.name}: {res.stderr}")

        bib_probe = Path(self._tmp.name) / "bib_runtime.js"
        bib_probe.write_text(self.app.BIB_VIEWER_SCRIPT, encoding="utf-8")
        res = subprocess.run([self.node_bin, "--check", str(bib_probe)], capture_output=True, text=True)
        self.assertEqual(res.returncode, 0, msg=f"BIB_VIEWER_SCRIPT syntax error: {res.stderr}")

    def test_bibliography_runtime_search_highlight_sort_and_print_options(self):
        if not self.node_bin:
            self.skipTest("Node.js not installed")

        harness = Path(self._tmp.name) / "test_bib_dom.js"
        bib_js_path = Path(self._tmp.name) / "bib_runtime.js"
        bib_js_path.write_text(self.app.BIB_VIEWER_SCRIPT, encoding="utf-8")

        harness_code = r"""
const assert = require("assert");
const fs = require("fs");
const vm = require("vm");

function makeClassList() {
    const set = new Set();
    return {
        toggle(cls, force) {
            if (force === undefined) {
                if (set.has(cls)) { set.delete(cls); return false; }
                set.add(cls); return true;
            }
            if (force) set.add(cls); else set.delete(cls);
            return !!force;
        },
        contains(cls) { return set.has(cls); }
    };
}

function makeEl(id, extra = {}) {
    return Object.assign({
        id,
        value: "",
        checked: false,
        innerHTML: "",
        innerText: "",
        style: {},
        listeners: {},
        addEventListener(evt, fn) { this.listeners[evt] = fn; },
        focus() {},
        querySelectorAll() { return []; }
    }, extra);
}

const elements = {
    bibSearchBox: makeEl("bibSearchBox", { value: "" }),
    bibLangFilter: makeEl("bibLangFilter", { value: "all" }),
    bibSortSelect: makeEl("bibSortSelect", { value: "alpha_asc" }),
    bibHeadingInput: makeEl("bibHeadingInput", { value: "Custom Bibliography Heading" }),
    optShowPath: makeEl("optShowPath", { checked: true }),
    optShowMeta: makeEl("optShowMeta", { checked: true }),
    optShowNotes: makeEl("optShowNotes", { checked: true }),
    optPrintMarks: makeEl("optPrintMarks", { checked: false }),
    bibDocHeading: makeEl("bibDocHeading"),
    urduSecWrap: makeEl("urduSecWrap"),
    engSecWrap: makeEl("engSecWrap"),
    urduBibList: makeEl("urduBibList"),
    engBibList: makeEl("engBibList"),
    bibEmptyState: makeEl("bibEmptyState"),
    bibMatchCount: makeEl("bibMatchCount"),
    bibClearSearchBtn: makeEl("bibClearSearchBtn"),
    bibBannerSummary: makeEl("bibBannerSummary"),
    bibPrintBtn: makeEl("bibPrintBtn"),
    copyBibBtn: makeEl("copyBibBtn"),
    bibWordBtn: makeEl("bibWordBtn"),
    bibContentArea: makeEl("bibContentArea")
};

const context = {
    window: {},
    document: {
        readyState: "complete",
        body: { classList: makeClassList() },
        getElementById(id) { return elements[id] || null; },
        addEventListener() {}
    },
    navigator: {},
    URL: { createObjectURL() { return "blob:mock"; }, revokeObjectURL() {} },
    Blob: function () {},
    alert() {},
    setTimeout,
    Intl,
    RegExp,
    String,
    Array,
    Object,
    parseInt
};
context.window = context;
context.window.BIB_DATA = {
    generatedAt: "2026-12-11",
    sourceLabel: "test_db.json",
    items: [
        { t: "ردِ تشکیل اور معنی", f: "Criticism", p: "D:\\Books\\urdu.pdf", pg: 110, yr: "2020", dt: "2020-01-01", tp: "pdf", dl: "D:", tg: "Deconstruction", nt: "Key source", isUrdu: true },
        { t: "Modern C++ (2024)", f: "Programming", p: "D:\\Books\\cpp.pdf", pg: 450, yr: "2024", dt: "2024-05-01", tp: "pdf", dl: "D:", tg: "Compiler", nt: "", isUrdu: false },
        { t: "Alpha Philosophy", f: "Ethics", p: "D:\\Books\\alpha.pdf", pg: 85, yr: "2018", dt: "2018-03-01", tp: "pdf", dl: "D:", tg: "", nt: "Intro", isUrdu: false }
    ]
};

vm.runInNewContext(fs.readFileSync(process.argv[2], "utf8"), context);

// 1. Initial state
assert.strictEqual(elements.bibMatchCount.innerText, "Showing: 3 / 3");
assert.strictEqual(elements.urduSecWrap.style.display, "");
assert.strictEqual(elements.engSecWrap.style.display, "");
assert.ok(elements.bibDocHeading.innerText.includes("Custom Bibliography Heading"));

// 2. Regex-metacharacter search ("C++")
elements.bibSearchBox.value = "C++";
context.renderBibliography();
assert.strictEqual(elements.bibMatchCount.innerText, "Showing: 1 / 3");
assert.strictEqual(elements.urduSecWrap.style.display, "none");
assert.strictEqual(elements.engSecWrap.style.display, "");
assert.ok(elements.engBibList.innerHTML.includes("<mark>C++</mark>"));
assert.ok(elements.bibBannerSummary.innerText.includes("Visible Entries: 1 of 3"));

// 3. Urdu search
elements.bibSearchBox.value = "ردِ";
context.renderBibliography();
assert.strictEqual(elements.bibMatchCount.innerText, "Showing: 1 / 3");
assert.strictEqual(elements.engSecWrap.style.display, "none");
assert.ok(elements.urduBibList.innerHTML.includes("<mark>ردِ</mark>"));

// 4. Clear search and toggle display/print options
context.clearBibSearch();
assert.strictEqual(elements.bibMatchCount.innerText, "Showing: 3 / 3");
elements.optShowPath.checked = false;
elements.optShowMeta.checked = false;
elements.optShowNotes.checked = false;
elements.optPrintMarks.checked = true;
context.renderBibliography();
assert.ok(!elements.engBibList.innerHTML.includes("bib-path"));
assert.ok(!elements.engBibList.innerHTML.includes("bib-meta"));
assert.ok(!elements.engBibList.innerHTML.includes("bib-note"));
assert.strictEqual(context.document.body.classList.contains("print-marks"), true);

// 5. Language filter
elements.bibLangFilter.value = "urdu";
context.renderBibliography();
assert.strictEqual(elements.bibMatchCount.innerText, "Showing: 1 / 3");
assert.strictEqual(elements.engSecWrap.style.display, "none");
"""
        harness.write_text(harness_code, encoding="utf-8")
        res = subprocess.run([self.node_bin, str(harness), str(bib_js_path)], capture_output=True, text=True)
        self.assertEqual(res.returncode, 0, msg=f"Bibliography JS behavioral test failed:\n{res.stderr}\n{res.stdout}")

        # Also verify the generated My_Ultimate_Library.html -> generateBibliography() emits valid HTML & JS
        sample_pdf = Path(self._tmp.name) / "bib_probe.pdf"
        sample_pdf.write_bytes(b"%PDF-1.4")
        self.app.generate_html_interface(
            {
                str(sample_pdf): {
                    "title": "C++ (2024) & ردِ تشکیل",
                    "path": str(sample_pdf),
                    "folder": "TestFolder",
                    "type": "pdf",
                    "pages": 50,
                    "size_mb": 1.2,
                    "mtime": 1700000000.0,
                    "thumb": self.app.make_badge_svg_b64("PDF", "#263238", "PDF"),
                    "snippet": "",
                    "tag": "Tag</script>",
                    "note": "Note",
                }
            }
        )
        html_src = self.app.HTML_OUTPUT.read_text(encoding="utf-8")
        main_script = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", html_src, flags=re.DOTALL)[-1]
        e2e_probe = Path(self._tmp.name) / "e2e_bib_gen.js"
        e2e_probe.write_text(
            r"""
const assert = require("assert");
const fs = require("fs");
const vm = require("vm");
let capturedHtml = null;
const ctx = {
    window: {
        LIBRARY_BOOKS: [{ id: 0, t: "C++ (2024) & ردِ تشکیل", f: "TestFolder", p: "C:\\\\a.pdf", pg: 50, yr: "2024", dt: "2024-01-01", tp: "pdf", dl: "C:", tg: "Tag</script>", nt: "Note" }],
        innerWidth: 1200,
        addEventListener() {},
        open(url) { return { url }; }
    },
    document: { addEventListener() {}, getElementById() { return { addEventListener() {} }; } },
    Intl,
    URL: { createObjectURL(blob) { capturedHtml = blob.parts.join(""); return "blob:test"; } },
    Blob: function (parts) { this.parts = parts; },
    alert(msg) { throw new Error("Unexpected alert: " + msg); },
    String, Array, Object, Set, Map, JSON, Date, RegExp, Math
};
ctx.window.window = ctx.window;
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2], "utf8"), ctx);
vm.runInContext("filteredBooks = window.LIBRARY_BOOKS; generateBibliography(false);", ctx);
assert.ok(capturedHtml && capturedHtml.includes("Content-Security-Policy"));
assert.ok(!capturedHtml.includes("Tag</script>"));
fs.writeFileSync(process.argv[3], capturedHtml, "utf8");
""",
            encoding="utf-8",
        )
        main_js_file = Path(self._tmp.name) / "main_inline.js"
        main_js_file.write_text(main_script, encoding="utf-8")
        bib_html_out = Path(self._tmp.name) / "generated_bib.html"
        e2e_res = subprocess.run(
            [self.node_bin, str(e2e_probe), str(main_js_file), str(bib_html_out)],
            capture_output=True,
            text=True,
        )
        self.assertEqual(e2e_res.returncode, 0, msg=f"End-to-end generateBibliography failed:\n{e2e_res.stderr}")
        bib_scripts = re.findall(
            r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>",
            bib_html_out.read_text(encoding="utf-8"),
            flags=re.DOTALL,
        )
        self.assertEqual(len(bib_scripts), 2)
        for idx, bscript in enumerate(bib_scripts):
            p_js = Path(self._tmp.name) / f"emitted_bib_{idx}.js"
            p_js.write_text(bscript, encoding="utf-8")
            chk = subprocess.run([self.node_bin, "--check", str(p_js)], capture_output=True, text=True)
            self.assertEqual(chk.returncode, 0, msg=f"Emitted bib script {idx} failed syntax check: {chk.stderr}")


class TestBridgeAndHtmlSecurity(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()

    def tearDown(self):
        self._teardown_isolated_app()

    def test_bridge_auth_origin_allowlist_and_note_persistence(self):
        base = Path(self._tmp.name)
        indexed_file = base / "indexed_note.txt"
        unindexed_file = base / "secret_unindexed.txt"
        indexed_file.write_text("indexed content", encoding="utf-8")
        unindexed_file.write_text("private content", encoding="utf-8")

        self.app.save_database(
            {
                str(indexed_file): {
                    "title": "Indexed Note",
                    "path": str(indexed_file),
                    "folder": base.name,
                    "type": "text",
                    "size_mb": 0.01,
                    "mtime": 1700000000.0,
                    "thumb": "svg:abc",
                }
            }
        )

        srv = self.app.ThreadedBridgeServer(("127.0.0.1", 0), self.app.StudioBridgeHandler)
        port = srv.server_address[1]
        t = threading.Thread(target=srv.serve_forever, daemon=True)
        t.start()
        token = self.app.BRIDGE_TOKEN

        try:
            def _req(method, path, headers=None, body=None):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=5)
                conn.request(method, path, body=body, headers=headers or {})
                resp = conn.getresponse()
                raw = resp.read().decode("utf-8")
                hdrs = {k.lower(): v for k, v in resp.getheaders()}
                conn.close()
                return resp.status, hdrs, json.loads(raw)

            # 1. Missing token rejected
            st, _, _ = _req("GET", "/ping")
            self.assertEqual(st, 403)

            # 2. Query-param token ONLY rejected (must be X-Studio-Token header)
            st, _, _ = _req("GET", f"/ping?token={urllib.parse.quote(token)}")
            self.assertEqual(st, 403)

            # 3. Evil Origin rejected even with valid token
            st, _, _ = _req("GET", "/ping", headers={"X-Studio-Token": token, "Origin": "https://evil.example"})
            self.assertEqual(st, 403)

            # 4. Valid header + null Origin accepted with security headers
            st, hdrs, data = _req("GET", "/ping", headers={"X-Studio-Token": token, "Origin": "null"})
            self.assertEqual(st, 200)
            self.assertEqual(data["status"], "ok")
            self.assertEqual(hdrs.get("x-content-type-options"), "nosniff")
            self.assertEqual(hdrs.get("x-frame-options"), "DENY")

            # 5. Unindexed file blocked on read_page
            st, _, _ = _req(
                "GET",
                "/read_page?path=" + urllib.parse.quote(str(unindexed_file)),
                headers={"X-Studio-Token": token, "Origin": "null"},
            )
            self.assertEqual(st, 403)

            # 6. Indexed non-PDF blocked on read_page
            st, _, _ = _req(
                "GET",
                "/read_page?path=" + urllib.parse.quote(str(indexed_file)),
                headers={"X-Studio-Token": token, "Origin": "null"},
            )
            self.assertEqual(st, 400)

            # 7. Unindexed file cannot be deleted
            st, _, _ = _req(
                "POST",
                "/delete_file",
                headers={"X-Studio-Token": token, "Origin": "null", "Content-Type": "application/json"},
                body=json.dumps({"path": str(unindexed_file)}),
            )
            self.assertEqual(st, 403)
            self.assertTrue(unindexed_file.is_file())

            # 8. Indexed file save_note succeeds via JSON POST body
            st, _, res_note = _req(
                "POST",
                "/save_note",
                headers={"X-Studio-Token": token, "Origin": "null", "Content-Type": "application/json"},
                body=json.dumps({"path": str(indexed_file), "tag": "Important", "note": "Verified note"}),
            )
            self.assertEqual(st, 200)
            self.assertEqual(res_note["status"], "ok")
            reloaded = self.app.load_database()
            self.assertEqual(reloaded[str(indexed_file)]["tag"], "Important")
            self.assertEqual(reloaded[str(indexed_file)]["note"], "Verified note")
        finally:
            srv.shutdown()
            srv.server_close()

    def test_html_xss_and_thumb_sanitization(self):
        base = Path(self._tmp.name)
        sample_pdf = base / "doc.pdf"
        sample_pdf.write_bytes(b"%PDF-1.4")
        self.app.DB_FILE = base / "bad</script>db.json"

        malicious_db = {
            str(sample_pdf): {
                "title": "<script>alert(1)</script>",
                "path": str(sample_pdf),
                "folder": "javascript:alert(1)",
                "drive_label": "Local",
                "type": "pdf",
                "pages": "not-an-int",
                "size_mb": "bad",
                "mtime": 1700000000.0,
                "thumb": '" onerror="alert(1)',
                "snippet": "<img src=x onerror=alert(2)>",
            }
        }
        self.app.generate_html_interface(malicious_db)

        html_out = self.app.HTML_OUTPUT.read_text(encoding="utf-8")
        chunk_out = (base / "library_data_1.js").read_text(encoding="utf-8")
        self.assertIn("Content-Security-Policy", html_out)
        self.assertNotIn("bad</script>db.json", html_out)
        self.assertNotIn('onerror="alert(1)', chunk_out)

        chunk_payload = json.loads(chunk_out[len("window.LIBRARY_BOOKS = (window.LIBRARY_BOOKS || []).concat("):-2])
        self.assertEqual(chunk_payload[0]["pg"], 0)
        self.assertEqual(chunk_payload[0]["s"], 0.0)
        self.assertTrue(chunk_payload[0]["img"].startswith("svg:"))


class TestGuiSmoke(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()

    def tearDown(self):
        self._teardown_isolated_app()

    def test_gui_layout_alignment_and_switch_db_first(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tkinter display unavailable: {exc}")
        root.withdraw()
        try:
            gui = self.app.ResearchStudioGUI(root, auto_discover=False)
            self.assertEqual(gui.section1_buttons[0].button_text, "Switch / Load Database Profile (.json)...")
            for btn in gui.section1_buttons + gui.section2_buttons:
                self.assertEqual(int(btn.icon_slot.cget("width")), 34)
            self.assertTrue(hasattr(gui, "db_banner"))
            self.assertTrue(hasattr(gui, "progress_bar"))
            self.assertTrue(hasattr(gui, "stop_btn"))
            self.assertFalse(gui.stop_btn._enabled)

            gui.section1_buttons[0].set_enabled(False)
            self.assertFalse(gui.section1_buttons[0]._enabled)
            gui._on_button_hover_hint("Sample hint")
            self.assertIn("Sample hint", gui.live_action_lbl.cget("text"))
        finally:
            root.destroy()


class TestReaderAndPerformance(IsolatedAppEnvMixin, unittest.TestCase):
    def setUp(self):
        self._setup_isolated_app()
        self.node_bin = shutil.which("node")

    def tearDown(self):
        self._teardown_isolated_app()

    def test_db_index_cache_avoids_repeated_disk_parses(self):
        base = Path(self._tmp.name)
        sample_pdf = base / "BookOne.pdf"
        sample_pdf.write_bytes(b"%PDF-1.4")
        db_payload = {
            str(sample_pdf): {
                "title": "Book One",
                "path": str(sample_pdf),
                "folder": base.name,
                "type": "pdf",
                "size_mb": 2.0,
                "mtime": 1700000000.0,
                "thumb": "svg:abc",
            }
        }
        # Write directly without warming DB_INDEX so we measure cold load
        self.app.DB_FILE.write_text(json.dumps(db_payload), encoding="utf-8")
        self.app.DB_INDEX.invalidate()

        real_load = json.load
        with mock.patch.object(self.app.json, "load", wraps=real_load) as spy_load:
            for _ in range(10):
                self.assertEqual(self.app.DB_INDEX.find_key(str(sample_pdf)), str(sample_pdf))
                # Case-variant check on Windows / normpath
                self.assertEqual(self.app.DB_INDEX.find_key(str(base / "." / "BookOne.pdf")), str(sample_pdf))
            self.assertEqual(spy_load.call_count, 1)

            # Updating via save_database keeps DB_INDEX warm with zero extra json.load calls
            sample_pdf2 = base / "BookTwo.pdf"
            sample_pdf2.write_bytes(b"%PDF-1.4")
            db_payload[str(sample_pdf2)] = {
                "title": "Book Two",
                "path": str(sample_pdf2),
                "folder": base.name,
                "type": "pdf",
                "size_mb": 1.0,
                "mtime": 1700000001.0,
                "thumb": "svg:def",
            }
            self.app.save_database(db_payload)
            self.assertEqual(self.app.DB_INDEX.find_key(str(sample_pdf2)), str(sample_pdf2))
            self.assertEqual(self.app.DB_INDEX.get_stats()["total"], 2)
            self.assertEqual(spy_load.call_count, 1)

    def test_pdf_page_cache_caps_oversized_page_dimensions(self):
        import pymupdf
        from PIL import Image

        pdf_path = Path(self._tmp.name) / "oversized_scan.pdf"
        doc = pymupdf.open()
        doc.new_page(width=3000, height=4000)
        doc.save(str(pdf_path))
        doc.close()

        page_out, total_pages, img_b64 = self.app.PDF_CACHE.render_page(str(pdf_path), 1)
        self.assertEqual(page_out, 1)
        self.assertEqual(total_pages, 1)
        img = Image.open(io.BytesIO(base64.b64decode(img_b64)))
        self.assertLessEqual(max(img.width, img.height), 1800)

    def test_reader_book_switch_cancels_stale_responses(self):
        if not self.node_bin:
            self.skipTest("Node.js not installed")

        base = Path(self._tmp.name)
        pdf_a = base / "Book_A.pdf"
        pdf_b = base / "Book_B.pdf"
        pdf_a.write_bytes(b"%PDF-1.4")
        pdf_b.write_bytes(b"%PDF-1.4")

        self.app.generate_html_interface(
            {
                str(pdf_a): {
                    "title": "Book Alpha",
                    "path": str(pdf_a),
                    "folder": "Test",
                    "type": "pdf",
                    "pages": 10,
                    "size_mb": 1.0,
                    "mtime": 1700000000.0,
                    "thumb": "svg:abc",
                },
                str(pdf_b): {
                    "title": "Book Beta",
                    "path": str(pdf_b),
                    "folder": "Test",
                    "type": "pdf",
                    "pages": 12,
                    "size_mb": 1.0,
                    "mtime": 1700000001.0,
                    "thumb": "svg:def",
                },
            }
        )
        html_src = self.app.HTML_OUTPUT.read_text(encoding="utf-8")
        main_script = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", html_src, flags=re.DOTALL)[-1]
        main_js = base / "reader_switch_main.js"
        main_js.write_text(main_script, encoding="utf-8")

        probe = base / "test_reader_switch.js"
        probe.write_text(
            r"""
const assert = require("assert");
const fs = require("fs");
const vm = require("vm");

function makeClassList() {
    const s = new Set();
    return {
        toggle(c, f) { if (f === undefined) { if (s.has(c)) { s.delete(c); return false; } s.add(c); return true; } if (f) s.add(c); else s.delete(c); return !!f; },
        add(c) { s.add(c); },
        remove(c) { s.delete(c); },
        contains(c) { return s.has(c); }
    };
}
function makeEl(id, extra = {}) {
    return Object.assign({
        id,
        innerHTML: "",
        innerText: "",
        href: "",
        scrollTop: 0,
        style: {},
        classList: makeClassList(),
        addEventListener() {},
        querySelectorAll() { return []; },
        closest() { return null; }
    }, extra);
}

const els = {
    selectAreaBtn: makeEl("selectAreaBtn"),
    zoomLabelBtn: makeEl("zoomLabelBtn"),
    readerBookTitle: makeEl("readerBookTitle"),
    readerExternalLink: makeEl("readerExternalLink"),
    readerQuoteBox: makeEl("readerQuoteBox"),
    croppedImgPreview: makeEl("croppedImgPreview"),
    bookLeftPage: makeEl("bookLeftPage"),
    bookRightPage: makeEl("bookRightPage"),
    bookViewport: makeEl("bookViewport"),
    bookPagesFrame: makeEl("bookPagesFrame"),
    dirToggleBtn: makeEl("dirToggleBtn"),
    spreadToggleBtn: makeEl("spreadToggleBtn"),
    bookReaderOverlay: makeEl("bookReaderOverlay"),
    readerPageBadge: makeEl("readerPageBadge"),
    resumeBookBtn: makeEl("resumeBookBtn"),
    readerStage: makeEl("readerStage")
};

let bookAFetches = [];
let bookBFetches = [];

function fakeFetch(url, opts) {
    return new Promise((resolve, reject) => {
        const u = new URL(url);
        const path = u.searchParams.get("path") || "";
        const page = parseInt(u.searchParams.get("page") || "1", 10);
        const signal = opts && opts.signal;
        if (signal && signal.aborted) {
            const e = new Error("Aborted"); e.name = "AbortError";
            return reject(e);
        }
        const entry = { path, page, signal, resolve, reject };
        if (signal) {
            signal.addEventListener("abort", () => {
                const e = new Error("Aborted"); e.name = "AbortError";
                reject(e);
            }, { once: true });
        }
        if (path.includes("Book_A.pdf")) bookAFetches.push(entry);
        else bookBFetches.push(entry);
    });
}

const storage = new Map();
const ctx = {
    window: {
        LIBRARY_BOOKS: [
            { id: 0, t: "Book Alpha", p: process.argv[3], u: "file:///Book_A.pdf", f: "Test", tp: "pdf", pg: 10, on: 1, sn: "" },
            { id: 1, t: "Book Beta", p: process.argv[4], u: "file:///Book_B.pdf", f: "Test", tp: "pdf", pg: 12, on: 1, sn: "" }
        ],
        innerWidth: 800,
        addEventListener() {}
    },
    document: {
        getElementById(id) { return els[id] || null; },
        querySelectorAll() { return []; },
        addEventListener() {}
    },
    localStorage: {
        getItem(k) { return storage.has(k) ? storage.get(k) : null; },
        setItem(k, v) { storage.set(k, String(v)); },
        removeItem(k) { storage.delete(k); }
    },
    fetch: fakeFetch,
    AbortController,
    URLSearchParams,
    Intl,
    Map,
    Set,
    Promise,
    Error,
    setTimeout,
    clearTimeout,
    Math,
    String,
    Object,
    Array,
    JSON,
    parseInt
};
ctx.window.window = ctx.window;
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2], "utf8"), ctx);

(async () => {
    // 1. Open Book Alpha (leaves slow fetch pending)
    vm.runInContext("openClassicBookReader(0);", ctx);
    assert.strictEqual(els.readerBookTitle.innerText, "Book Alpha");
    assert.ok(els.bookLeftPage.innerHTML.includes("Loading"));
    assert.strictEqual(bookAFetches.length, 1);
    const staleA = bookAFetches[0];

    // 2. Immediately switch to Book Beta while Book Alpha is still in flight
    vm.runInContext("openClassicBookReader(1);", ctx);
    assert.strictEqual(els.readerBookTitle.innerText, "Book Beta");
    assert.strictEqual(staleA.signal.aborted, true, "Book A fetch must be aborted on switch");
    assert.strictEqual(bookBFetches.length, 1);

    // 3. Resolve Book Beta page 1
    bookBFetches[0].resolve({
        json: async () => ({ status: "ok", page: 1, total_pages: 12, img: "QkVUQV9QQUdFXzE=" })
    });
    await new Promise(r => setTimeout(r, 30));

    // Even if stale Book A somehow tries to resolve late, Book B must stay intact
    try {
        staleA.resolve({
            json: async () => ({ status: "ok", page: 1, total_pages: 10, img: "QUxQSEFfU1RBTEU=" })
        });
    } catch (e) {}
    await new Promise(r => setTimeout(r, 30));

    assert.strictEqual(els.readerBookTitle.innerText, "Book Beta");
    assert.ok(els.bookLeftPage.innerHTML.includes("QkVUQV9QQUdFXzE="));
    assert.ok(!els.bookLeftPage.innerHTML.includes("QUxQSEFfU1RBTEU="));
    // Clean up any scheduled prefetch timer
    vm.runInContext("closeBookReader();", ctx);
})().catch(err => { console.error(err); process.exit(1); });
""",
            encoding="utf-8",
        )
        res = subprocess.run(
            [self.node_bin, str(probe), str(main_js), str(pdf_a), str(pdf_b)],
            capture_output=True,
            text=True,
        )
        self.assertEqual(res.returncode, 0, msg=f"Reader book-switch test failed:\n{res.stderr}\n{res.stdout}")

    def test_html_staleness_and_bridge_rebuild(self):
        base = Path(self._tmp.name)
        pdf_a = base / "Alpha.pdf"
        pdf_a.write_bytes(b"%PDF-1.4")
        pdf_b = base / "Beta.pdf"
        pdf_b.write_bytes(b"%PDF-1.4")

        db_one = {
            str(pdf_a): {
                "title": "Alpha",
                "path": str(pdf_a),
                "folder": "Test",
                "type": "pdf",
                "size_mb": 0.5,
                "mtime": 1700000000.0,
                "thumb": "svg:a",
            }
        }
        self.app.save_database(db_one)
        self.assertTrue(self.app.is_html_interface_stale())

        self.app.generate_html_interface(db_one)
        self.assertFalse(self.app.is_html_interface_stale())

        html_text = self.app.HTML_OUTPUT.read_text(encoding="utf-8")
        self.assertIn(self.app.get_studio_html_marker(), html_text)
        self.assertIn('name="studio-db-sig"', html_text)

        if self.node_bin:
            scripts = re.findall(r"<script>([\s\S]*?)</script>", html_text)
            self.assertGreaterEqual(len(scripts), 1)
            for idx, scr in enumerate(scripts):
                js_file = base / f"studio_script_{idx}.js"
                js_file.write_text(scr, encoding="utf-8")
                chk = subprocess.run([self.node_bin, "--check", str(js_file)], capture_output=True, text=True)
                self.assertEqual(chk.returncode, 0, msg=f"Studio JS syntax error:\n{chk.stderr}")

        # Older HTML missing STUDIO_HTML_VERSION marker is flagged stale
        self.app.HTML_OUTPUT.write_text("<html><head><title>Old</title></head><body></body></html>", encoding="utf-8")
        self.assertTrue(self.app.is_html_interface_stale())

        self.app.generate_html_interface(db_one)
        self.assertFalse(self.app.is_html_interface_stale())

        # Adding an entry to DB makes HTML stale until rebuilt via bridge
        db_two = dict(db_one)
        db_two[str(pdf_b)] = {
            "title": "Beta",
            "path": str(pdf_b),
            "folder": "Test",
            "type": "pdf",
            "size_mb": 0.7,
            "mtime": 1700000001.0,
            "thumb": "svg:b",
        }
        self.app.save_database(db_two)
        self.assertTrue(self.app.is_html_interface_stale())

        srv = self.app.ThreadedBridgeServer(("127.0.0.1", 0), self.app.StudioBridgeHandler)
        port = srv.server_address[1]
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        token = self.app.BRIDGE_TOKEN
        try:
            def _req(method, path, body=None):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
                hdrs = {"X-Studio-Token": token, "Origin": "null", "Content-Type": "application/json"}
                conn.request(method, path, body=body, headers=hdrs)
                resp = conn.getresponse()
                data = json.loads(resp.read().decode("utf-8"))
                conn.close()
                return resp.status, data

            st, ping_before = _req("GET", "/ping")
            self.assertEqual(st, 200)
            self.assertEqual(ping_before["db_count"], 2)
            self.assertTrue(ping_before["html_stale"])

            st, reb = _req("POST", "/rebuild_html", body="{}")
            self.assertEqual(st, 200)
            self.assertEqual(reb["status"], "ok")
            self.assertEqual(reb["db_count"], 2)
            self.assertFalse(self.app.is_html_interface_stale())

            st, ping_after = _req("GET", "/ping")
            self.assertEqual(st, 200)
            self.assertFalse(ping_after["html_stale"])
        finally:
            srv.shutdown()
            srv.server_close()

    def test_concordance_fast_balanced_modes_and_async_bridge(self):
        import time as _time
        import pymupdf

        base = Path(self._tmp.name)
        doc_shared = base / "shared_concepts.pdf"
        doc_long = base / "long_book.pdf"
        missing_meta_pdf = base / "offline_meta_only.pdf"

        d1 = pymupdf.open()
        p1 = d1.new_page()
        p1.insert_text((72, 72), "Marx discussed historical materialism in detail.")
        p2 = d1.new_page()
        p2.insert_text((72, 72), "Hegel philosophy connects to dialectics here.")
        d1.save(str(doc_shared))
        d1.close()

        d2 = pymupdf.open()
        for idx in range(44):
            pg = d2.new_page()
            if idx == 42:
                pg.insert_text((72, 72), "DeepOnlyToken appears only on page 43.")
            else:
                pg.insert_text((72, 72), f"Filler chapter page {idx + 1}.")
        d2.save(str(doc_long))
        d2.close()

        self.app.save_database(
            {
                str(doc_shared): {
                    "title": "Shared Concepts",
                    "path": str(doc_shared),
                    "folder": "Theory",
                    "type": "pdf",
                    "size_mb": 0.2,
                    "mtime": 1700000000.0,
                    "thumb": "svg:s",
                },
                str(doc_long): {
                    "title": "Long Monograph",
                    "path": str(doc_long),
                    "folder": "Theory",
                    "type": "pdf",
                    "size_mb": 1.2,
                    "mtime": 1700000001.0,
                    "thumb": "svg:l",
                },
                str(missing_meta_pdf): {
                    "title": "Classical Iqbal Studies",
                    "path": str(missing_meta_pdf),
                    "folder": "Urdu",
                    "type": "pdf",
                    "snippet": "Reflections on Iqbal and selfhood",
                    "tag": "Poetry",
                    "note": "Important reference",
                    "size_mb": 0.9,
                    "mtime": 1700000002.0,
                    "thumb": "svg:i",
                },
            }
        )
        self.app.save_database(
            {f"{missing_meta_pdf}::p3": "Scanned Urdu archive discussing Iqbal and Hegel together."},
            self.app.OCR_CACHE_FILE,
        )

        # 1. Fast mode searches metadata + OCR cache instantaneously (even without file on disk)
        fast_cnt, fast_uri = self.app.execute_concordance_search(["Iqbal", "Hegel"], mode="fast")
        self.assertGreaterEqual(fast_cnt, 2)
        self.assertIsNotNone(fast_uri)

        # 2. Balanced mode caps PDFs at max_pages_per_pdf=40 (page 43 skipped)
        bal_cnt, _ = self.app.execute_concordance_search(["DeepOnlyToken"], mode="balanced", max_pages_per_pdf=40)
        self.assertEqual(bal_cnt, 0)

        # 3. Deep mode scans all pages (finds page 43)
        deep_cnt, _ = self.app.execute_concordance_search(["DeepOnlyToken"], mode="deep")
        self.assertEqual(deep_cnt, 1)

        # 4. Async bridge endpoint with scoped paths + progress polling
        srv = self.app.ThreadedBridgeServer(("127.0.0.1", 0), self.app.StudioBridgeHandler)
        port = srv.server_address[1]
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        token = self.app.BRIDGE_TOKEN
        try:
            def _req(method, path, body=None):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
                hdrs = {"X-Studio-Token": token, "Origin": "null", "Content-Type": "application/json"}
                conn.request(method, path, body=body, headers=hdrs)
                resp = conn.getresponse()
                data = json.loads(resp.read().decode("utf-8"))
                conn.close()
                return resp.status, data

            with mock.patch.object(self.app.webbrowser, "open") as mock_open:
                st, start_res = _req(
                    "POST",
                    "/run_concordance",
                    body=json.dumps({
                        "terms": "Marx، Hegel",
                        "mode": "balanced",
                        "paths": [str(doc_shared), str(base / "unauthorized.pdf")],
                        "async": "1",
                    }),
                )
                self.assertEqual(st, 200)
                self.assertIn("job_id", start_res)
                job_id = start_res["job_id"]

                deadline = _time.monotonic() + 8.0
                final_status = None
                while _time.monotonic() < deadline:
                    st_code, st_data = _req("GET", "/concordance_status")
                    self.assertEqual(st_code, 200)
                    if st_data.get("job_id") == job_id and not st_data.get("running"):
                        final_status = st_data
                        break
                    _time.sleep(0.05)

                self.assertIsNotNone(final_status, "Async concordance job did not finish within timeout")
                self.assertEqual(final_status["status"], "done")
                self.assertGreaterEqual(final_status["count"], 2)
                mock_open.assert_called_once()
        finally:
            self.app.cancel_concordance_job()
            srv.shutdown()
            srv.server_close()

    def test_dossier_interactive_graph_and_cooccurrence_filter(self):
        if not self.node_bin:
            self.skipTest("Node.js not installed")

        base = Path(self._tmp.name)
        b1 = base / "both_concepts.txt"
        b2 = base / "marx_only.txt"
        b3 = base / "iqbal_only.txt"
        b1.write_text("Marx wrote on historical change. Later Hegel inspired critical method.", encoding="utf-8")
        b2.write_text("Marx economic manuscripts alone.", encoding="utf-8")
        b3.write_text("Iqbal philosophy of action and poetry.", encoding="utf-8")

        self.app.save_database(
            {
                str(b1): {"title": "Shared Dialogue", "path": str(b1), "folder": "A", "type": "text", "size_mb": 0.01, "mtime": 1700000000.0, "thumb": "svg:1"},
                str(b2): {"title": "Economic Notes", "path": str(b2), "folder": "A", "type": "text", "size_mb": 0.01, "mtime": 1700000001.0, "thumb": "svg:2"},
                str(b3): {"title": "Khudi Discourse", "path": str(b3), "folder": "B", "type": "text", "size_mb": 0.01, "mtime": 1700000002.0, "thumb": "svg:3"},
            }
        )

        cnt, _ = self.app.execute_concordance_search(["Marx", "Hegel", "Iqbal"], mode="balanced")
        self.assertGreaterEqual(cnt, 4)
        dossier_html = self.app.DOSSIER_OUTPUT.read_text(encoding="utf-8")

        scripts = re.findall(r"<script>([\s\S]*?)</script>", dossier_html)
        self.assertEqual(len(scripts), 2)
        for idx, scr in enumerate(scripts):
            js_file = base / f"dossier_script_{idx}.js"
            js_file.write_text(scr, encoding="utf-8")
            chk = subprocess.run([self.node_bin, "--check", str(js_file)], capture_output=True, text=True)
            self.assertEqual(chk.returncode, 0, msg=f"Dossier JS syntax error:\n{chk.stderr}")

        probe = base / "probe_dossier.js"
        probe.write_text(
            r"""
const fs = require("fs");
const vm = require("vm");
const assert = require("assert");

function makeEl(id) {
    return {
        id,
        value: id === "termSelect" ? "all" : "",
        innerHTML: "",
        innerText: "",
        style: {},
        children: [],
        width: 560,
        height: 420,
        classList: {
            _s: new Set(),
            add(c) { this._s.add(c); },
            remove(c) { this._s.delete(c); },
            toggle(c, on) { if (on) this._s.add(c); else this._s.delete(c); },
            contains(c) { return this._s.has(c); }
        },
        appendChild(ch) { this.children.push(ch); },
        addEventListener() {},
        querySelectorAll() { return []; },
        getBoundingClientRect() { return { left: 0, top: 0, width: 560, height: 420 }; },
        getContext() {
            return {
                save() {}, restore() {}, scale() {}, clearRect() {},
                beginPath() {}, moveTo() {}, lineTo() {}, arc() {},
                roundRect() {}, fill() {}, stroke() {}, fillText() {},
                measureText(t) { return { width: String(t || "").length * 7 }; }
            };
        }
    };
}

const els = {
    graphCanvas: makeEl("graphCanvas"),
    graphTooltip: makeEl("graphTooltip"),
    statsSummary: makeEl("statsSummary"),
    dossierKpiBar: makeEl("dossierKpiBar"),
    termSelect: makeEl("termSelect"),
    localFilter: makeEl("localFilter"),
    activeFilterBar: makeEl("activeFilterBar"),
    activeFilterText: makeEl("activeFilterText"),
    clearGraphFilterBtn: makeEl("clearGraphFilterBtn"),
    citationsCountLabel: makeEl("citationsCountLabel"),
    citationsList: makeEl("citationsList"),
    btnResetLayout: makeEl("btnResetLayout"),
    btnSaveGraphPng: makeEl("btnSaveGraphPng"),
    btnPrintDossier: makeEl("btnPrintDossier"),
    btnCopyDossier: makeEl("btnCopyDossier"),
    btnDownloadWord: makeEl("btnDownloadWord")
};

const ctx = {
    window: { devicePixelRatio: 1, addEventListener() {} },
    document: {
        readyState: "complete",
        getElementById(id) { return els[id] || null; },
        querySelectorAll() { return []; },
        createElement(tag) { return makeEl(tag); },
        addEventListener() {}
    },
    navigator: {},
    Map, Set, Array, Object, String, Number, Math, RegExp, JSON, Promise, Error
};
ctx.window.window = ctx.window;
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2], "utf8"), ctx);
vm.runInContext(fs.readFileSync(process.argv[3], "utf8"), ctx);

const api = ctx.window.__DOSSIER_TEST_API__;
assert.ok(api, "__DOSSIER_TEST_API__ must be exposed");
const allVisible = api.getVisibleCitations();
assert.ok(allVisible.length >= 4);

// 1. Node click filters to Iqbal only
api.selectNode("Iqbal");
const iqbalOnly = api.getVisibleCitations();
assert.strictEqual(iqbalOnly.length, 1);
assert.strictEqual(iqbalOnly[0].title, "Khudi Discourse");

// 2. Edge click filters to shared co-occurrence books for Marx <-> Hegel ONLY
api.selectEdge("Marx", "Hegel");
const edgeFiltered = api.getVisibleCitations();
assert.strictEqual(edgeFiltered.length, 2, "Only the shared book citations should appear");
assert.ok(edgeFiltered.every(c => c.title === "Shared Dialogue"));
assert.ok(els.activeFilterBar.classList.contains("open"));

// 3. Clear resets cleanly
api.clearGraphFilter();
assert.strictEqual(api.getVisibleCitations().length, allVisible.length);
""",
            encoding="utf-8",
        )
        res = subprocess.run(
            [self.node_bin, str(probe), str(base / "dossier_script_0.js"), str(base / "dossier_script_1.js")],
            capture_output=True,
            text=True,
        )
        self.assertEqual(res.returncode, 0, msg=f"Dossier VM filter test failed:\n{res.stderr}\n{res.stdout}")


if __name__ == "__main__":
    unittest.main()
