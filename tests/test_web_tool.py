from __future__ import annotations

import base64
import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import zipfile

from lxml import etree
import pytest

ROOT = Path(__file__).resolve().parents[1]
DOCS_HTML = ROOT / "docs" / "index.html"
VERIFY_SCRIPT = ROOT / "skills" / "legal-writing-deai" / "scripts" / "verify_deai.py"
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_URI}}}"


def _load_verify():
    spec = importlib.util.spec_from_file_location("verify_deai_web_test", VERIFY_SCRIPT)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules["verify_deai_web_test"] = mod
    spec.loader.exec_module(mod)
    return mod


def _extract_inline_script(html: str) -> str:
    m = re.search(r"<script>([\s\S]*?)</script>", html)
    assert m, "No inline <script> found in docs/index.html"
    return m.group(1)


def _run_web_js(js_body: str, payload: dict | None = None) -> dict:
    node = shutil.which("node")
    if not node:
        pytest.skip("node not installed")
    script = _extract_inline_script(DOCS_HTML.read_text(encoding="utf-8", newline=""))
    harness = r"""
const vm = require('vm');
const fs = require('fs');
const scriptSrc = fs.readFileSync(process.env.DEAI_SCRIPT_FILE, 'utf8');
const payload = JSON.parse(process.env.DEAI_PAYLOAD || '{}');

function makeEl(id) {
  return {
    id,
    value: '',
    checked: true,
    disabled: false,
    textContent: '',
    innerHTML: '',
    style: {},
    dataset: {},
    classList: { add() {}, remove() {}, toggle() {} },
    addEventListener() {},
    appendChild() {},
    remove() {},
    click() {},
    querySelectorAll() { return []; },
  };
}
const els = new Map();
const document = {
  documentElement: { setAttribute() {}, getAttribute() { return 'light'; } },
  body: { appendChild() {} },
  getElementById(id) { if (!els.has(id)) els.set(id, makeEl(id)); return els.get(id); },
  createElement(tag) { return makeEl(tag); },
  querySelectorAll() { return []; },
};
const store = new Map();
const localStorage = {
  getItem(k) { return store.has(k) ? store.get(k) : null; },
  setItem(k, v) { store.set(k, String(v)); },
  removeItem(k) { store.delete(k); },
};
const ctx = {
  window: null,
  document,
  localStorage,
  TextEncoder,
  TextDecoder,
  Blob,
  Uint8Array,
  Int32Array,
  Float64Array,
  Uint32Array,
  DataView,
  ArrayBuffer,
  URL,
  Buffer,
  DecompressionStream: globalThis.DecompressionStream,
  CompressionStream: globalThis.CompressionStream,
  DOMParser: class MockDOMParser {
    parseFromString(str) {
      if (str.includes('<broken>')) {
        return {
          documentElement: null,
          getElementsByTagName(tag) { return tag === 'parsererror' ? [{}] : []; },
          getElementsByTagNameNS() { return []; },
        };
      }
      if (str.includes('<wrongRoot')) {
        return {
          documentElement: { namespaceURI: 'http://example.com', localName: 'wrongRoot', childNodes: [] },
          getElementsByTagName() { return []; },
          getElementsByTagNameNS() { return []; },
        };
      }
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const texts = [...str.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]);
      const pNodes = texts.map((t) => ({
        namespaceURI: W,
        localName: 'p',
        childNodes: [{ namespaceURI: W, localName: 't', textContent: t, childNodes: [] }],
      }));
      const body = {
        namespaceURI: W,
        localName: 'body',
        childNodes: pNodes,
        getElementsByTagNameNS(ns, local) { return ns === W && local === 'p' ? pNodes : []; },
      };
      return {
        documentElement: { namespaceURI: W, localName: 'document', childNodes: [body] },
        getElementsByTagName() { return []; },
        getElementsByTagNameNS() { return []; },
      };
    }
  },
  setTimeout,
  clearTimeout,
  console,
  __PAYLOAD__: payload,
};
ctx.window = ctx;
vm.createContext(ctx);
vm.runInContext(scriptSrc, ctx);
const result = vm.runInContext(`(async () => { const E = window.__DEAI_ENGINE__; const P = __PAYLOAD__; ${process.env.DEAI_TEST_BODY} })()`, ctx);
Promise.resolve(result).then((out) => {
  process.stdout.write(JSON.stringify(out));
}).catch((err) => {
  console.error(err && err.stack || String(err));
  process.exit(1);
});
"""
    import tempfile

    with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".js", delete=False) as tf:
        tf.write(script)
        script_file = tf.name
    try:
        res = subprocess.run(
            [node, "-e", harness],
            capture_output=True,
            text=True,
            encoding="utf-8",
            env={
                **dict(subprocess.os.environ),
                "DEAI_SCRIPT_FILE": script_file,
                "DEAI_PAYLOAD": json.dumps(payload or {}, ensure_ascii=False),
                "DEAI_TEST_BODY": js_body,
            },
            check=True,
        )
    finally:
        Path(script_file).unlink(missing_ok=True)
    return json.loads(res.stdout)


def test_web_script_has_zero_regex_lookbehinds_for_safari_compat():
    """Safari / iOS 15-16.3 fails to parse the entire <script> if any lookbehind appears."""
    script = _extract_inline_script(DOCS_HTML.read_text(encoding="utf-8", newline=""))
    assert "(?<!" not in script, "Found negative lookbehind (?<! in standalone HTML script"
    assert "(?<=" not in script, "Found positive lookbehind (?<= in standalone HTML script"


def test_web_redactor_formatted_fullwidth_custom_note_and_collision_safety():
    out = _run_web_js(
        r"""
        const orig = '已有[联系电话1]，实际手机138-0000-0001，全角１３８０００００００２，身份证１１０１０１１９９００１０１１２３Ｘ，老证110101850101123，银行卡6222 0210 0111 2222 333，邮箱ｔｅｓｔ＠ｅｘａｍｐｌｅ．ｃｏｍ，主体星澜测科公司。';
        const note = '保留星澜测科公司与138-0000-0001相关要件';
        const r = E.redactWithSession(orig, note, '星澜测科公司');
        // Model returns full-width bracket on one placeholder and drops none
        const modelOut = r.redactedBody.replace('[联系电话2]', '［联系电话2］');
        const restored = E.restoreTextWithReport(modelOut, r.snapshot);
        // Simulate missing placeholder + hallucinated placeholder warning
        const badRestore = E.restoreTextWithReport('改稿丢了所有映射且多了[联系电话99]', r.snapshot);
        return {
          redactedBody: r.redactedBody,
          redactedNote: r.redactedNote,
          entries: r.snapshot.entries,
          restoredText: restored.text,
          restoredMissing: restored.missing,
          restoredUnresolved: restored.unresolved,
          badMissingCount: badRestore.missing.length,
          badUnresolved: badRestore.unresolved,
        };
        """
    )
    assert "138-0000-0001" not in out["redactedBody"]
    assert "１３８０００００００２" not in out["redactedBody"]
    assert "１１０１０１１９９００１０１１２３Ｘ" not in out["redactedBody"]
    assert "110101850101123" not in out["redactedBody"]
    assert "6222 0210 0111 2222 333" not in out["redactedBody"]
    assert "ｔｅｓｔ＠ｅｘａｍｐｌｅ．ｃｏｍ" not in out["redactedBody"]
    assert "星澜测科公司" not in out["redactedBody"]
    assert "星澜测科公司" not in out["redactedNote"]
    assert "138-0000-0001" not in out["redactedNote"]
    # Existing [联系电话1] must stay reserved, never allocated to a real phone
    allocated = {e["placeholder"] for e in out["entries"]}
    assert "[联系电话1]" not in allocated
    assert "[联系电话2]" in allocated
    # Roundtrip restores original text cleanly (including full-width bracket variant)
    assert out["restoredText"] == (
        "已有[联系电话1]，实际手机138-0000-0001，全角１３８０００００００２，"
        "身份证１１０１０１１９９００１０１１２３Ｘ，老证110101850101123，"
        "银行卡6222 0210 0111 2222 333，邮箱ｔｅｓｔ＠ｅｘａｍｐｌｅ．ｃｏｍ，主体星澜测科公司。"
    )
    assert out["restoredMissing"] == []
    assert out["restoredUnresolved"] == []
    assert out["badMissingCount"] == len(out["entries"])
    assert "[联系电话99]" in out["badUnresolved"]


def test_web_diff_surrogate_pairs_prefix_trim_protected_modal_and_alignment():
    out = _run_web_js(
        r"""
        const a = '原告𠮷野与被告𠮶某签约\u2028不得违约。';
        const b = '原告𠮷田与被告𠮶某签约\u2028不得逾期。';
        const ops = E.diffStrings(a, b, true);
        const rebuiltA = ops.filter((o) => o.op !== 'ins').map((o) => o.text).join('');
        const rebuiltB = ops.filter((o) => o.op !== 'del').map((o) => o.text).join('');
        // Check no lone surrogates in any op
        let hasLone = false;
        for (const o of ops) {
          for (let i = 0; i < o.text.length; i++) {
            const c = o.text.charCodeAt(i);
            if (c >= 0xD800 && c <= 0xDBFF) {
              const nx = i + 1 < o.text.length ? o.text.charCodeAt(i + 1) : 0;
              if (nx < 0xDC00 || nx > 0xDFFF) hasLone = true;
              else i++;
            } else if (c >= 0xDC00 && c <= 0xDFFF) hasLone = true;
          }
        }
        // Long paragraph with tiny middle change trims prefix/suffix before 360000 budget
        const pre = '甲'.repeat(800), suf = '乙'.repeat(800);
        const longOps = E.diffStrings(pre + '旧词' + suf, pre + '新词' + suf, true);
        // Unrelated paragraphs must NOT be paired (must emit del + ins)
        const aligned = E.alignParagraphs(['甲乙丙丁戊己庚辛'], ['一二三四五六七八']);
        // Protected modal word "不得" must remain eq when flanked by edits
        const modalOps = E.diffStrings('严重违约不得延迟付款', '违约不得逾期付款', true);
        return {
          rebuiltA,
          rebuiltB,
          hasLone,
          cpLen: E.compactLen('𠮷𠮶'),
          longFirstOp: longOps[0],
          longLastOp: longOps[longOps.length - 1],
          alignedTypes: aligned.map((r) => r.type).sort(),
          modalEqs: modalOps.filter((o) => o.op === 'eq').map((o) => o.text),
        };
        """
    )
    assert out["rebuiltA"] == "原告𠮷野与被告𠮶某签约\u2028不得违约。"
    assert out["rebuiltB"] == "原告𠮷田与被告𠮶某签约\u2028不得逾期。"
    assert out["hasLone"] is False
    assert out["cpLen"] == 2
    assert out["longFirstOp"]["op"] == "eq" and len(out["longFirstOp"]["text"]) >= 800
    assert out["longLastOp"]["op"] == "eq" and len(out["longLastOp"]["text"]) >= 800
    assert out["alignedTypes"] == ["del", "ins"]
    assert any("不得" in t for t in out["modalEqs"])


def test_web_docx_export_wml_order_dos_date_and_xml_control_char_guard(tmp_path: Path):
    out = _run_web_js(
        r"""
        let ctrlBlocked = false;
        try { E.buildLegalDocxBlob('原稿', '含非法控制字符\u0007文本', 'clean'); }
        catch (e) { ctrlBlocked = true; }
        let surrBlocked = false;
        try { E.buildLegalDocxBlob('原稿', '孤立代理' + String.fromCharCode(0xD800), 'clean'); }
        catch (e) { surrBlocked = true; }
        const blob = E.buildLegalDocxBlob(
          '民事代理词\n\n一、违约事实\n\n在当前背景下，被告严重违约。\n\n此致',
          '民事代理词\n\n一、违约事实\n\n被告构成违约。\n\n此致',
          'redline'
        );
        const ab = await blob.arrayBuffer();
        const b64 = Buffer.from(ab).toString('base64');
        return { ctrlBlocked, surrBlocked, b64 };
        """
    )
    assert out["ctrlBlocked"] is True
    assert out["surrBlocked"] is True

    docx_path = tmp_path / "web_redline.docx"
    docx_path.write_bytes(base64.b64decode(out["b64"]))
    with zipfile.ZipFile(docx_path, "r") as zf:
        for info in zf.infolist():
            # Valid DOS date 1980-01-01 (never 1980-00-00)
            assert info.date_time[:3] == (1980, 1, 1)
        doc_root = etree.fromstring(zf.read("word/document.xml"))

    # Verify Transitional WML order inside every <w:pPr>: spacing before ind/jc/rPr
    order_rank = {f"{W}spacing": 1, f"{W}ind": 2, f"{W}jc": 3, f"{W}rPr": 4}
    for ppr in doc_root.findall(f".//{W}pPr"):
        ranks = [order_rank[c.tag] for c in ppr if c.tag in order_rank]
        assert ranks == sorted(ranks), f"Out-of-order w:pPr children: {[c.tag for c in ppr]}"

    # Verify required w:pgMar attributes
    pg_mar = doc_root.find(f".//{W}sectPr/{W}pgMar")
    assert pg_mar is not None
    for attr in ("top", "right", "bottom", "left", "header", "footer", "gutter"):
        assert pg_mar.get(f"{W}{attr}") is not None


def test_web_and_python_audit_engine_parity():
    vmod = _load_verify()
    orig = (
        "案号：（2026）测0105民初0001号；法释〔2020〕19号。\n"
        "于２０２６-０１-１０签署《软件开发合同》，[公司主体１]支付人民币壹佰元整（１００元），"
        "利率５％，期限十五日，哈希e3b0c44298fc1c149afbf4c8996fb924值。\n"
        "原告提交的证据足以认定被告应当承担连带责任。"
    )
    rev = (
        "案号：（2026）测0105民初0001号；法释〔2020〕19号。\n"
        "于2026-01-10签署《软件开发合同》，[公司主体1]支付小写100元，"
        "利率5%，期限15日，哈希e3b0c44298fc1c149afbf4c8996fb924值。\n"
        "……略。原告提交的证据足以认定被告可以承担按份责任。"
    )
    py_rep = vmod.verify_texts(orig, rev)
    py_pre = vmod.audit_draft(orig)

    js_out = _run_web_js(
        r"""
        return {
          pre: E.runPreAudit(P.orig),
          cmp: E.runCompareAudit(P.orig, P.rev),
        };
        """,
        {"orig": orig, "rev": rev},
    )

    assert py_rep["status"] == js_out["cmp"]["status"] == "FAIL"
    py_fail_cats = {i["category"] for i in py_rep["issues"] if i["severity"] == "FAIL"}
    js_fail_cats = {i["cat"] for i in js_out["cmp"]["issues"] if i["sev"] == "FAIL"}
    assert py_fail_cats == {"monetary_amounts", "lazy_omission"}
    assert any("人民币壹佰元整" in i["items"] for i in py_rep["issues"] if i["severity"] == "FAIL")
    assert js_fail_cats == {"大写金额", "偷懒省略"}

    # Pre-audit parity: judicial doc numbers & proof/liability terms present in both
    assert "法释〔2020〕19号" in py_pre["locked_elements"]["judicial_doc_numbers"]
    assert "法释〔2020〕19号" in js_out["pre"]["locked"]["司解文号"]
    assert "足以认定" in py_pre["locked_elements"]["proof_and_liability_terms"]
    assert any("足以认定" in x for x in js_out["pre"]["locked"]["证明程度与责任形态"])


def test_web_docx_import_bounded_deflate_and_xml_validation(tmp_path: Path):
    # 1. Valid deflated .docx
    good_docx = tmp_path / "good.docx"
    with zipfile.ZipFile(good_docx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body><w:p><w:r><w:t>合规导入测试</w:t></w:r></w:p></w:body></w:document>",
        )
    # 2. Compressed bomb (small compressed size, larger inflated size than tiny test limit)
    bomb_docx = tmp_path / "bomb.docx"
    with zipfile.ZipFile(bomb_docx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            f"<w:body><w:p><w:r><w:t>{'A' * 50000}</w:t></w:r></w:p></w:body></w:document>",
        )
    # 3. Malformed XML & wrong root element
    bad_xml_docx = tmp_path / "bad_xml.docx"
    with zipfile.ZipFile(bad_xml_docx, "w") as zf:
        zf.writestr("word/document.xml", "<broken>")
    wrong_root_docx = tmp_path / "wrong_root.docx"
    with zipfile.ZipFile(wrong_root_docx, "w") as zf:
        zf.writestr("word/document.xml", "<wrongRoot/>")

    out = _run_web_js(
        r"""
        const toBuf = (b64) => {
          const u = Buffer.from(b64, 'base64');
          return u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength);
        };
        const goodText = await E.readDocxTextFromBuffer(toBuf(P.good));
        let bombErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.bomb), { maxXmlBytes: 1024 }); }
        catch (e) { bombErr = e.message; }
        let badXmlErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.badXml)); }
        catch (e) { badXmlErr = e.message; }
        let wrongRootErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.wrongRoot)); }
        catch (e) { wrongRootErr = e.message; }
        return { goodText, bombErr, badXmlErr, wrongRootErr };
        """,
        {
            "good": base64.b64encode(good_docx.read_bytes()).decode("ascii"),
            "bomb": base64.b64encode(bomb_docx.read_bytes()).decode("ascii"),
            "badXml": base64.b64encode(bad_xml_docx.read_bytes()).decode("ascii"),
            "wrongRoot": base64.b64encode(wrong_root_docx.read_bytes()).decode("ascii"),
        },
    )
    assert out["goodText"] == "合规导入测试"
    assert "上限" in out["bombErr"]
    assert "解析失败" in out["badXmlErr"]
    assert "w:document" in out["wrongRootErr"]
