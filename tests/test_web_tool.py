from __future__ import annotations

import base64
import importlib.util
import json
from pathlib import Path
import re
import shutil
import struct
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
    script = _extract_inline_script(DOCS_HTML.read_bytes().decode("utf-8"))
    harness = r"""
const vm = require('vm');
const fs = require('fs');
const scriptSrc = fs.readFileSync(process.env.DEAI_SCRIPT_FILE, 'utf8');
const payload = JSON.parse(process.env.DEAI_PAYLOAD || '{}');

function makeEl(id) {
  const _listeners = {};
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
    addEventListener(ev, fn) { (_listeners[ev] ||= []).push(fn); },
    async trigger(ev) { for (const fn of (_listeners[ev] || [])) await fn(); },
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
  AbortController: globalThis.AbortController,
  crypto: globalThis.crypto,
  navigator: { clipboard: { _text: '', async writeText(t) { this._text = String(t); } } },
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
    script = _extract_inline_script(DOCS_HTML.read_bytes().decode("utf-8"))
    assert "(?<!" not in script, "Found negative lookbehind (?<! in standalone HTML script"
    assert "(?<=" not in script, "Found positive lookbehind (?<= in standalone HTML script"


def test_web_redactor_formatted_fullwidth_custom_note_and_collision_safety():
    p1 = "138" + "0000" + "0001"
    pA = "138" + "1111" + "1111"
    pB = "139" + "2222" + "2222"
    out = _run_web_js(
        r"""
        // N-P0-1: brackets containing real PII must NOT bypass redaction; partial custom term must not truncate phone
        const orig = '已有[联系电话1]，括号绕过[手机号：' + P.p1 + ']，双空格138  0000  0002，非常规1 3800 000003，NBSP138\u00A00000\u00A00004，中文邮测试@example.invalid，IDN用户@测试.中国，全角１３８０００００００５，身份证１１０１０１１９９００１０１１２３Ｘ，老证110101850101123，银行卡6222 0210 0111 2222 333，主体星澜测科公司。';
        const note = '［邮箱：note@example.invalid］保留星澜测科公司与' + P.p1 + '以及备注独有方海棠律所';
        const r = E.redactWithSession(orig, note, '星澜测科公司,海棠律所,13800');

        // Model returns full-width bracket on first phone placeholder, leaves note-only placeholder absent
        const firstPhonePh = r.snapshot.entries.find((e) => e.real === P.p1).placeholder;
        const fwFirst = '［' + firstPhonePh.slice(1, -1) + '］';
        const modelOut = r.redactedBody.replace(firstPhonePh, fwFirst);
        const restored = E.restoreTextWithReport(modelOut, r.snapshot);

        // N-P0-3: sequential copy A then B gets distinct session IDs; restoring A against B aborts cleanly
        const runA = E.redactWithSession('原告电话' + P.pA + '，重提' + P.pA + '。', '', '');
        const runB = E.redactWithSession('原告电话' + P.pB + '。', '', '');
        const crossTry = E.restoreTextWithReport(runA.redactedBody, runB.snapshot, { abortOnCrossSession: true });

        // Count mismatch (2 -> 1 and 2 -> 3) & full-width digit corruption
        const phA = runA.snapshot.entries[0].placeholder;
        const countDrop = E.restoreTextWithReport(`原告电话${phA}。`, runA.snapshot);
        const countDup = E.restoreTextWithReport(`${phA} ${phA} ${phA}`, runA.snapshot);
        const fwDigit = '［' + phA.slice(1, -1).replace(/1$/, '１') + '］';
        const fwCorrupt = E.restoreTextWithReport(`原告电话${fwDigit}。`, runA.snapshot);

        return {
          orig,
          redactedBody: r.redactedBody,
          redactedNote: r.redactedNote,
          entries: r.snapshot.entries,
          restoredText: restored.text,
          restoredMissing: restored.missing,
          restoredUnresolved: restored.unresolved,
          restoredCountMismatches: restored.countMismatches,
          sidA: runA.snapshot.sessionId,
          sidB: runB.snapshot.sessionId,
          crossAborted: crossTry.aborted,
          crossTextHasB: crossTry.text.includes(P.pB),
          crossUnresolved: crossTry.unresolved,
          countDropMismatches: countDrop.countMismatches,
          countDupMismatches: countDup.countMismatches,
          fwCorruptMissing: fwCorrupt.missing,
          fwCorruptUnresolved: fwCorrupt.unresolved,
        };
        """,
        {"p1": p1, "pA": pA, "pB": pB},
    )
    # N-P0-1 & N-P0-2: zero raw PII leaks in body OR note
    for leaked in (
        p1,
        "138  0000  0002",
        "1 3800 000003",
        "138\u00A00000\u00A00004",
        "测试@example.invalid",
        "用户@测试.中国",
        "１３８０００００００５",
        "１１０１０１１９９００１０１１２３Ｘ",
        "110101850101123",
        "6222 0210 0111 2222 333",
        "星澜测科公司",
    ):
        assert leaked not in out["redactedBody"], f"Leaked {leaked!r} in body: {out['redactedBody']}"
    assert "000001" not in out["redactedBody"], "Short custom term 13800 truncated full phone!"
    assert "note@example.invalid" not in out["redactedNote"]
    assert "星澜测科公司" not in out["redactedNote"]
    assert p1 not in out["redactedNote"]
    # Existing [联系电话1] stays reserved & intact
    assert "[联系电话1]" in out["redactedBody"]
    assert out["restoredText"] == out["orig"]
    # Note-only entity 海棠律所 must NOT trigger missing warning
    assert out["restoredMissing"] == []
    assert out["restoredUnresolved"] == []
    assert out["restoredCountMismatches"] == []

    # N-P0-3 checks
    assert out["sidA"] != out["sidB"]
    assert out["crossAborted"] is True
    assert out["crossTextHasB"] is False
    assert len(out["crossUnresolved"]) == 1
    assert out["countDropMismatches"][0]["expected"] == 2 and out["countDropMismatches"][0]["actual"] == 1
    assert out["countDupMismatches"][0]["expected"] == 2 and out["countDupMismatches"][0]["actual"] == 3
    assert len(out["fwCorruptMissing"]) == 1
    assert len(out["fwCorruptUnresolved"]) == 1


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
        // Protected modal word "不得" & legal word "自认" must remain eq when flanked by edits
        const modalOps = E.diffStrings('严重违约不得延迟付款', '违约不得逾期付款', true);
        const zirenOps = E.diffStrings('原告自认属实', '对方自认无效', true);
        // N-P1-3: 400 -> 401 paragraphs with 1 insert at start & 1 edit at end preserves 399 exact pairs
        const base400 = Array.from({ length: 400 }, (_, i) => `第${i + 1}条独立案情事实陈述内容。`);
        const rev401 = ['新增首段导语。', ...base400.slice(0, 399), base400[399] + '补'];
        const bigAligned = E.alignParagraphs(base400, rev401);
        const exactPairs = bigAligned.filter((r) => r.type === 'pair' && r.a === r.b).length;
        return {
          rebuiltA,
          rebuiltB,
          hasLone,
          cpLen: E.compactLen('𠮷𠮶'),
          longFirstOp: longOps[0],
          longLastOp: longOps[longOps.length - 1],
          alignedTypes: aligned.map((r) => r.type).sort(),
          modalEqs: modalOps.filter((o) => o.op === 'eq').map((o) => o.text),
          zirenEqs: zirenOps.filter((o) => o.op === 'eq').map((o) => o.text),
          bigFirst: bigAligned[0],
          bigLast: bigAligned[bigAligned.length - 1],
          exactPairs,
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
    assert any("自认" in t for t in out["zirenEqs"])
    assert out["exactPairs"] == 399
    assert out["bigFirst"]["type"] == "ins" and out["bigFirst"]["b"] == "新增首段导语。"
    assert out["bigLast"]["type"] == "pair" and out["bigLast"]["b"].endswith("补")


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


def test_r10_web_docx_trailing_paragraph_operations_no_sentinel_mark(tmp_path: Path):
    out = _run_web_js(
        r"""
        async function b64Of(orig, rev) {
          const blob = E.buildLegalDocxBlob(orig, rev, 'redline');
          return Buffer.from(await blob.arrayBuffer()).toString('base64');
        }
        return {
          replaceLast: await b64Of('首段\n\n甲甲甲', '首段\n\n乙乙乙'),
          addLast: await b64Of('首段', '首段\n\n末段'),
          delLast: await b64Of('首段\n\n末段', '首段'),
        };
        """
    )
    for key in ("replaceLast", "addLast", "delLast"):
        p = tmp_path / f"{key}.docx"
        p.write_bytes(base64.b64decode(out[key]))
        with zipfile.ZipFile(p, "r") as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        paras = root.findall(f".//{W}body/{W}p")
        # Final <w:p> in <w:body> must NEVER carry a paragraph-mark <w:del/> or <w:ins/> (eliminates trailing blank para)
        last_ppr_rpr = paras[-1].find(f"{W}pPr/{W}rPr")
        if last_ppr_rpr is not None:
            assert last_ppr_rpr.find(f"{W}del") is None
            assert last_ppr_rpr.find(f"{W}ins") is None
        if key == "replaceLast":
            assert len(paras) == 2
        elif key == "addLast":
            assert len(paras) == 2
            assert paras[0].find(f"{W}pPr/{W}rPr/{W}ins") is not None
        elif key == "delLast":
            assert len(paras) == 2
            assert paras[0].find(f"{W}pPr/{W}rPr/{W}del") is not None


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

    # N-P1-1 & N-P1-2: Shared extended Unicode & uppercase RMB parity fixture matrix
    fixtures = [
        ("arabic_indic_money", "支付٣元。", "支付完成。"),
        ("arabic_indic_case", "见（٢٠٢٥）粤01民初1号。", "见前文。"),
        ("arabic_indic_dur", "期限٣天。", "期限已过。"),
        ("single_cp_book", "见《𠮷》规定。", "见相关规定。"),
        ("three_emoji_quote", "原话：“😀😀😀”。", "原话略。"),
        ("twenty_cp_brace", "主体{{" + "𠮷" * 20 + "}}违约。", "主体违约。"),
        ("nel_recent_ai", "第一句\u0085近年来，行业变化。", "第一句\u0085近年来，行业变化。"),
        ("ls_recent_ai", "第一句\u2028近年来，行业变化。", "第一句\u2028近年来，行业变化。"),
        ("bom_200_threshold", "\uFEFF" + "甲" * 199, "甲" * 100),
        ("single_yuan_upper", "违约金壹元。", "违约金贰元。"),
        ("jiao_fen_upper", "货款人民币壹佰元伍角。", "货款人民币壹佰元陆角。"),
    ]
    js_matrix = _run_web_js(
        r"""
        return P.fixtures.map(([name, o, r]) => {
          const res = E.runCompareAudit(o, r);
          return { name, status: res.status, failN: res.failN, warnN: res.warnN };
        });
        """,
        {"fixtures": fixtures},
    )
    for (name, o, r), js_r in zip(fixtures, js_matrix):
        py_r = vmod.verify_texts(o, r)
        assert (py_r["status"], py_r["summary"]["fail_count"], py_r["summary"]["warn_count"]) == (
            js_r["status"],
            js_r["failN"],
            js_r["warnN"],
        ), f"Python/JS parity drift on {name}: py={py_r['status']}/{py_r['summary']['fail_count']}/{py_r['summary']['warn_count']} vs js={js_r}"
    # Verify specific expectations on N-P1-2
    assert js_matrix[-2]["status"] == "FAIL"
    assert js_matrix[-1]["status"] == "FAIL"


def _build_synthetic_zip64_eocd_docx(xml_bytes: bytes, *, fake_cd_count: int | None = None) -> bytes:
    """Build a minimal stored .docx that uses a true ZIP64 EOCD + ZIP64 EOCD Locator."""
    import zlib

    fname = b"word/document.xml"
    crc = zlib.crc32(xml_bytes) & 0xFFFFFFFF
    size = len(xml_bytes)
    local_hdr = (
        struct.pack("<IHHHHHIIIHH", 0x04034B50, 45, 0, 0, 0, 0, crc, size, size, len(fname), 0)
        + fname
        + xml_bytes
    )
    cd_off = len(local_hdr)
    cd_rec = (
        struct.pack(
            "<IHHHHHHIIIHHHHHII",
            0x02014B50, 45, 45, 0, 0, 0, 0, crc, size, size, len(fname), 0, 0, 0, 0, 0, 0,
        )
        + fname
    )
    cd_size = len(cd_rec)
    z64_eocd_off = cd_off + cd_size
    entry_count = 1 if fake_cd_count is None else fake_cd_count
    # 56-byte ZIP64 EOCD record (signature + 44-byte payload size + fixed fields)
    z64_eocd = struct.pack(
        "<IQHHIIQQQQ",
        0x06064B50,
        44,
        45,
        45,
        0,
        0,
        entry_count,
        entry_count,
        cd_size,
        cd_off,
    )
    # 20-byte ZIP64 EOCD Locator
    z64_loc = struct.pack("<IIQI", 0x07064B50, 0, z64_eocd_off, 1)
    # Classic 22-byte EOCD with 0xFFFF / 0xFFFFFFFF sentinels triggering ZIP64 EOCD parsing
    eocd = struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, 0xFFFF, 0xFFFF, 0xFFFFFFFF, 0xFFFFFFFF, 0)
    return local_hdr + cd_rec + z64_eocd + z64_loc + eocd


def test_web_docx_import_bounded_deflate_zip64_dup_and_xml_validation(tmp_path: Path):
    # 1. Valid deflated .docx
    good_docx = tmp_path / "good.docx"
    with zipfile.ZipFile(good_docx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body><w:p><w:r><w:t>合规导入测试</w:t></w:r></w:p></w:body></w:document>",
        )
    # 2. Valid ZIP64 entry extra-field .docx + true ZIP64 EOCD .docx + oversized ZIP64 EOCD (NEW-P1-4)
    zip64_docx = tmp_path / "zip64.docx"
    with zipfile.ZipFile(zip64_docx, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True) as zf:
        with zf.open("word/document.xml", "w", force_zip64=True) as fh:
            fh.write(
                (
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    "<w:body><w:p><w:r><w:t>ZIP64合规测试</w:t></w:r></w:p></w:body></w:document>"
                ).encode("utf-8")
            )
    z64_eocd_bytes = _build_synthetic_zip64_eocd_docx(
        (
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body><w:p><w:r><w:t>真ZIP64-EOCD测试</w:t></w:r></w:p></w:body></w:document>"
        ).encode("utf-8")
    )
    z64_oversize_bytes = _build_synthetic_zip64_eocd_docx(
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
        fake_cd_count=5000,
    )
    # 3. Duplicate & OPC ASCII-case-colliding word/document.xml ZIP (NEW-P1-3)
    dup_docx = tmp_path / "dup.docx"
    with zipfile.ZipFile(dup_docx, "w") as zf:
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>FIRST</w:t></w:r></w:p></w:body></w:document>',
        )
        zf.writestr(
            "WORD/DOCUMENT.XML",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>LAST</w:t></w:r></w:p></w:body></w:document>',
        )
    # 4. Compressed bomb (small compressed size, larger inflated size than tiny test limit)
    bomb_docx = tmp_path / "bomb.docx"
    with zipfile.ZipFile(bomb_docx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            f"<w:body><w:p><w:r><w:t>{'A' * 50000}</w:t></w:r></w:p></w:body></w:document>",
        )
    # 5. Malformed XML & wrong root element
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
        const zip64Text = await E.readDocxTextFromBuffer(toBuf(P.zip64));
        const z64EocdText = await E.readDocxTextFromBuffer(toBuf(P.z64Eocd));
        let z64OverErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.z64Over)); }
        catch (e) { z64OverErr = e.message; }
        let dupErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.dup)); }
        catch (e) { dupErr = e.message; }
        let bombErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.bomb), { maxXmlBytes: 1024 }); }
        catch (e) { bombErr = e.message; }
        let badXmlErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.badXml)); }
        catch (e) { badXmlErr = e.message; }
        let wrongRootErr = '';
        try { await E.readDocxTextFromBuffer(toBuf(P.wrongRoot)); }
        catch (e) { wrongRootErr = e.message; }
        return { goodText, zip64Text, z64EocdText, z64OverErr, dupErr, bombErr, badXmlErr, wrongRootErr };
        """,
        {
            "good": base64.b64encode(good_docx.read_bytes()).decode("ascii"),
            "zip64": base64.b64encode(zip64_docx.read_bytes()).decode("ascii"),
            "z64Eocd": base64.b64encode(z64_eocd_bytes).decode("ascii"),
            "z64Over": base64.b64encode(z64_oversize_bytes).decode("ascii"),
            "dup": base64.b64encode(dup_docx.read_bytes()).decode("ascii"),
            "bomb": base64.b64encode(bomb_docx.read_bytes()).decode("ascii"),
            "badXml": base64.b64encode(bad_xml_docx.read_bytes()).decode("ascii"),
            "wrongRoot": base64.b64encode(wrong_root_docx.read_bytes()).decode("ascii"),
        },
    )
    assert out["goodText"] == "合规导入测试"
    assert out["zip64Text"] == "ZIP64合规测试"
    assert out["z64EocdText"] == "真ZIP64-EOCD测试"
    assert "条目数" in out["z64OverErr"] and "上限" in out["z64OverErr"]
    assert "重名" in out["dupErr"]
    assert "上限" in out["bombErr"]
    assert "解析失败" in out["badXmlErr"]
    assert "w:document" in out["wrongRootErr"]


def test_web_ui_copy_disables_stale_snapshot_and_streaming_raf_coalescing():
    """Verify N-P0-3 (turning off auto-redact clears stale snapshot), W-F1~F8, A2, A5, S-F3, S-F7 & N-P2-1."""
    phone = "138" + "0000" + "0001"
    phone2 = "139" + "0000" + "0002"
    card_fw = "６２２２０２" + "１２３４５６７８９０"
    out = _run_web_js(
        r"""
        // 1. N-P0-3: Copy draft A with redact ON, then copy draft B with redact OFF -> stale snapshot cleared
        document.getElementById('origInput').value = '联系 ' + P.phone;
        document.getElementById('chkAutoRedact').checked = true;
        await document.getElementById('btnCopyPrompt').trigger('click');
        const badgeAfterOn = document.getElementById('redactCountBadge').textContent;
        const sidMatch = badgeAfterOn.match(/\((S[A-Z0-9]+)\)/);
        const firstSid = sidMatch ? sidMatch[1] : '';

        document.getElementById('chkAutoRedact').checked = false;
        await document.getElementById('btnCopyPrompt').trigger('click');
        const badgeAfterOff = document.getElementById('redactCountBadge').textContent;

        document.getElementById('revInput').value = `回复 [联系电话-${firstSid}-1]`;
        await document.getElementById('btnRestoreOut').trigger('click');
        const revAfterClearedRestore = document.getElementById('revInput').value;

        // 2. N-P2-1: Rapid multi-chunk SSE stream coalesces intermediate paints via requestAnimationFrame
        localStorage.setItem('deai_byok_cfg', JSON.stringify({
          baseUrl: 'http://127.0.0.1:11434/v1',
          model: 'test-model',
          apiKey: '',
        }));
        document.getElementById('origInput').value = '请致电 ' + P.phone + ' 核实情况。';
        document.getElementById('chkAutoRedact').checked = true;

        const revEl = document.getElementById('revInput');
        let revValue = '';
        let writeCount = 0;
        Object.defineProperty(revEl, 'value', {
          get() { return revValue; },
          set(v) { revValue = String(v); writeCount++; },
          configurable: true,
        });

        let rafScheduled = 0;
        let rafQueue = [];
        let nextRafId = 1;
        window.requestAnimationFrame = (cb) => {
          rafScheduled++;
          const id = nextRafId++;
          rafQueue.push({ id, cb });
          return id;
        };
        window.cancelAnimationFrame = (id) => {
          rafQueue = rafQueue.filter((item) => item.id !== id);
        };

        const enc = new TextEncoder();
        window.fetch = async (_url, opts) => {
          const reqBody = JSON.parse(opts.body);
          const userMsg = reqBody.messages[1].content;
          const m = userMsg.match(/\[联系电话-(S[A-Z0-9]+)-1\]/);
          const liveSid = m ? m[1] : 'MISSING';
          const chunks = [
            'data: {"choices":[{"delta":{"content":"请致电 "}}]}\n\n',
            'data: {"choices":[{"delta":{"content":"[联系"}}]}\n\n',
            `data: {"choices":[{"delta":{"content":"电话-${liveSid}"}}]}\n\n`,
            'data: {"choices":[{"delta":{"content":"-1]"}}]}\n\n',
            'data: {"choices":[{"delta":{"content":" 核实"}}]}\n\n',
            'data: {"choices":[{"delta":{"content":"情况。"}}]}\n\n',
            'data: [DONE]\n\n',
          ];
          let idx = 0;
          return {
            ok: true,
            body: {
              getReader() {
                return {
                  async read() {
                    if (idx >= chunks.length) return { done: true };
                    return { done: false, value: enc.encode(chunks[idx++]) };
                  },
                };
              },
            },
          };
        };

        await document.getElementById('btnRunAi').trigger('click');

        // 3. W-F1, W-F2, W-F3, W-F4: marker-shaped raw number, long custom prefix overlap, mixed-session refusal, ZWSP & NFD email
        const wf1 = E.redactWithSession(
          '号码[联系电话' + P.phone + ']保留[联系电话1]与[当事人甲]',
          '备注［银行账号' + P.cardFw + '］',
          ''
        );
        const wf2 = E.redactWithSession('特别联系号码前缀' + P.phone, '', '特别联系号码前缀13800');
        const wf2Restored = E.restoreTextWithReport(wf2.redactedBody, wf2.snapshot).text;

        const runB = E.redactWithSession('新稿电话' + P.phone2, '', '');
        const bPh = runB.snapshot.entries[0].placeholder;
        // Mixed draft containing BOTH a current-session token and a foreign-session token must ABORT without mutating!
        const mixedIn = `原有标记${bPh}，另有他稿[联系电话-SFOREIGN-1]`;
        const mixedRes = E.restoreTextWithReport(mixedIn, runB.snapshot, { abortOnCrossSession: true });

        const wf4 = E.redactWithSession('电话138\u200B0000\u200B0001；e\u0301@e\u0301.invalid', '', '');
        const wf4Restored = E.restoreTextWithReport(wf4.redactedBody, wf4.snapshot).text;

        // 4. W-F5 (8-cp quote alias), W-F6 (400 identical repeated clauses), W-F8 (single-char '应')
        const wf5 = E.runCompareAudit('案情简称\n😀😀😀“甲乙丙丁戊己”', '案情简称\n😀😀😀原文如下');
        const rep400 = Array.from({ length: 400 }, () => '双方应当按照合同约定履行义务。');
        const rev401 = ['本院另行开庭。', ...rep400.slice(0, 399), rep400[399] + '改'];
        const wf6Aligned = E.alignParagraphs(rep400, rev401);
        const wf6ExactPairs = wf6Aligned.filter((r) => r.type === 'pair' && r.a === r.b).length;
        const wf8Ops = E.diffStrings('甲应离席', '乙应开庭', true);

        // 5. A2 (replace_whole preserves original bold rPr on del run & emits pPrChange) & A5 (U+2028 -> <w:br/>)
        const a2Blob = E.buildLegalDocxBlob('首段\n一、甲甲甲', '首段\n乙乙乙', 'redline');
        const a5Blob = E.buildLegalDocxBlob('甲\u2028乙，请求受理。', '甲\u2028乙，请求驳回。', 'redline');
        const a2B64 = Buffer.from(await a2Blob.arrayBuffer()).toString('base64');
        const a5B64 = Buffer.from(await a5Blob.arrayBuffer()).toString('base64');
        return {
          firstSid,
          badgeAfterOn,
          badgeAfterOff,
          revAfterClearedRestore,
          rafScheduled,
          writeCount,
          finalRev: revValue,
          wf1Body: wf1.redactedBody,
          wf1Note: wf1.redactedNote,
          wf2Body: wf2.redactedBody,
          wf2Restored,
          sidB: runB.snapshot.sessionId,
          mixedAborted: mixedRes.aborted,
          mixedText: mixedRes.text,
          mixedIn,
          wf4Body: wf4.redactedBody,
          wf4Restored,
          wf5Status: wf5.status,
          wf6ExactPairs,
          wf8HasEqYing: wf8Ops.some((o) => o.op === 'eq' && o.text === '应'),
          a2B64,
          a5B64,
        };
        """,
        {"phone": phone, "phone2": phone2, "cardFw": card_fw},
    )
    assert len(out["firstSid"]) == 7 and out["firstSid"].startswith("S") and out["firstSid"] != "S1"
    assert out["badgeAfterOff"] == "0 项映射"
    assert out["revAfterClearedRestore"] == f"回复 [联系电话-{out['firstSid']}-1]"
    assert out["rafScheduled"] == 1
    assert out["writeCount"] <= 3
    assert phone in out["finalRev"] and "[联系电话-" not in out["finalRev"]

    # W-F1
    assert phone not in out["wf1Body"]
    assert "[联系电话1]" in out["wf1Body"] and "[当事人甲]" in out["wf1Body"]
    assert card_fw not in out["wf1Note"]
    # W-F2
    assert "000001" not in out["wf2Body"] and phone not in out["wf2Body"]
    assert out["wf2Restored"] == "特别联系号码前缀" + phone
    # W-F3
    assert out["sidB"] != out["firstSid"] and out["sidB"] != "S2"
    assert out["mixedAborted"] is True
    assert out["mixedText"] == out["mixedIn"] and phone2 not in out["mixedText"]
    # W-F4
    assert "138\u200B0000\u200B0001" not in out["wf4Body"]
    assert "e\u0301@e\u0301.invalid" not in out["wf4Body"]
    assert out["wf4Restored"] == "电话138\u200B0000\u200B0001；e\u0301@e\u0301.invalid"
    # W-F5 parity with Python
    vmod = _load_verify()
    assert vmod.verify_texts("案情简称\n😀😀😀“甲乙丙丁戊己”", "案情简称\n😀😀😀原文如下")["status"] == out["wf5Status"] == "PASS"
    # W-F6 & W-F8
    assert out["wf6ExactPairs"] == 399
    assert out["wf8HasEqYing"] is True

    # A2: deleted run in replace_whole keeps <w:b/> from original heading while inserted run is regular weight
    import io
    with zipfile.ZipFile(io.BytesIO(base64.b64decode(out["a2B64"])), "r") as zf:
        root_a2 = etree.fromstring(zf.read("word/document.xml"))
    paras_a2 = root_a2.findall(f".//{W}body/{W}p")
    assert len(paras_a2) == 2
    del_r = paras_a2[1].find(f".//{W}del/{W}r")
    ins_r = paras_a2[1].find(f".//{W}ins/{W}r")
    assert del_r is not None and del_r.find(f"{W}rPr/{W}b") is not None
    assert ins_r is not None and ins_r.find(f"{W}rPr/{W}b") is None

    # A5: U+2028 exported as in-paragraph <w:br/> rather than splitting into 2 paragraphs
    with zipfile.ZipFile(io.BytesIO(base64.b64decode(out["a5B64"])), "r") as zf:
        root_a5 = etree.fromstring(zf.read("word/document.xml"))
    paras_a5 = root_a5.findall(f".//{W}body/{W}p")
    assert len(paras_a5) == 1
    assert paras_a5[0].find(f".//{W}br") is not None


def test_web_zip64_fail_closed_and_opc_member_validation():
    """Verify S-F3 (contradictory ZIP64 metadata rejected) & S-F7 (invalid OPC names rejected)."""
    xml = (
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        b"<w:body><w:p><w:r><w:t>ZIP64STRICT</w:t></w:r></w:p></w:body></w:document>"
    )
    good = _build_synthetic_zip64_eocd_docx(xml)
    # Locate ZIP64 EOCD inside good buffer
    z64_pos = good.index(b"PK\x06\x06")
    eocd_pos = good.index(b"PK\x05\x06")

    bad_rec_size = bytearray(good)
    struct.pack_into("<Q", bad_rec_size, z64_pos + 4, 9999)

    bad_disk = bytearray(good)
    struct.pack_into("<I", bad_disk, z64_pos + 16, 1)

    bad_cd_size = bytearray(good)
    struct.pack_into("<Q", bad_cd_size, z64_pos + 40, 0)

    bad_classic_mismatch = bytearray(good)
    struct.pack_into("<H", bad_classic_mismatch, eocd_pos + 10, 2)  # non-sentinel classic count != 1

    import io
    buf_lead_slash = io.BytesIO()
    with zipfile.ZipFile(buf_lead_slash, "w") as zf:
        zf.writestr("word/document.xml", xml)
        zf.writestr("/word/bad.xml", b"x")

    buf_pct_unres = io.BytesIO()
    with zipfile.ZipFile(buf_pct_unres, "w") as zf:
        zf.writestr("word/document.xml", xml)
        zf.writestr("word/%41.xml", b"x")

    buf_valid_pct = io.BytesIO()
    with zipfile.ZipFile(buf_valid_pct, "w") as zf:
        zf.writestr("word/document.xml", xml)
        zf.writestr("word/media/%E6%B5%8B.bin", b"ok")

    out = _run_web_js(
        r"""
        const toBuf = (b64) => {
          const u = Buffer.from(b64, 'base64');
          return u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength);
        };
        const tryRead = async (b64) => {
          try { return { ok: true, text: await E.readDocxTextFromBuffer(toBuf(b64)) }; }
          catch (e) { return { ok: false, err: e.message }; }
        };
        return {
          good: await tryRead(P.good),
          badRecSize: await tryRead(P.badRecSize),
          badDisk: await tryRead(P.badDisk),
          badCdSize: await tryRead(P.badCdSize),
          badClassic: await tryRead(P.badClassic),
          leadSlash: await tryRead(P.leadSlash),
          pctUnres: await tryRead(P.pctUnres),
          validPct: await tryRead(P.validPct),
        };
        """,
        {
            "good": base64.b64encode(good).decode("ascii"),
            "badRecSize": base64.b64encode(bytes(bad_rec_size)).decode("ascii"),
            "badDisk": base64.b64encode(bytes(bad_disk)).decode("ascii"),
            "badCdSize": base64.b64encode(bytes(bad_cd_size)).decode("ascii"),
            "badClassic": base64.b64encode(bytes(bad_classic_mismatch)).decode("ascii"),
            "leadSlash": base64.b64encode(buf_lead_slash.getvalue()).decode("ascii"),
            "pctUnres": base64.b64encode(buf_pct_unres.getvalue()).decode("ascii"),
            "validPct": base64.b64encode(buf_valid_pct.getvalue()).decode("ascii"),
        },
    )
    assert out["good"] == {"ok": True, "text": "ZIP64STRICT"}
    assert out["validPct"] == {"ok": True, "text": "ZIP64STRICT"}
    for key in ("badRecSize", "badDisk", "badCdSize", "badClassic", "leadSlash", "pctUnres"):
        assert out[key]["ok"] is False, f"Expected failure for {key}, got {out[key]}"


def test_review_redaction_uses_one_restore_grammar_and_strict_byok():
    out = _run_web_js(
        r"""
        const el = (id) => document.getElementById(id);
        el('origInput').value = '[联系电话-'+P[0]+'-1] [联系电话-SABCDEF-'+P[2]+'] ［电话１２３］';
        el('customNote').value = '［联系电话-'+P[1]+'-１］';
        el('chkAutoRedact').checked = true;
        await el('btnCopyPrompt').trigger('click');
        const copied = navigator.clipboard._text;
        el('apiBaseUrl').value = 'https://example.invalid/v1';
        localStorage.setItem('deai_byok_cfg', JSON.stringify({baseUrl:'https://example.invalid/v1', model:'test'}));
        const session = E.redactWithSession(P[2], '', '');
        const ph = session.redactedBody;
        const bad = [ph+' ［'+ph.slice(1), ph+' [联系电话-SFOREIGN-10000]', ph+' '+ph];
        const strict = bad.map(s => E.restoreTextWithReport(s, session.snapshot, {abortOnCrossSession:true}));
        const text = 'e@e.exámple；e@e.éxample；138\u200B\u200B\u200B0000\u200B0001';
        const hidden = E.redactWithSession(text, '', '');
        const restored = E.restoreTextWithReport(hidden.redactedBody, hidden.snapshot, {abortOnCrossSession:true});
        let sent, reply;
        window.fetch = async (_url, opts) => {
          sent = JSON.parse(opts.body).messages[1].content;
          const token = sent.match(/\[联系电话-S[A-Z0-9]+-1\]/)[0];
          reply = token+' '+token;
          let once = false;
          return {ok:true,body:{getReader(){return {async read(){
            if (once) return {done:true};
            once = true;
            return {done:false,value:new TextEncoder().encode('data: '+JSON.stringify({choices:[{delta:{content:reply}}]})+'\n')};
          }};}}};
        };
        await el('btnRunAi').trigger('click');
        return {copied, sent, bad, strict, text, hidden:hidden.redactedBody, restored:restored.text, reply, final:el('revInput').value};
        """,
        ["138" + "00000001", "139" + "00000001", "138" + "00000002"],
    )
    for outbound in (out["copied"], out["sent"]):
        assert all(number not in outbound for number in ("138" + "00000001", "139" + "00000001", "138" + "00000002"))
        assert "［电话１２３］" in outbound
    assert all(r["aborted"] and r["text"] == s for s, r in zip(out["bad"], out["strict"]))
    assert "@" not in out["hidden"] and "0001" not in out["hidden"]
    assert out["restored"] == out["text"]
    assert out["reply"] and out["final"] == out["reply"]


def test_byok_review_table_quotes_do_not_count_as_body_placeholders():
    out = _run_web_js(
        r"""
        const el = id => document.getElementById(id);
        el('origInput').value = P;
        el('chkAutoRedact').checked = true;
        localStorage.setItem('deai_byok_cfg', JSON.stringify({baseUrl:'https://example.invalid', model:'test'}));
        const results = [];
        for (const mode of ['quote', 'duplicate', 'foreign']) {
          let reply, expected;
          window.fetch = async (_url, opts) => {
            const p = JSON.parse(opts.body).messages[1].content.match(/\[联系电话-S[A-Z0-9]+-1\]/)[0];
            const draft = '第一部分：修改后的完整文书\n联系电话：'+p+(mode === 'duplicate' ? ' '+p : '');
            const review = '\n第二部分：可能影响法律含义的修改\n| 原文 | 改后 |\n| '+p+' | '+p+' |';
            reply = draft+review+(mode === 'foreign' ? ' [联系电话-SFOREIGN-1]' : '');
            expected = mode === 'quote' ? reply.split(p).join(P) : reply;
            let done = false;
            return {ok:true,body:{getReader(){return {async read(){
              if (done) return {done:true};
              done = true;
              return {done:false,value:new TextEncoder().encode('data: '+JSON.stringify({choices:[{delta:{content:reply}}]})+'\n')};
            }};}}};
          };
          await el('btnRunAi').trigger('click');
          results.push({mode, actual:el('revInput').value, expected});
        }
        return results;
        """,
        "138" + "00000001",
    )
    for case in out:
        assert case["actual"] == case["expected"], case["mode"]


def test_review_web_export_soft_sections_and_format_changes():
    import io

    out = _run_web_js(
        r"""
        const section = '第一部分：修改后的完整文书\u2028保留\u2028条款\n第二部分：可能影响法律含义的修改\n略';
        const b64 = async (a,b,mode) => Buffer.from(await E.buildLegalDocxBlob(a,b,mode).arrayBuffer()).toString('base64');
        let empty = false;
        try { E.buildLegalDocxBlob('', section.replace('保留\u2028条款',''), 'clean'); }
        catch (e) { empty = /正文/.test(e.message); }
        const clauses = Array(430).fill('双方应按约履行。');
        const rows = E.alignParagraphs(['甲项',...clauses,'乙项'], ['乙项',...clauses,'甲项']);
        return {
          clean: await b64('',section,'clean'),
          red: await b64('原始\u2028条款',section,'redline'),
          style: await b64('一份原始诉状标题','一份原始诉状标题已修改并将标题全长增加到超出三十二个字符的限定范围之外','redline'),
          edges: await b64('','甲\u2028\n\u2028乙','clean'),
          empty, exact:rows.filter(r=>r.a==='双方应按约履行。' && r.a===r.b).length
        };
        """
    )

    def tree(key):
        with zipfile.ZipFile(io.BytesIO(base64.b64decode(out[key]))) as zf:
            return etree.fromstring(zf.read("word/document.xml"))

    ns = {"w": W_URI}
    for key in ("clean", "red"):
        root = tree(key)
        assert root.xpath("//w:t/text()", namespaces=ns) == ["保留", "条款"]
        assert root.xpath("//w:br[not(ancestor::w:del)]", namespaces=ns)
    red = tree("red")
    assert red.xpath("//w:delText/text()", namespaces=ns) == ["原始"]
    assert len(tree("edges").findall(f".//{W}br")) == 2
    assert out["empty"] and out["exact"] == 430
    style = tree("style")
    change = style.find(f".//{W}rPrChange")
    assert change is not None and set(change.attrib) == {f"{W}{a}" for a in ("id", "author", "date")}
    assert change.find(f"{W}rPr/{W}b") is not None
    assert change.find(f"{W}rPr/{W}sz").get(f"{W}val") == "32"
    assert change.getparent().find(f"{W}sz").get(f"{W}val") == "24"


def test_word_exports_exclude_review_after_a_wrapped_heading():
    import io

    out = _run_web_js(
        r"""
        const out = [];
        for (const br of ['\n','\u2028']) {
          const draft = '第一部分：修改后的完整文书\n正式\u2028条款\n第二部分：'+br+'可能影响法律含义的修改\n审阅附注';
          for (const mode of ['clean', 'redline']) {
            const blob = E.buildLegalDocxBlob('原始\u2028条款', draft, mode);
            out.push(Buffer.from(await blob.arrayBuffer()).toString('base64'));
          }
        }
        return out;
        """
    )
    for blob in out:
        with zipfile.ZipFile(io.BytesIO(base64.b64decode(blob))) as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        assert [node.text for node in root.iter(f"{W}t") if node.text] == ["正式", "条款"]
        assert len(list(root.iter(f"{W}br"))) == 1


def test_word_exports_keep_a_clause_that_starts_like_the_review_heading():
    import io

    out = _run_web_js(
        r"""
        const clause = '可能影响法律含义的修改须经双方书面确认。';
        const draft = '序言\n第二部分：\n'+clause+'\n继续履行。';
        const result = [];
        for (const review of ['', '\n**第二部分：可能影响法律含义的修改清单**\n审阅附注']) {
          for (const mode of ['clean', 'redline']) {
            const blob = E.buildLegalDocxBlob(draft, draft+review, mode);
            result.push(Buffer.from(await blob.arrayBuffer()).toString('base64'));
          }
        }
        return result;
        """
    )
    for blob in out:
        with zipfile.ZipFile(io.BytesIO(base64.b64decode(blob))) as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        assert [node.text for node in root.iter(f"{W}t") if node.text] == [
            "序言", "第二部分：", "可能影响法律含义的修改须经双方书面确认。", "继续履行。",
        ]


def test_word_exports_strip_markdown_review_headings_with_same_line_suffixes():
    import io

    out = _run_web_js(
        r"""
        const out = [];
        for (const heading of ['## 第二部分：可能影响法律含义的修改 ##\n审阅附注', '**第二部分：可能影响法律含义的修改清单**：无']) {
          for (const mode of ['clean', 'redline']) {
            const blob = E.buildLegalDocxBlob('正式条款', '正式条款\n'+heading, mode);
            out.push(Buffer.from(await blob.arrayBuffer()).toString('base64'));
          }
        }
        return out;
        """
    )
    for blob in out:
        with zipfile.ZipFile(io.BytesIO(base64.b64decode(blob))) as zf:
            root = etree.fromstring(zf.read("word/document.xml"))
        assert [node.text for node in root.iter(f"{W}t") if node.text] == ["正式条款"]


def test_review_zip_local_header_integrity_and_opc_names():
    import io

    xml = f'<w:document xmlns:w="{W_URI}"><w:body><w:p><w:r><w:t>正文</w:t></w:r></w:p></w:body></w:document>'.encode()

    class NonSeekable(io.BytesIO):
        def seek(self, *_):
            raise io.UnsupportedOperation("not seekable")

    def archive(extra=None, *, descriptor=False, zip64=False):
        buffer = NonSeekable() if descriptor else io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as zf:
            with zf.open("word/document.xml", "w", force_zip64=zip64) as entry:
                entry.write(xml)
            if extra:
                zf.writestr(extra, b"")
        return buffer.getvalue()

    bad_name, bad_method, bad_crc = (bytearray(archive()) for _ in range(3))
    bad_name[30] = ord("W")
    bad_method[8] = 8
    bad_crc[14] ^= 1
    fixtures = {
        "valid": archive("[Content_Types].xml"),
        "escape": archive("word/a%20b.bin"),
        "descriptor": archive(descriptor=True),
        "descriptor64": archive(descriptor=True, zip64=True),
        "space": archive("word/a b.bin"),
        "slash": archive("word/a%2Fb.bin"),
        "dot": archive("word/a."),
        "name": bad_name,
        "method": bad_method,
        "crc": bad_crc,
    }
    out = _run_web_js(
        r"""
        const out = {};
        for (const [k,v] of Object.entries(P)) {
          const b = Buffer.from(v, 'base64');
          try { out[k] = await E.readDocxTextFromBuffer(b.buffer.slice(b.byteOffset,b.byteOffset+b.length)); }
          catch (e) { out[k] = e.message; }
        }
        return out;
        """,
        {k: base64.b64encode(v).decode("ascii") for k, v in fixtures.items()},
    )
    assert all(out[k] == "正文" for k in ("valid", "escape", "descriptor", "descriptor64"))
    assert all("OPC" in out[k] for k in ("space", "slash", "dot"))
    assert all("本地头与中央目录" in out[k] for k in ("name", "method", "crc"))


def test_v035_web_audit_parity_volume_page_contract_clause_and_month_day():
    base = (
        "2025年3月18日签订合同，同年5月12日交付，5月20日验收合格后30日内付款。"
        "依据合同第7.2条及《对账单》（证据1至证据4，卷宗第12–28页），乙公司应付款。"
    )
    out = _run_web_js(
        r"""
        const base = P.base;
        const pre = E.runPreAudit(base);
        const tVol = E.runCompareAudit(base, base.replace('卷宗第12–28页', '卷宗第13–29页'));
        const tClause = E.runCompareAudit(base, base.replace('第7.2条', '第7.3条'));
        const tMd1 = E.runCompareAudit(base, base.replace('同年5月12日', '同年6月12日'));
        const tMd2 = E.runCompareAudit(base, base.replace('5月20日', '6月20日'));
        return {
          durs: pre.locked['期限'],
          tVol: { status: tVol.status, cats: tVol.issues.filter(i => i.sev === 'FAIL').map(i => i.cat) },
          tClause: { status: tClause.status, cats: tClause.issues.filter(i => i.sev === 'FAIL').map(i => i.cat) },
          tMd1: { status: tMd1.status, cats: tMd1.issues.filter(i => i.sev === 'FAIL').map(i => i.cat) },
          tMd2: { status: tMd2.status, cats: tMd2.issues.filter(i => i.sev === 'FAIL').map(i => i.cat) },
        };
        """,
        {"base": base},
    )
    assert out["durs"] == ["30日"]
    assert out["tVol"]["status"] == "FAIL" and any("证据" in c for c in out["tVol"]["cats"])
    assert out["tClause"]["status"] == "FAIL" and any("法条" in c for c in out["tClause"]["cats"])
    assert out["tMd1"]["status"] == "FAIL" and any("日期" in c for c in out["tMd1"]["cats"])
    assert out["tMd2"]["status"] == "FAIL" and any("日期" in c for c in out["tMd2"]["cats"])
