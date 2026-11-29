"""批注作者名可配置（自用版）回归测试。

钉死三件事：
1. 作者名落盘在 settings.json，且**切语言不抹掉**（合并写）；
2. 改名后写入的批注 w:author 用新名字；
3. 🔴 最关键：改名后**上一遍旧批注仍能被清掉** —— 清除靠固定 initials 标记，
   绝不靠作者名。这条挂了，客户改名后反复修正就会堆一堆旧气泡。
"""

from __future__ import annotations

import os
import sys

import pytest
from docx import Document
from docx.oxml.ns import qn

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from src import settings                    # noqa: E402
from src.engine import comments             # noqa: E402
from src.ui import i18n                     # noqa: E402

# 在 fixture 替换之前抓住真实实现（后面要恢复它验证「改名后仍用新名字」）
_REAL_GET_AUTHOR = comments.get_comment_author


@pytest.fixture
def isolated_settings(tmp_path, monkeypatch):
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "settings.json"))
    # 作者名是全局设置，测试之间必须复位，否则会污染别的测试
    monkeypatch.setattr(comments, "get_comment_author",
                        lambda: comments.DEFAULT_COMMENT_AUTHOR)
    yield
    monkeypatch.undo()


def _add_para(doc, text="Body text."):
    return doc.add_paragraph(text)


def _authors(doc):
    part = doc.part.part_related_by(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
    root = getattr(part, "element", None)
    if root is None:
        from docx.oxml import parse_xml
        root = parse_xml(part.blob)
    return [(c.get(qn("w:author")), c.get(qn("w:initials")))
            for c in root.findall(qn("w:comment"))]


# ------------------------------------------------------------------ 设置读写
def test_default_author(monkeypatch, tmp_path):
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "nope.json"))
    assert comments.get_comment_author() == comments.DEFAULT_COMMENT_AUTHOR


def test_roundtrip_and_language_toggle_preserves_author(monkeypatch, tmp_path):
    p = tmp_path / "settings.json"
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(p))
    assert comments.set_comment_author("芦苇自用") is True
    assert comments.get_comment_author() == "芦苇自用"
    # 切语言是合并写，绝不能把批注名抹掉
    assert i18n.save_lang("zh") is True
    assert i18n.load_lang() == "zh"
    assert comments.get_comment_author() == "芦苇自用"
    assert i18n.save_lang("en") is True
    assert comments.get_comment_author() == "芦苇自用"
    # 反向也一样：写作者名不能抹掉语言
    assert settings.get_setting("lang") == "en"


def test_blank_and_non_string_rejected(monkeypatch, tmp_path):
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "settings.json"))
    assert comments.set_comment_author("   ") is False
    assert comments.set_comment_author(None) is False
    assert comments.get_comment_author() == comments.DEFAULT_COMMENT_AUTHOR


def test_corrupt_settings_fall_back(monkeypatch, tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{not json", encoding="utf-8")
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(p))
    assert comments.get_comment_author() == comments.DEFAULT_COMMENT_AUTHOR


# ------------------------------------------------------------------ 批注写入 / 清除
def test_add_comment_uses_configured_author(isolated_settings, monkeypatch, tmp_path):
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "settings.json"))
    comments.set_comment_author("Dr. Reed")
    # 恢复真实实现（fixture 把它替换成默认了）
    monkeypatch.setattr(comments, "get_comment_author", _REAL_GET_AUTHOR)

    doc = Document()
    comments.add_comment(doc, _add_para(doc), "Changed heading size.")
    assert _authors(doc) == [("Dr. Reed", comments._OUR_COMMENT_MARKER)]


def test_rename_then_strip_old_comments(isolated_settings, tmp_path, monkeypatch):
    """改名之后，旧名字写的批注必须照样清得掉（本次自用版的核心回归）。"""
    p = tmp_path / "settings.json"
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(p))

    # 第一遍：默认名写一批批注
    doc = Document()
    comments.add_comment(doc, _add_para(doc), "first pass")
    assert _authors(doc) == [(comments.DEFAULT_COMMENT_AUTHOR,
                              comments._OUR_COMMENT_MARKER)]

    # 用户改名
    comments.set_comment_author("My Name")
    monkeypatch.setattr(comments, "get_comment_author", _REAL_GET_AUTHOR)

    # 第二遍：清除旧批注（此时配置里的作者名已经变了）
    assert comments.strip_our_comments(doc) == 1
    assert _authors(doc) == []

    # 新批注用新名字
    comments.add_comment(doc, _add_para(doc), "second pass")
    assert _authors(doc) == [("My Name", comments._OUR_COMMENT_MARKER)]


def test_strip_does_not_touch_user_comments(tmp_path, monkeypatch):
    """用户自己写的批注（作者名不同、initials 不是标记）绝不能被删。"""
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "settings.json"))
    doc = Document()
    comments.add_comment(doc, _add_para(doc), "ours")
    # 手工塞一条用户批注
    import datetime
    from docx.oxml import OxmlElement
    part, root = comments._get_comments_part(doc)
    c = OxmlElement("w:comment")
    c.set(qn("w:id"), "99")
    c.set(qn("w:author"), "Prof. X")
    c.set(qn("w:initials"), "PX")
    c.set(qn("w:date"), datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    cp = OxmlElement("w:p")
    cr = OxmlElement("w:r")
    ct = OxmlElement("w:t")
    ct.text = "user note"
    cr.append(ct)
    cp.append(cr)
    c.append(cp)
    root.append(c)
    comments._reserialize(part, root)   # 裸 Part 必须回写 blob，否则重新读时丢失

    assert comments.strip_our_comments(doc) == 1
    assert _authors(doc) == [("Prof. X", "PX")]


def test_strip_legacy_author_without_initials(tmp_path, monkeypatch):
    """极老版本批注：没有 initials 但作者是默认名 —— 仍按兜底规则清掉。"""
    monkeypatch.setenv("TFD_SETTINGS_FILE", str(tmp_path / "settings.json"))
    doc = Document()
    import datetime
    from docx.oxml import OxmlElement
    part, root = comments._get_comments_part(doc)
    c = OxmlElement("w:comment")
    c.set(qn("w:id"), "7")
    c.set(qn("w:author"), comments.DEFAULT_COMMENT_AUTHOR)
    c.set(qn("w:date"), datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    cp = OxmlElement("w:p")
    c.append(cp)
    root.append(c)
    comments._reserialize(part, root)
    assert comments.strip_our_comments(doc) == 1
    assert _authors(doc) == []
