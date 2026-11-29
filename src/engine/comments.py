"""Word 批注（comments.xml）模块 —— 海外版「一键修正」的改动说明层。

PaperFormat Pro —— 用 python-docx 的 Part 模型在文档里写入批注，
让用户知道「哪段被改了、按什么规则改的、该怎么手动调」。

设计铁律（移植自国内版踩坑记录）：
- 每遍修正开头先 `strip_our_comments()` 清掉本工具上一遍写的批注（按**固定身份标记**
  判定，见 _OUR_COMMENT_MARKER），避免「旧气泡带下来」显得脏（国内版 Pit 4）。
  这样无论跑多少遍，批注始终是「当前这一遍」的。
- 🔴 身份标记与显示作者名**必须分开**（v2.3.125-private1）：显示名可由用户在界面里改
  （`w:author`），但清除标记固定写死，绝不跟着作者名变 —— 否则用户一改名，上一遍
  写的旧批注就认不出来、清不掉，反复修正会堆一堆旧气泡。
- 绝不改写用户 / 模板原有批注（只清带我们固定标记的）。
- 批注只加在「被改动的段」与「标题段」上；正文逐段不逐一加（太吵），改为文档首段一条
  汇总批注说明本遍全部页面 / 正文级改动。
- 全部英文（海外用户）。

本模块只依赖 python-docx 的底层 Part 模型，不依赖任何网络 / LLM。
"""

from __future__ import annotations

import datetime
from typing import Optional

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree

try:
    from ..settings import get_setting, update_setting
except ImportError:
    # 兼容把 src/ 与 src/engine/ 都塞进 sys.path 的历史测试导入方式
    from settings import get_setting, update_setting   # type: ignore[no-redef]

# 批注作者的**默认显示名**（界面可改，落盘在 settings.json 的 comment_author）。
DEFAULT_COMMENT_AUTHOR = "PaperFormat Pro"
# 兼容旧调用方 / 测试引用的名字。
COMMENT_AUTHOR = DEFAULT_COMMENT_AUTHOR

_SETTINGS_KEY = "comment_author"

# 🔴 固定身份标记（不是显示名！）：所有本工具批注都写 w:initials="TFD"，
# strip_our_comments 只认这个。历史上本就写死这个值，所以老版本写的批注也带它 ——
# 改作者名不需要迁移。用户改名后上一遍的旧批注依旧能被认出并清掉。
_OUR_COMMENT_MARKER = "TFD"
# 更老的版本 / 极端情况：万一有条本工具批注没带 initials 标记，仍按默认作者名兜底认。
_LEGACY_AUTHOR = DEFAULT_COMMENT_AUTHOR


def get_comment_author() -> str:
    """当前批注作者名（界面可改）；空值 / 非字符串一律回退默认。"""
    val = get_setting(_SETTINGS_KEY)
    if isinstance(val, str) and val.strip():
        return val.strip()
    return DEFAULT_COMMENT_AUTHOR


def set_comment_author(name: str) -> bool:
    """设置批注作者名（合并写，不动 lang 等其他设置）。失败返回 False。"""
    if not isinstance(name, str) or not name.strip():
        return False
    return update_setting(_SETTINGS_KEY, name.strip())

_W_COMMENTS_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_COMMENT_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
_COMMENT_PARTNAME = "/word/comments.xml"


def _get_comments_part(document):
    """返回 (part, root_element)。若文档尚无 comments 部件则新建并注册。

    新建时同时注册 [Content_Types].xml 的 Override 与 document.xml.rels 的关系，
    保证 Word 能识别 comments.xml。

    ⚠️ 关键：已存在的 comments 部件是 python-docx 的 ``CommentsPart``（``XmlPart``
    子类），它的 ``blob`` 是**由 ``element`` 现场序列化**出来的 —— 往 ``part._blob``
    里写东西在保存时会被完全忽略。所以这里必须直接拿 ``part.element`` 当根元素来改，
    否则「对已修正过的文档再跑一遍修正」会变成：旧批注清不掉、新批注文字丢失、
    段落里只留下指向不存在 id 的孤儿标记（Word 可能提示文档需要修复）。
    """
    main = document.part
    part = None
    try:
        part = main.part_related_by(RT.COMMENTS)
    except Exception:
        part = None
    if part is None:
        blob = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:comments xmlns:w="' + _W_COMMENTS_NS.encode("utf-8") + b'"/>'
        )
        part = Part(PackURI(_COMMENT_PARTNAME), _COMMENT_CT, blob, main.package)
        main.relate_to(part, RT.COMMENTS)
        try:
            main.package.content_types.add_override(_COMMENT_PARTNAME, _COMMENT_CT)
        except Exception:
            # 已存在 Override 或 content_types 模型略有差异时忽略，不阻断主流程
            pass
    # XmlPart（CommentsPart）以 element 为唯一真源；我们自建的裸 Part 才需要解析 blob。
    root = getattr(part, "element", None)
    if root is None:
        root = parse_xml(part.blob)
    return part, root


def _reserialize(part, root) -> None:
    """把改动后的 comments 根元素写回。

    - ``XmlPart``（CommentsPart）：root 就是 ``part.element``，树已在内存里改好，
      ``doc.save()`` 会自动序列化它 —— 这里**什么都不用做**；
    - 我们自建的裸 ``Part``（文档原本没有批注部件时）：没有 element，需回写 ``_blob``。
    """
    if getattr(part, "element", None) is not None:
        return
    part._blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def add_comment(document, para, text: str) -> int:
    """在 para 旁加一条批注，返回批注 id。

    - 在 comments.xml 追加一个 w:comment（作者=界面配置的批注名，默认 PaperFormat Pro）；
    - 身份标记 w:initials 恒为 _OUR_COMMENT_MARKER，与显示名无关（见模块 docstring）；
    - 在段落首尾插入 w:commentRangeStart / w:commentRangeEnd，并在段尾追加
      w:commentReference run。
    """
    part, root = _get_comments_part(document)
    ids = [int(c.get(qn("w:id"))) for c in root.findall(qn("w:comment"))]
    nid = (max(ids) + 1) if ids else 0

    c = OxmlElement("w:comment")
    c.set(qn("w:id"), str(nid))
    c.set(qn("w:author"), get_comment_author())
    c.set(qn("w:date"), datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    c.set(qn("w:initials"), _OUR_COMMENT_MARKER)
    cp = OxmlElement("w:p")
    cr = OxmlElement("w:r")
    ct = OxmlElement("w:t")
    ct.set(qn("xml:space"), "preserve")
    ct.text = text
    cr.append(ct)
    cp.append(cr)
    c.append(cp)
    root.append(c)
    _reserialize(part, root)

    # 段落标记
    p_el = para._p
    cs = OxmlElement("w:commentRangeStart")
    cs.set(qn("w:id"), str(nid))
    ce = OxmlElement("w:commentRangeEnd")
    ce.set(qn("w:id"), str(nid))
    cref_r = OxmlElement("w:r")
    cref = OxmlElement("w:commentReference")
    cref.set(qn("w:id"), str(nid))
    cref_r.append(cref)

    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(cs)        # w:pPr 之后第一个位置
    else:
        p_el.insert(0, cs)
    p_el.append(ce)
    p_el.append(cref_r)
    return nid


def strip_our_comments(document) -> int:
    """清掉本工具上一遍写的批注（按**固定身份标记**），返回清除的批注数。

    🔴 绝不按 w:author 认（作者名现在可由用户改）—— 按 w:initials == _OUR_COMMENT_MARKER 认，
    老版本批注（作者名 = 默认名但 initials 缺失时）再按默认作者名兜底。
    这样用户改了批注名之后，上一遍写的旧批注依然清得掉。

    同时移除 document.xml 里对应的 commentRangeStart / commentRangeEnd /
    commentReference 标记，避免残留孤立标记。幂等：无本工具批注时返回 0。
    """
    main = document.part
    part = None
    try:
        part = main.part_related_by(RT.COMMENTS)
    except Exception:
        return 0
    if part is None:
        return 0

    # 必须用「活的」 element 当根（CommentsPart 是 XmlPart，blob 由 element 序列化而来；
    # 另起一棵树来删，改完不会落盘，旧批注就永远清不掉）。
    root = getattr(part, "element", None)
    if root is None:
        root = parse_xml(part.blob)
    def _is_ours(c):
        # ① 固定 initials 标记（当前实现 + 所有历史版本都写这个值）——首选；
        # ② 万一 initials 缺失，退到默认作者名兜底（极老版本 / 外部手工构造）。
        # 绝不拿「当前配置的作者名」来认，否则一改名旧批注就清不掉了。
        if c.get(qn("w:initials")) == _OUR_COMMENT_MARKER:
            return True
        return c.get(qn("w:initials")) is None and c.get(qn("w:author")) == _LEGACY_AUTHOR

    our_ids = {
        c.get(qn("w:id"))
        for c in root.findall(qn("w:comment"))
        if _is_ours(c)
    }
    if not our_ids:
        return 0

    for c in list(root):
        if c.get(qn("w:id")) in our_ids:
            root.remove(c)
    _reserialize(part, root)

    # 移除 document.xml 中的对应标记
    doc_root = main.element
    to_remove = []
    for el in doc_root.iter():
        tag = el.tag
        if tag in (qn("w:commentRangeStart"), qn("w:commentRangeEnd")):
            if el.get(qn("w:id")) in our_ids:
                to_remove.append(el)
        elif tag == qn("w:r"):
            cref = el.find(qn("w:commentReference"))
            if cref is not None and cref.get(qn("w:id")) in our_ids:
                to_remove.append(el)
    for el in to_remove:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    return len(our_ids)
