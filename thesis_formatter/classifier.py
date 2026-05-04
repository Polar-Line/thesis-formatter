"""段落分类器：识别论文中每个段落的语义角色"""

import re
from enum import Enum, auto
from functools import lru_cache

# 预编译的内联正则（兼容字间空格：如"中 文 摘 要"、"目  录"、"致  谢"）
_RE_TOC_TITLE = re.compile(r'^\s*目\s*录\s*$')
_RE_REF_TITLE = re.compile(r'^\s*(?:参\s*考|參\s*攷)\s*(?:文\s*献|文\s*獻)\s*$')
_RE_APPENDIX = re.compile(r'^\s*附\s*录')
_RE_ACKNOWLEDGMENTS = re.compile(r'^\s*致\s*谢\s*$')
_RE_ABSTRACT_CN = re.compile(r'^\s*(?:中\s*文\s*)?摘\s*要\s*$')
_RE_ABSTRACT_EN = re.compile(r'^\s*ABSTRACT\s*$', re.IGNORECASE)
_RE_KEYWORDS_CN = re.compile(r'^\s*关\s*键\s*词\s*[：:]|^\s*關\s*鍵\s*詞\s*[：:]')
_RE_KEYWORDS_EN = re.compile(r'^\s*Key\s*words?\s*[：:]', re.IGNORECASE)
_RE_EQUATION = re.compile(r'^\s*\([\d.]+\)\s*$')
_RE_CHINESE_CHAPTER = re.compile(r'^\s*第[一二三四五六七八九十百千万\d]+章')
_RE_SECTION_NUM = re.compile(r'^\s*(\d+(?:\.\d+)*)\s*')


def is_toc_like(text: str) -> bool:
    """检测是否像目录条目（有前导点或页码）"""
    return bool(re.search(r'\.{3,}\s*\d+$', text)) or bool(re.search(r'\t\d+$', text))


class ParaRole(Enum):
    COVER_FIELD = auto()
    DECLARATION = auto()
    ABSTRACT_TITLE_CN = auto()
    ABSTRACT_CONTENT_CN = auto()
    ABSTRACT_KEYWORDS_CN = auto()
    ABSTRACT_TITLE_EN = auto()
    ABSTRACT_CONTENT_EN = auto()
    ABSTRACT_KEYWORDS_EN = auto()
    TOC_TITLE = auto()
    TOC_ENTRY = auto()
    CHAPTER_HEADING = auto()
    SECTION_HEADING = auto()
    BODY = auto()
    FIGURE_CAPTION = auto()
    TABLE_CAPTION = auto()
    EQUATION = auto()
    REF_TITLE = auto()
    REF_ENTRY = auto()
    APPENDIX_TITLE = auto()
    ACKNOWLEDGMENTS_TITLE = auto()
    ACHIEVEMENTS_TITLE = auto()
    UNKNOWN = auto()


class Classifier:
    """根据 YAML 配置中的格式规则，识别段落类型"""

    def __init__(self, config: dict):
        self.config = config
        self._build_patterns()

    def _build_patterns(self) -> None:
        """从配置中提取识别模式"""
        cfg = self.config

        self.heading_patterns: list[tuple[int, re.Pattern]] = []
        for h in cfg.get("headings", []):
            num = h.get("numbering", "")
            lvl = h["level"]
            regex = self._numbering_to_regex(num)
            self.heading_patterns.append((lvl, re.compile(regex)))

        fig_num = cfg.get("figures", {}).get("caption", {}).get("numbering", "图%1.%2")
        tab_num = cfg.get("tables", {}).get("caption", {}).get("numbering", "表%1.%2")
        self.figure_pattern = re.compile(self._numbering_to_regex(fig_num))
        self.table_pattern = re.compile(self._numbering_to_regex(tab_num))

        cite_fmt = cfg.get("references", {}).get("citation", {})
        bracket = cite_fmt.get("bracket", "square") if cite_fmt else "square"
        if bracket == "square":
            self.ref_entry_pattern = re.compile(r'^\s*\[\d+\]')
        else:
            self.ref_entry_pattern = re.compile(r'^\s*\(\d+\)')

    def _numbering_to_regex(self, num: str) -> str:
        r"""'第%1章' → r'第[一二三四五六七八九十\d]+章\s*'
           '%1.%2'  → r'\d+\.\d+\s'
           '%1.%2.%3' → r'\d+\.\d+\.\d+\s'
        """
        if not num:
            return r'$^'
        s = re.escape(num)
        s = s.replace(r'%1', r'[一二三四五六七八九十\d]+')
        s = s.replace(r'%2', r'\d+')
        s = s.replace(r'%3', r'\d+')
        s = s.replace(r'%4', r'\d+')
        s = s.replace(r'%5', r'\d+')
        return r'^\s*' + s + r'[\s　]*'

    def classify(self, text: str, style_name: str = "") -> ParaRole:
        """识别单个段落的角色（LRU 缓存）"""
        heading_tup = tuple((lvl, pat) for lvl, pat in self.heading_patterns)
        return _classify_cached(
            text, style_name, heading_tup,
            self.figure_pattern, self.table_pattern, self.ref_entry_pattern,
        )


@lru_cache(maxsize=2048)
def _classify_cached(
    text: str,
    style_name: str,
    heading_patterns: tuple[tuple[int, re.Pattern], ...],
    figure_pattern: re.Pattern,
    table_pattern: re.Pattern,
    ref_entry_pattern: re.Pattern,
) -> ParaRole:
    t = text.strip()
    if not t:
        return ParaRole.UNKNOWN

    if style_name and 'toc' in style_name.lower():
        if is_toc_like(t):
            return ParaRole.TOC_ENTRY
        return ParaRole.TOC_TITLE

    if _RE_TOC_TITLE.match(t):
        return ParaRole.TOC_TITLE

    if _RE_REF_TITLE.match(t):
        return ParaRole.REF_TITLE
    if ref_entry_pattern.match(t):
        return ParaRole.REF_ENTRY

    if _RE_APPENDIX.match(t):
        return ParaRole.APPENDIX_TITLE

    if _RE_ACKNOWLEDGMENTS.match(t):
        return ParaRole.ACKNOWLEDGMENTS_TITLE

    if _RE_ABSTRACT_CN.match(t):
        return ParaRole.ABSTRACT_TITLE_CN
    if _RE_ABSTRACT_EN.match(t):
        return ParaRole.ABSTRACT_TITLE_EN

    if _RE_KEYWORDS_CN.match(t):
        return ParaRole.ABSTRACT_KEYWORDS_CN
    if _RE_KEYWORDS_EN.match(t):
        return ParaRole.ABSTRACT_KEYWORDS_EN

    if figure_pattern.match(t):
        return ParaRole.FIGURE_CAPTION
    if table_pattern.match(t):
        return ParaRole.TABLE_CAPTION

    if _RE_EQUATION.match(t):
        return ParaRole.EQUATION

    cover_kw = ['学院', '学号', '导师', '题目', '承诺', '声明', '授权', '签名', '原创性', '毕业设计']
    if len(t) < 20 and any(kw in t for kw in cover_kw) and '：' not in t and ':' not in t:
        return ParaRole.COVER_FIELD

    for lvl, pattern in heading_patterns:
        if pattern.match(t):
            if lvl == 1:
                return ParaRole.CHAPTER_HEADING
            else:
                return ParaRole.SECTION_HEADING

    if _RE_CHINESE_CHAPTER.match(t):
        return ParaRole.CHAPTER_HEADING

    m = _RE_SECTION_NUM.match(t)
    if m and m.group(1):
        parts = m.group(1).split('.')
        if len(parts) >= 2:
            return ParaRole.SECTION_HEADING

    if len(t) > 30:
        return ParaRole.BODY

    return ParaRole.UNKNOWN
