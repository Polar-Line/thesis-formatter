"""段落分类器：识别论文中每个段落的语义角色"""

import re
from enum import Enum, auto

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
        self._cache: dict[tuple[str, str], ParaRole] = {}

    def _build_patterns(self) -> None:
        """从配置中提取识别模式"""
        cfg = self.config

        # 标题编号模式：从 headings 配置生成
        self.heading_patterns = []
        for h in cfg.get("headings", []):
            num = h.get("numbering", "")
            lvl = h["level"]
            regex = self._numbering_to_regex(num)
            self.heading_patterns.append((lvl, re.compile(regex)))

        # 图/表题注编号模式
        fig_num = cfg.get("figures", {}).get("caption", {}).get("numbering", "图%1.%2")
        tab_num = cfg.get("tables", {}).get("caption", {}).get("numbering", "表%1.%2")
        self.figure_pattern = re.compile(self._numbering_to_regex(fig_num))
        self.table_pattern = re.compile(self._numbering_to_regex(tab_num))

        # 引用格式
        cite_fmt = cfg.get("references", {}).get("citation", {})
        bracket = cite_fmt.get("bracket", "square")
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
            return r'$^'  # never match
        s = re.escape(num)
        s = s.replace(r'%1', r'[一二三四五六七八九十\d]+')
        s = s.replace(r'%2', r'\d+')
        s = s.replace(r'%3', r'\d+')
        s = s.replace(r'%4', r'\d+')
        s = s.replace(r'%5', r'\d+')
        return r'^\s*' + s + r'[\s　]*'

    def _is_toc_like(self, text: str) -> bool:
        """检测是否像目录条目（有前导点或页码）"""
        return bool(re.search(r'\.{3,}\s*\d+$', text)) or bool(re.search(r'\t\d+$', text))

    def classify(self, text: str, style_name: str = "") -> ParaRole:
        """识别单个段落的角色（带缓存）"""
        cache_key = (text, style_name)
        if cache_key in self._cache:
            return self._cache[cache_key]
        result = self._classify_uncached(text, style_name)
        self._cache[cache_key] = result
        return result

    def _classify_uncached(self, text: str, style_name: str) -> ParaRole:
        t = text.strip()
        if not t:
            return ParaRole.UNKNOWN

        # 目录区：已经在 toc 样式的段落
        if style_name and 'toc' in style_name.lower():
            if self._is_toc_like(t):
                return ParaRole.TOC_ENTRY
            return ParaRole.TOC_TITLE

        # 目录标题（不在 toc 样式中的）
        if _RE_TOC_TITLE.match(t):
            return ParaRole.TOC_TITLE

        # 参考文献区
        if _RE_REF_TITLE.match(t):
            return ParaRole.REF_TITLE
        if self.ref_entry_pattern.match(t):
            return ParaRole.REF_ENTRY

        # 附录（兼容 "附录"、"附  录"、"附录A"）
        if _RE_APPENDIX.match(t):
            return ParaRole.APPENDIX_TITLE

        # 致谢（兼容 "致谢"、"致  谢"）
        if _RE_ACKNOWLEDGMENTS.match(t):
            return ParaRole.ACKNOWLEDGMENTS_TITLE

        # 摘要
        if _RE_ABSTRACT_CN.match(t):
            return ParaRole.ABSTRACT_TITLE_CN
        if _RE_ABSTRACT_EN.match(t):
            return ParaRole.ABSTRACT_TITLE_EN

        # 关键词
        if _RE_KEYWORDS_CN.match(t):
            return ParaRole.ABSTRACT_KEYWORDS_CN
        if _RE_KEYWORDS_EN.match(t):
            return ParaRole.ABSTRACT_KEYWORDS_EN

        # 图表题注
        if self.figure_pattern.match(t):
            return ParaRole.FIGURE_CAPTION
        if self.table_pattern.match(t):
            return ParaRole.TABLE_CAPTION

        # 公式
        if _RE_EQUATION.match(t):
            return ParaRole.EQUATION

        # 封面/声明页字段：短行 + 关键字 + 有明显空格分隔（手写填空排版）
        # 排除含冒号的（正文小标题如 "个体因素：xxx"）
        cover_kw = ['学院', '学号', '导师', '题目', '承诺', '声明', '授权', '签名', '原创性', '毕业设计']
        if len(t) < 20 and any(kw in t for kw in cover_kw) and '：' not in t and ':' not in t:
            return ParaRole.COVER_FIELD

        # 多级标题：优先匹配配置中的 numbering 模式
        for lvl, pattern in self.heading_patterns:
            if pattern.match(t):
                if lvl == 1:
                    return ParaRole.CHAPTER_HEADING
                else:
                    return ParaRole.SECTION_HEADING

        # 中文数字章（第一章、第二章...）
        if _RE_CHINESE_CHAPTER.match(t):
            return ParaRole.CHAPTER_HEADING

        # 数字编号（1.1, 1.1.1...）
        m = _RE_SECTION_NUM.match(t)
        if m and m.group(1):
            parts = m.group(1).split('.')
            if len(parts) >= 2:
                return ParaRole.SECTION_HEADING

        # 长文本 → 正文
        if len(t) > 30:
            return ParaRole.BODY

        return ParaRole.UNKNOWN
