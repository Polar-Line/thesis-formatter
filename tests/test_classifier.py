# tests/test_classifier.py
import pytest
from thesis_formatter.classifier import Classifier, ParaRole


@pytest.fixture
def classifier():
    config = {
        "headings": [
            {"level": 1, "numbering": "第%1章"},
            {"level": 2, "numbering": "%1.%2"},
            {"level": 3, "numbering": "%1.%2.%3"},
        ],
        "figures": {"caption": {"numbering": "图%1.%2"}},
        "tables": {"caption": {"numbering": "表%1.%2"}},
        "references": {"citation": {"bracket": "square"}},
    }
    return Classifier(config)


class TestChapterHeading:
    def test_chinese_chapter(self, classifier):
        assert classifier.classify("第一章 绪论") == ParaRole.CHAPTER_HEADING

    def test_chinese_chapter_no_space(self, classifier):
        assert classifier.classify("第二章绪论") == ParaRole.CHAPTER_HEADING

    def test_numbered_chapter(self, classifier):
        assert classifier.classify("第1章 绪论") == ParaRole.CHAPTER_HEADING

    def test_numbered_chapter_two_digit(self, classifier):
        assert classifier.classify("第12章 结论") == ParaRole.CHAPTER_HEADING


class TestSectionHeading:
    def test_section_2(self, classifier):
        assert classifier.classify("1.1 背景") == ParaRole.SECTION_HEADING

    def test_section_3(self, classifier):
        assert classifier.classify("1.1.1 详细说明") == ParaRole.SECTION_HEADING

    def test_section_no_space(self, classifier):
        assert classifier.classify("1.6.1标题") == ParaRole.SECTION_HEADING


class TestAbstract:
    def test_abstract_cn(self, classifier):
        assert classifier.classify("摘  要") == ParaRole.ABSTRACT_TITLE_CN

    def test_abstract_cn_no_space(self, classifier):
        assert classifier.classify("摘要") == ParaRole.ABSTRACT_TITLE_CN

    def test_abstract_en(self, classifier):
        assert classifier.classify("ABSTRACT") == ParaRole.ABSTRACT_TITLE_EN

    def test_keywords_cn(self, classifier):
        assert classifier.classify("关键词：深度学习") == ParaRole.ABSTRACT_KEYWORDS_CN

    def test_keywords_cn_colon(self, classifier):
        assert classifier.classify("关键词:深度学习") == ParaRole.ABSTRACT_KEYWORDS_CN

    def test_keywords_en(self, classifier):
        assert classifier.classify("Key words: deep learning") == ParaRole.ABSTRACT_KEYWORDS_EN

    def test_keywords_en_singular(self, classifier):
        assert classifier.classify("Key word: deep learning") == ParaRole.ABSTRACT_KEYWORDS_EN


class TestReferences:
    def test_ref_title(self, classifier):
        assert classifier.classify("参考文献") == ParaRole.REF_TITLE

    def test_ref_entry(self, classifier):
        assert classifier.classify("[1] 张三. 论文标题[J]. 期刊, 2024.") == ParaRole.REF_ENTRY

    def test_ref_entry_number(self, classifier):
        assert classifier.classify("[12] 李四. 书名[M]. 出版社, 2023.") == ParaRole.REF_ENTRY


class TestFiguresAndTables:
    def test_figure_caption(self, classifier):
        assert classifier.classify("图1.1 系统架构图") == ParaRole.FIGURE_CAPTION

    def test_table_caption(self, classifier):
        assert classifier.classify("表1.1 实验结果") == ParaRole.TABLE_CAPTION


class TestMisc:
    def test_toc_title(self, classifier):
        assert classifier.classify("目  录") == ParaRole.TOC_TITLE

    def test_toc_title_no_space(self, classifier):
        assert classifier.classify("目录") == ParaRole.TOC_TITLE

    def test_appendix(self, classifier):
        assert classifier.classify("附  录") == ParaRole.APPENDIX_TITLE

    def test_acknowledgments(self, classifier):
        assert classifier.classify("致  谢") == ParaRole.ACKNOWLEDGMENTS_TITLE

    def test_cover_field(self, classifier):
        assert classifier.classify("学号 2020001") == ParaRole.COVER_FIELD

    def test_equation(self, classifier):
        assert classifier.classify("(1.1)") == ParaRole.EQUATION

    def test_long_text_is_body(self, classifier):
        text = "这是一段很长的正文内容，用于测试分类器是否能正确识别正文段落。"
        assert classifier.classify(text) == ParaRole.BODY

    def test_short_unknown(self, classifier):
        assert classifier.classify("短文本") == ParaRole.UNKNOWN

    def test_empty_text(self, classifier):
        assert classifier.classify("") == ParaRole.UNKNOWN

    def test_whitespace_only(self, classifier):
        assert classifier.classify("   ") == ParaRole.UNKNOWN


class TestCache:
    def test_cache_hit(self, classifier):
        r1 = classifier.classify("第一章 绪论")
        r2 = classifier.classify("第一章 绪论")
        assert r1 == r2 == ParaRole.CHAPTER_HEADING
        assert ("第一章 绪论", "") in classifier._cache

    def test_different_style_different_cache(self, classifier):
        r1 = classifier.classify("目录", "")
        r2 = classifier.classify("目录", "TOC Heading")
        assert r1 == ParaRole.TOC_TITLE
        assert r2 == ParaRole.TOC_TITLE
        assert len(classifier._cache) == 2
