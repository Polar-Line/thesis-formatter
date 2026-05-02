from thesis_formatter.formatters.base import Formatter, register

@register
class AbstractFormatter(Formatter):
    config_key = "abstract"

    def extract(self, document) -> dict:
        return {
            "chinese": {
                "title": {"font": {"east_asian": "黑体"}, "size": "18pt", "bold": True, "alignment": "center"},
                "content": {"font": {"east_asian": "宋体"}, "size": "12pt", "line_spacing": "20pt"},
                "keywords": {"label": "关键词：", "label_bold": True, "size": "12pt"},
            },
            "english": {
                "title": {"font": {"western": "Arial"}, "size": "16pt", "bold": True, "alignment": "center"},
                "content": {"font": {"western": "Times New Roman"}, "size": "12pt", "line_spacing": "20pt"},
                "keywords": {"label": "Key words: ", "label_bold": True, "size": "12pt"},
            },
        }

    def apply(self, document, config: dict) -> None:
        pass  # Abstract styles handled by headings + body formatters
