from thesis_formatter.formatters.base import Formatter, register

@register
class ReferencesFormatter(Formatter):
    config_key = "references"

    def extract(self, document) -> dict:
        return {
            "title": {
                "font": {"east_asian": "黑体"},
                "size": "16pt", "bold": True, "alignment": "center",
            },
            "entry": {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": "10.5pt", "hanging_indent": "2chars",
                "line_spacing": "16pt",
            },
            "citation": {"format": "%n", "bracket": "square", "superscript": True},
        }

    def apply(self, document, config: dict) -> None:
        pass
