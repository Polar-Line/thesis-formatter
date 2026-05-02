from thesis_formatter.formatters.base import Formatter, register

@register
class MiscFormatter(Formatter):
    config_key = "misc"

    def extract(self, document) -> dict:
        return {
            "appendix": self._heading_template(),
            "acknowledgments": self._heading_template(),
            "achievements": self._heading_template(),
        }

    def _heading_template(self) -> dict:
        return {
            "title": {
                "font": {"east_asian": "黑体"},
                "size": "16pt", "bold": True, "alignment": "center",
                "spacing": {"before": "18pt", "after": "18pt", "line": "1.5"},
            },
            "content": {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": "12pt",
            },
        }

    def apply(self, document, config: dict) -> None:
        pass
