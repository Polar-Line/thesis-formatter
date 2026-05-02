from thesis_formatter.formatters.base import Formatter, register

@register
class CoverFormatter(Formatter):
    config_key = "cover"

    def extract(self, document) -> dict:
        return {
            "chinese": {
                "logo": True,
                "fields": {"font": {"east_asian": "黑体"}, "size": "14pt", "bold": True},
                "title": {"font": {"east_asian": "黑体"}, "size": "22pt", "bold": True, "alignment": "center"},
            },
            "english": {
                "fields": {"font": {"western": "Times New Roman"}, "size": "14pt"},
                "title_font": {"western": "Times New Roman"},
                "title_size": "16pt",
            },
        }

    def apply(self, document, config: dict) -> None:
        pass  # Cover formatting is inline + section-level, handled by other formatters
