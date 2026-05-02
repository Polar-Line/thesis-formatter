from thesis_formatter.formatters.base import Formatter, register

@register
class EquationsFormatter(Formatter):
    config_key = "equations"

    def extract(self, document) -> dict:
        return {
            "font": {"western": "Times New Roman"},
            "size": "12pt",
            "numbering": "(%1.%2)",
            "numbering_position": "right",
        }

    def apply(self, document, config: dict) -> None:
        pass
