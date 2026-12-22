"""The team's own rules, read from guideline.toml."""
import re
import tomllib
from pathlib import Path

from .plan import PATTERNS, PlanError

DEFAULT = Path(__file__).resolve().parents[2] / "guideline.toml"
SHAPE = {"labels": {"client": str, "supplier": str, "person": str, "company": str},
         "remove": {"contact_data": list, "speaker_notes": str, "hidden_content": str},
         "keep": {"words": list},
         "review": {"sensitive_figures": list, "telling_words": list, "unfinished": list, "checklist": list}}


class Guideline:
    def __init__(self, text, source="guideline.toml"):
        try:
            data = tomllib.loads(text)
        except tomllib.TOMLDecodeError as err:
            raise PlanError(f"{source} has a typing mistake: {err}") from err
        base = tomllib.loads(DEFAULT.read_text(encoding="utf-8"))
        for part in data:
            if part != "always_replace" and part not in SHAPE:
                raise PlanError(f"{source}: unknown section [{part}]")
        for part, keys in SHAPE.items():
            given = data.get(part, {})
            for key, value in given.items():
                if key not in keys:
                    raise PlanError(f"{source}: unknown setting {key} in [{part}]")
                if not isinstance(value, keys[key]) or (keys[key] is list and not all(isinstance(v, str) for v in value)):
                    raise PlanError(f"{source}: {key} in [{part}] must be {'a list of texts' if keys[key] is list else 'a text'}")
            setattr(self, part, {**base[part], **given})
        self.always_replace = data.get("always_replace", [])
        for rule in self.always_replace:
            if not isinstance(rule, dict) or set(rule) != {"find", "replace"}:
                raise PlanError(f"{source}: every always_replace block needs find and replace")
        if self.remove["speaker_notes"] not in ("clean", "remove"):
            raise PlanError(f'{source}: speaker_notes must be "clean" or "remove"')
        if self.remove["hidden_content"] not in ("report", "stop"):
            raise PlanError(f'{source}: hidden_content must be "report" or "stop"')
        wrong = set(self.remove["contact_data"]) - set(PATTERNS)
        if wrong:
            raise PlanError(f"{source}: unknown contact data {', '.join(sorted(wrong))}. Choose from {', '.join(PATTERNS)}")
        self.kept = {w.casefold() for w in self.keep["words"]}
        self.text = text

    @classmethod
    def load(cls, path):
        return cls(Path(path).read_text(encoding="utf-8"), Path(path).name)

    def apply(self, plan):
        """The plan of one project plus the rules that hold for all projects."""
        for item in plan.get("names", []):
            for form in item.get("forms", []) + item.get("exact_case", []):
                if form.casefold() in self.kept:
                    raise PlanError(f'"{form}" is in the plan, but the guideline says to keep it. Change one of them.')
        own = {h["find"].casefold() for h in plan.get("hints", [])}
        return {"speaker_notes": self.remove["speaker_notes"], "patterns": self.remove["contact_data"], **plan,
                "hints": plan.get("hints", []) + [r for r in self.always_replace if r["find"].casefold() not in own]}

    def words(self, key):
        """Matches any word of a list. Short words only as whole words, longer German ones also with endings."""
        parts = [re.escape(w) + (r"\w*" if len(w) >= 6 and w.isalpha() else "") for w in self.review[key]]
        return re.compile(r"(?<!\w)(?:" + "|".join(parts) + r")(?!\w)", re.I) if parts else re.compile(r"(?!)")
