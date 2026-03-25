#!/usr/bin/env python3
"""Count document text tokens and images for PDF and PowerPoint files.

This script extracts text from PDF and PowerPoint files, counts embedded
images, and reports token counts for:

- OpenAI: exact local count when `tiktoken` is installed, otherwise estimated
- Claude: estimated locally
- Gemini: estimated locally

Supported inputs:
- .pdf
- .pptx
- .ppt (converted to .pptx with LibreOffice when available)
"""

from __future__ import annotations

import argparse
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable
from urllib import error, parse, request


class DocumentError(Exception):
    """Raised when a document cannot be processed."""


@dataclass
class DocumentStats:
    path: str
    file_type: str
    characters: int
    words: int
    images: int
    openai_tokens: int
    openai_method: str
    claude_tokens: int | None
    claude_method: str
    gemini_tokens: int | None
    gemini_method: str


@dataclass
class ProviderConfig:
    model: str
    api_key: str
    api_url: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Count tokens and images in PDF and PowerPoint files."
    )
    parser.add_argument(
        "files",
        nargs="+",
        help="Input files (.pdf, .pptx, .ppt)",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Print machine-readable JSON instead of a table.",
    )
    parser.add_argument(
        "--claude-model",
        help="Claude model to use for API token counting.",
    )
    parser.add_argument(
        "--claude-api-key",
        help="Anthropic API key. Defaults to ANTHROPIC_API_KEY.",
    )
    parser.add_argument(
        "--claude-api-url",
        default="https://api.anthropic.com/v1/messages/count_tokens",
        help="Override the Claude token-count endpoint.",
    )
    parser.add_argument(
        "--gemini-model",
        help="Gemini model to use for API token counting.",
    )
    parser.add_argument(
        "--gemini-api-key",
        help="Gemini API key. Defaults to GEMINI_API_KEY or GOOGLE_API_KEY.",
    )
    parser.add_argument(
        "--gemini-api-url",
        default="https://generativelanguage.googleapis.com/v1beta",
        help="Override the Gemini API base URL.",
    )
    return parser.parse_args()


def extract_pdf(path: Path) -> tuple[str, int]:
    try:
        import fitz  # type: ignore
    except ImportError as exc:
        raise DocumentError(
            "Missing dependency `pymupdf`. Install it with "
            "`pip install -r requirements.txt`."
        ) from exc

    try:
        doc = fitz.open(path)
    except Exception as exc:  # pragma: no cover - depends on third-party lib
        raise DocumentError(f"Could not open PDF: {exc}") from exc

    text_parts: list[str] = []
    images = 0

    try:
        for page in doc:
            text_parts.append(page.get_text("text"))
            images += len(page.get_images(full=True))
    finally:
        doc.close()

    return "\n".join(text_parts), images


def convert_ppt_to_pptx(path: Path) -> Path:
    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not libreoffice:
        raise DocumentError(
            "`.ppt` files require LibreOffice for conversion. Install "
            "LibreOffice or convert the file to `.pptx` first."
        )

    temp_dir = Path(tempfile.mkdtemp(prefix="ppt-convert-"))
    cmd = [
        libreoffice,
        "--headless",
        "--convert-to",
        "pptx",
        "--outdir",
        str(temp_dir),
        str(path),
    ]
    result = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        check=False,
    )
    converted = temp_dir / f"{path.stem}.pptx"
    if result.returncode != 0 or not converted.exists():
        stderr = result.stderr.strip() or result.stdout.strip() or "unknown error"
        raise DocumentError(f"LibreOffice conversion failed: {stderr}")
    return converted


def iter_shape_text(shape, group_shape_type) -> Iterable[str]:
    if getattr(shape, "has_text_frame", False) and shape.text:
        yield shape.text

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text:
                    yield cell.text

    if getattr(shape, "shape_type", None) == group_shape_type:
        for child in shape.shapes:
            yield from iter_shape_text(child, group_shape_type)


def count_shape_images(shape, picture_shape_type, group_shape_type) -> int:
    count = 1 if getattr(shape, "shape_type", None) == picture_shape_type else 0
    if getattr(shape, "shape_type", None) == group_shape_type:
        for child in shape.shapes:
            count += count_shape_images(child, picture_shape_type, group_shape_type)
    return count


def extract_pptx(path: Path) -> tuple[str, int]:
    try:
        from pptx import Presentation  # type: ignore
        from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore
    except ImportError as exc:
        raise DocumentError(
            "Missing dependency `python-pptx`. Install it with "
            "`pip install -r requirements.txt`."
        ) from exc

    try:
        presentation = Presentation(path)
    except Exception as exc:  # pragma: no cover - third-party failure path
        raise DocumentError(f"Could not open PowerPoint file: {exc}") from exc

    text_parts: list[str] = []
    images = 0
    for slide in presentation.slides:
        for shape in slide.shapes:
            text_parts.extend(
                iter_shape_text(shape, MSO_SHAPE_TYPE.GROUP)
            )
            images += count_shape_images(
                shape,
                MSO_SHAPE_TYPE.PICTURE,
                MSO_SHAPE_TYPE.GROUP,
            )

        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text:
            text_parts.append(slide.notes_slide.notes_text_frame.text)

    return "\n".join(text_parts), images


def normalize_text(text: str) -> str:
    return "\n".join(line.strip() for line in text.splitlines() if line.strip())


def word_count(text: str) -> int:
    return len(text.split())


def heuristic_tokens(text: str, chars_per_token: float, words_per_token: float) -> int:
    chars = len(text)
    words = word_count(text)
    char_estimate = chars / chars_per_token if chars else 0
    word_estimate = words / words_per_token if words else 0
    estimate = (char_estimate * 0.75) + (word_estimate * 0.25)
    return max(0, math.ceil(estimate))


def post_json(url: str, payload: dict, headers: dict[str, str]) -> dict:
    body = json.dumps(payload).encode("utf-8")
    req = request.Request(
        url,
        data=body,
        headers={**headers, "Content-Type": "application/json"},
        method="POST",
    )
    try:
        with request.urlopen(req) as response:
            charset = response.headers.get_content_charset("utf-8")
            return json.loads(response.read().decode(charset))
    except error.HTTPError as exc:
        details = exc.read().decode("utf-8", errors="replace").strip()
        raise DocumentError(
            f"API request failed ({exc.code}): {details or exc.reason}"
        ) from exc
    except error.URLError as exc:
        raise DocumentError(f"API request failed: {exc.reason}") from exc


def count_claude_tokens_api(text: str, config: ProviderConfig) -> tuple[int, str]:
    payload = {
        "model": config.model,
        "messages": [{"role": "user", "content": text}],
    }
    headers = {
        "X-Api-Key": config.api_key,
        "anthropic-version": "2023-06-01",
    }
    response = post_json(config.api_url, payload, headers)
    tokens = response.get("input_tokens")
    if not isinstance(tokens, int):
        raise DocumentError("Claude API response did not include `input_tokens`.")
    return tokens, f"api estimate ({config.model} via messages/count_tokens)"


def normalize_gemini_model(model: str) -> str:
    return model if model.startswith("models/") else f"models/{model}"


def build_gemini_count_tokens_url(config: ProviderConfig) -> str:
    model = normalize_gemini_model(config.model)
    encoded_model = parse.quote(model, safe="/")
    base_url = config.api_url.rstrip("/")
    return f"{base_url}/{encoded_model}:countTokens?key={parse.quote(config.api_key)}"


def count_gemini_tokens_api(text: str, config: ProviderConfig) -> tuple[int, str]:
    payload = {
        "contents": [
            {
                "role": "user",
                "parts": [{"text": text}],
            }
        ]
    }
    response = post_json(build_gemini_count_tokens_url(config), payload, {})
    tokens = response.get("totalTokens")
    if not isinstance(tokens, int):
        raise DocumentError("Gemini API response did not include `totalTokens`.")
    return tokens, f"api count ({config.model} via models.countTokens)"


def count_openai_tokens(text: str) -> tuple[int, str]:
    try:
        import tiktoken  # type: ignore
    except ImportError:
        return heuristic_tokens(text, chars_per_token=4.0, words_per_token=0.75), (
            "estimated (fallback heuristic)"
        )

    encoding = tiktoken.get_encoding("o200k_base")
    return len(encoding.encode(text)), "exact (tiktoken o200k_base)"


def resolve_provider_configs(
    args: argparse.Namespace,
) -> tuple[ProviderConfig | None, ProviderConfig | None]:
    claude_key = args.claude_api_key or os.getenv("ANTHROPIC_API_KEY")
    gemini_key = (
        args.gemini_api_key
        or os.getenv("GEMINI_API_KEY")
        or os.getenv("GOOGLE_API_KEY")
    )

    if args.claude_model and not claude_key:
        raise DocumentError(
            "Claude API mode requires --claude-api-key or ANTHROPIC_API_KEY."
        )
    if (
        not args.claude_model
        and (
            args.claude_api_key is not None
            or args.claude_api_url
            != "https://api.anthropic.com/v1/messages/count_tokens"
        )
    ):
        raise DocumentError("Claude API mode requires --claude-model.")

    if args.gemini_model and not gemini_key:
        raise DocumentError(
            "Gemini API mode requires --gemini-api-key, GEMINI_API_KEY, "
            "or GOOGLE_API_KEY."
        )
    if (
        not args.gemini_model
        and (
            args.gemini_api_key is not None
            or args.gemini_api_url
            != "https://generativelanguage.googleapis.com/v1beta"
        )
    ):
        raise DocumentError("Gemini API mode requires --gemini-model.")

    claude_config = None
    if args.claude_model and claude_key:
        claude_config = ProviderConfig(
            model=args.claude_model,
            api_key=claude_key,
            api_url=args.claude_api_url,
        )

    gemini_config = None
    if args.gemini_model and gemini_key:
        gemini_config = ProviderConfig(
            model=args.gemini_model,
            api_key=gemini_key,
            api_url=args.gemini_api_url,
        )

    return claude_config, gemini_config


def analyze_file(
    path: Path,
    claude_config: ProviderConfig | None,
    gemini_config: ProviderConfig | None,
) -> DocumentStats:
    if not path.exists():
        raise DocumentError("File does not exist.")

    suffix = path.suffix.lower()
    file_type = suffix.lstrip(".")

    if suffix == ".pdf":
        text, images = extract_pdf(path)
    elif suffix == ".pptx":
        text, images = extract_pptx(path)
    elif suffix == ".ppt":
        converted = convert_ppt_to_pptx(path)
        text, images = extract_pptx(converted)
    else:
        raise DocumentError("Unsupported file type. Use .pdf, .pptx, or .ppt.")

    cleaned_text = normalize_text(text)
    openai_tokens, openai_method = count_openai_tokens(cleaned_text)
    if claude_config:
        claude_tokens, claude_method = count_claude_tokens_api(
            cleaned_text,
            claude_config,
        )
    else:
        claude_tokens, claude_method = None, "not counted (Claude API key/model not provided)"

    if gemini_config:
        gemini_tokens, gemini_method = count_gemini_tokens_api(
            cleaned_text,
            gemini_config,
        )
    else:
        gemini_tokens, gemini_method = None, "not counted (Gemini API key/model not provided)"

    return DocumentStats(
        path=str(path),
        file_type=file_type,
        characters=len(cleaned_text),
        words=word_count(cleaned_text),
        images=images,
        openai_tokens=openai_tokens,
        openai_method=openai_method,
        claude_tokens=claude_tokens,
        claude_method=claude_method,
        gemini_tokens=gemini_tokens,
        gemini_method=gemini_method,
    )


def print_table(stats_list: list[DocumentStats]) -> None:
    for stats in stats_list:
        print(f"File: {stats.path}")
        print(f"Type: {stats.file_type}")
        print(f"Characters: {stats.characters}")
        print(f"Words: {stats.words}")
        print(f"Images: {stats.images}")
        print(f"OpenAI tokens: {stats.openai_tokens} [{stats.openai_method}]")
        claude_value = stats.claude_tokens if stats.claude_tokens is not None else "n/a"
        gemini_value = stats.gemini_tokens if stats.gemini_tokens is not None else "n/a"
        print(f"Claude tokens: {claude_value} [{stats.claude_method}]")
        print(f"Gemini tokens: {gemini_value} [{stats.gemini_method}]")
        print()


def main() -> int:
    args = parse_args()
    stats_list: list[DocumentStats] = []
    failed = False
    try:
        claude_config, gemini_config = resolve_provider_configs(args)
    except DocumentError as exc:
        print(exc, file=sys.stderr)
        return 1

    for file_name in args.files:
        path = Path(file_name).expanduser().resolve()
        try:
            stats_list.append(analyze_file(path, claude_config, gemini_config))
        except DocumentError as exc:
            failed = True
            print(f"{path}: {exc}", file=sys.stderr)

    if args.json:
        print(json.dumps([asdict(stats) for stats in stats_list], indent=2))
    else:
        print_table(stats_list)

    if failed:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
