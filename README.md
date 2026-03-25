# Token Counter

Count text tokens and embedded images in PDF and PowerPoint files.

## Install

```bash
python3 -m pip install -r requirements.txt
```

Optional for legacy `.ppt` files:

- Install LibreOffice so the script can convert `.ppt` to `.pptx`

## Usage

```bash
python3 count_document_tokens.py deck.pdf slides.pptx
python3 count_document_tokens.py legacy.ppt --json
python3 count_document_tokens.py deck.pdf \
  --claude-model claude-sonnet-4-5 \
  --claude-api-key "$ANTHROPIC_API_KEY" \
  --gemini-model gemini-2.5-pro \
  --gemini-api-key "$GEMINI_API_KEY"
```

## Notes

- OpenAI token counts are exact when `tiktoken` is installed.
- Claude and Gemini are counted only when you pass a model plus API key.
- PDF image counts are based on embedded page images.
- PowerPoint image counts are based on picture occurrences on slides.
- Claude uses Anthropic's `messages/count_tokens` endpoint.
- Gemini uses Google's `models.countTokens` endpoint.
