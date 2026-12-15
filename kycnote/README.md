# kycnote

Openclaw skill that produces a KYC (Know Your Client) File Note for Brightday / Bright Bay Australia.

## What it does

Given a client's Excel fact finder and phone call recording, produces a two-section Word document (.docx):

- **Section 1 — Paraplanning Request & Client Goals**: Risk profile, investment model, insurance instruction, goal summaries, and the six standardised risk profile Q&As — written for the paraplanning team.
- **Section 2 — File Note (Meeting Record)**: Narrative account of the adviser meeting with scope discussion, client goals, insurance, risk profile conversation, super product discussion, estate planning, and fees — written as a formal meeting record.

## Trigger phrases

- `run kycnote on [client name]`
- `do the KYC for [name]`
- `write up the call`
- `prepare the file note`
- `KYC file note for [name]`

When triggered with a client name, the skill automatically searches OneDrive for the fact finder and prompts for the matching call recording.

## Output

Saves to: `OneDrive\Desktop\GBX\Claude Outputs\Brightly\Skills\kycnote\[Client Name] KYC File Note.docx`

## File structure

```
kycnote/
├── SKILL.md                     — Skill instructions loaded by openclaw
├── requirements.txt             — Python dependencies
├── README.md                    — This file
├── scripts/
│   ├── build_kyc.py             — Generates the .docx from a content JSON
│   └── extract_fact_finder.py   — Extracts structured data from the Excel fact finder
└── evals/
    └── evals.json               — Test cases (Jordan Ingram, Emery Ellery)
```

## Dependencies

- `python-docx` — Word document generation
- `openai-whisper` — Audio transcription
- `ffmpeg` — Required by Whisper (install via winget: `winget install Gyan.FFmpeg`)

## Pipeline

This skill feeds into **soatool** — the generated KYC file note is consumed by soatool to produce the Statement of Advice (SOA).

## Firm context

- Adviser: Thomas Strmecki
- Firm: Brightday / Bright Bay Australia
- Licensee: Banyan Securities
- Platform: DASH
- Models: Pearl Plus (High Growth), Pearl Lite (Balanced)
