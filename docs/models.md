# Which model?

Midad works with any model your model server can run. The editing commands are part of Midad, so a
model does **not** need "tool calling" support. What differs between models is how reliably they
follow a request and how fast they answer on your PC.

## Short answer

| Your PC | Model | Download | In Ollama |
|---|---|---|---|
| 8–16 GB RAM, no graphics card | **gemma3:4b** | 3.3 GB | `ollama pull gemma3:4b` |
| 24 GB+ RAM, or a graphics card with 8 GB+ | gemma3:12b (larger, not measured here) | 8.1 GB | `ollama pull gemma3:12b` |
| Under 8 GB RAM | gemma3:1b (chat and rewriting; unreliable for edits) | 0.8 GB | `ollama pull gemma3:1b` |

*Start menu → Midad - Get an AI model* makes this choice for you from the PC's memory.

Larger models are more reliable at edits, and much slower without a graphics card. Whatever you
choose, keep **Ask me before each change** on, and remember **Ctrl+Z**.

## What was measured

The table below is from `tests/eval`: real requests typed into the real Midad pane, sent through the
real local service to Ollama 0.40.19, with a recording stand-in for Office that shows exactly what each
command would have changed. A scenario passes only if the right change was made to the right place
(or, for questions, the answer is right and nothing was changed).

Machine: 4 CPU cores, 15 GB RAM, **no GPU**. Times are per request on that machine and will be several
times shorter with a graphics card.

<!-- RESULTS -->

Read it this way:

- These are small models (1–4 billion parameters) on purpose: they are what an ordinary office PC can
  run. They handle questions, summaries and single edits well and are weaker on requests with several
  parts and on working out cell ranges.
- One run per scenario. Models are not deterministic: a scenario that passed may fail the next time and
  the other way round. Treat the totals as "roughly how dependable", not as a score.
- A failed scenario usually means a *wrong* edit was proposed (too wide a range, a missing header row),
  not that nothing happened. With confirmation on, you see it on the card before it is applied.

### Thinking models

Some models (qwen3, deepseek-r1 and others) "think" before answering. Midad asks them not to unless
*Deep thinking* is on in Settings, but not every model obeys: `qwen3:4b` on Ollama 0.40 produced
several hundred words of thinking for a one-sentence summary, which took minutes without a graphics
card. That is why it is not the suggested default. With a GPU, thinking models are a good choice.

## Measure your own model

```bash
npm i --no-save playwright && npx playwright install chromium     # once
node tests/eval/run.js --model <name>                              # all scenarios, about 5-15 minutes
node tests/eval/run.js --model <name> --only xl- --verbose         # only the Excel ones, with details
node tests/eval/run.js --model <name> --backend http://127.0.0.1:1234   # LM Studio instead of Ollama
```

Inside Office, *Settings → Run a self-check* does a quick version of this: its last line says whether
the chosen model follows Midad's command format at all.

## Other model servers

Anything that offers an OpenAI-compatible `/v1/chat/completions` works. Midad looks for these on their
default local ports: **Ollama** (11434), **LM Studio** (1234; press *Start Server* in its Developer
tab), **llama.cpp** `llama-server` (8080), **Jan** (1337). Add others in `config.json`
([reference](enterprise.md#configuration-reference-configjson)).

Only Ollama was run against this release. The others use the same interface, but have not been tried
with it.

## Context length

Midad keeps its requests small (*Document context: Small* fits a 4,000-token window). If you raise the
document context to Medium or Large, raise the model server's context length too (in Ollama: Settings,
or the `OLLAMA_CONTEXT_LENGTH` variable), otherwise the beginning of the request is silently dropped.
