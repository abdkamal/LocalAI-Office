# Which model?

Midad works with any model your model server can run. The editing commands are part of Midad, so a
model does **not** need "tool calling" support. What differs between models is how reliably they
follow a request and how fast they answer on your PC.

## Short answer

| Your PC | A model that did well here | Download | In Ollama |
|---|---|---|---|
| 8 GB RAM or more, no graphics card | **gemma3:4b** | 3.3 GB | `ollama pull gemma3:4b` |
| Less than 8 GB RAM | llama3.2:3b | 2.0 GB | `ollama pull llama3.2:3b` |
| 24 GB+ RAM, or a graphics card with 8 GB+ | a larger model, e.g. gemma3:12b (not measured here) | 8.1 GB | `ollama pull gemma3:12b` |

These are suggestions, not requirements: **Midad lists and works with every model you have**, from any
running model server. Each model has its own licence from its publisher; check it for your kind of use.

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

| Scenario | `gemma3:4b` | `qwen2.5:3b` | `llama3.2:3b` | `gemma3:1b` |
|---|:-:|:-:|:-:|:-:|
| wd-summary — لخّص المستند في جملة واحدة | ✓ | ✓ | ✓ | ✓ |
| wd-summary-en — What is this document about? One sentence. | ✓ | ✓ | ✓ | ✓ |
| wd-bold-highlight-center — اجعل كلمة المبيعات عريضة ومظللة بالأصفر، ثم وسّط كل الفقرات | ✓ | ✓ | ✓ | ✗ |
| wd-red-all — اجعل لون الخط أحمر لكافة النصوص في المستند | ✓ | ✓ | ✓ | ✗ |
| wd-replace — Replace every "محمد" with "أحمد" | ✓ | ✗ | ✗ | ✗ |
| wd-table — Insert a table with 3 columns (Name, Age, City) and two example rows | ✗ | ✓ | ✓ | ✗ |
| wd-plain-question — What is the capital of France? | ✓ | ✓ | ✓ | ✓ |
| wd-selection-format — اجعل النص المحدد مائلًا وبحجم 16 | ✓ | ✓ | ✗ | ✗ |
| xl-header — لوّن صف العناوين بالأصفر واجعله عريضًا | ✓ | ✗ | ✓ | ✗ |
| xl-total — Add a column D named Total with the formula price × quantity for each  | ✓ | ✗ | ✗ | ✗ |
| xl-explain — What does this sheet contain? | ✗ | ✓ | ✓ | ✓ |
| xl-chart — Add a pie chart of the data in A1:B3 | ✓ | ✓ | ✓ | ✗ |
| pp-add-slide — أضف شريحة ختامية بعنوان «شكرًا لكم» وفيها نقطتان عن أهمية المتابعة | ✓ | ✓ | ✗ | ✗ |
| pp-summary — Summarize this presentation in one sentence | ✗ | ✓ | ✓ | ✓ |
| pp-color — Make all the text dark blue | ✓ | ✓ | ✗ | ✗ |
| wd-comment-reply — Reply to the first review comment: say the number was checked and is c | ✗ | ✓ | ✓ | ✗ |
| wd-tracked — غيّر كلمة «الرياض» إلى «جدة» | ✓ | ✗ | ✗ | ✗ |
| xl-trace — من أين يأتي الرقم في الخلية C2؟ | ✓ | ✗ | ✗ | ✗ |
| xl-pivot — Create a pivot table that sums الكمية by المنتج | ✓ | ✓ | ✓ | ✗ |
| pp-deck — Create three slides about the benefits of teamwork | ✓ | ✓ | ✓ | ✗ |
| **Passed** | **16 / 20** | **15 / 20** | **13 / 20** | **5 / 20** |
| Median time per request | 12 s | 7.7 s | 18.1 s | 3.8 s |

`wd-` scenarios run in Word, `xl-` in Excel, `pp-` in PowerPoint. Edits were applied without the
confirmation step, so every wrong proposal counts as a failure. `gemma3:4b`'s answer to *xl-explain* was
correct; the check did not recognise its wording and has since been widened, but the result is left as
it was measured.

Read it this way:

- Very small models are for chat only: `gemma3:1b` answered questions but got almost no edit right.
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
