# Ask's brain: Gemini planner and learning file

Ask first tries MeeBI's built-in reader. When that reader can't follow a request, is unsure of its answer, gives an answer that leaves out a column the request named, or the request has several steps ("do this, then that, then rename it"), Ask hands the request to the brain:

1. **Memory.** The request is matched against what MeeBI has learned: this device's entries, the shared learning file (`src/learning/ask-corpus.json`), and the entries on the open learning pull request (fetched from `GET /api/learn`). A hit costs no Gemini call. On a miss, the three learned plans closest to the request are shown to the planner as worked examples, so it learns from what MeeBI already got right.
2. **Gemini.** On a miss, the app posts the request and the **table and column headings with their types** to `/api/plan`. No cell values, samples or counts are sent. The server strips anything else a client sends before it builds the prompt. Gemini answers with a JSON plan (charts, a dashboard page, heat maps, renames, measures, plain questions).
3. **Questions: blanks filled on the device.** For a question, Gemini never gets a number. It writes the sentence with blanks (`{f1.top} has the highest average profit, at {f1.topValue}`) and lists the figures it needs by column name (`average of Profit by Region`). MeeBI works each figure out from the data on this device and fills the blanks. Words Gemini used for values ("women") are matched on the device to what the data holds ("Female").
4. **Sheet edits by MeeBI.** Cleaning, sorting, filtering, deleting rows, removing duplicates, formatting and new columns come back as plain commands ("delete rows where Qty is empty") that MeeBI's own Macros engine runs, one undo step each.
5. **MeeBI checks the plan first** (`src/engine/brain/verify.ts`). Before anything is carried out, the plan is read against the request: every column the request names must be used, a chart type the request asks for (pie, line, heat map, scatter...) must be the one made, "average" must be an average, every part of a request with several parts needs a step, renames and sheet edits that were asked for must be there, and an answer's sentence may not state a number or name itself (every one must be a blank MeeBI fills). A plan that fails is sent back to the planner once with the reasons, and the better of the two is kept. A plan that still fails is never shown as a final answer: it opens with "Please check this one", its checks list the reason, and a plan that would change the data (sheet edits, renames, measures) is not run at all. Remembered plans are checked the same way, and only plans that passed every check are learned.
6. **Build and check.** MeeBI's own engine carries the plan out step by step and checks every visual a second way (the groups must add up to the total worked out without the split). Renames are read back from the model to confirm they took. The answer shows what passed, what failed and what was not checked.
7. **Learn.** A plan that fitted the data cleanly is stored as a pattern. Column names become slots (`make {c1} chart by {c2}`) and words the person chose become value slots (`rename table to {v1}`), so the entry also serves the same kind of request on other data. The entry is queued and posted to `/api/learn` in the background.

**Offline**, on the website Ask uses its built-in understanding only, and says so once a visit in a short note.

## Offline Q&A in the desktop app

The Windows app has its own planner built in: llama.cpp is compiled into `MeeBI.exe` (Rust crate `llama-cpp-2`, see `src-tauri/src/ai.rs`), so there is no second program or background service. It reads the same headings-only prompt as Gemini and can only write JSON (a grammar forces it), so the rest of the brain works unchanged. In the app, Ask tries: memory, then the offline model, then the built-in reader.

- **Model:** Qwen3 4B, 4-bit (`Qwen3-4B-Q4_K_M.gguf`, about 2.5 GB, Apache 2.0), answering as MeeBI AI: careful, literal, one step per part, never inventing a number. It is downloaded once into `%LOCALAPPDATA%\com.meeket.meebi\ai`, resumed if interrupted, checked against its SHA-256, and removed on uninstall. Licences are in `src-tauri/THIRD-PARTY-NOTICES.txt`, which ships with the app.
- **Installer choice:** after installing, the installer asks once: set it up **now** (MeeBI shows a progress window the first time it opens, which can be sent to the background) or **later** (MeeBI downloads it quietly a minute after it starts). A silent install picks later. The answer is kept in `ai-setup` next to `MeeBI.exe`, so updates don't ask again.
- **Hardware:** runs on the CPU with 8 GB of memory; the first request loads the model (a few seconds), later ones reuse it.
- Until it is ready, Ask uses the built-in reader and says so once.

When nothing sensible can be built, the planner returns one short question, and Ask shows it as the answer so the person can reply. The person never talks to Gemini directly, and there is no switch to turn it on or off.

## Training

`npm run train:ask` rebuilds the seed entries of the learning file from the worked cases in `scripts/train-ask.ts` (about 35 requests: every chart type, questions, counts, averages, filters, sheet edits, renames, several steps). Each case must pass the plan check and come back out of memory unchanged, or the script stops. Entries learned from people are kept.

`npm run train:ask -- --jsonl training/meebi-planner.jsonl` also writes fine-tuning data for the offline model: each learned entry filled into several made-up outlines, in the exact prompt the app sends, with MeeBI AI's persona as the system message and the checked plan as the answer. Only examples that pass the check are written. To tune the model:

1. Train a LoRA adapter for `Qwen/Qwen3-4B` on the JSONL file (chat format; Unsloth, LLaMA-Factory or Axolotl all read it). This needs a GPU; a free Colab T4 is enough for a few thousand examples.
2. Convert it with llama.cpp: `python convert_lora_to_gguf.py <adapter folder> --base Qwen/Qwen3-4B --outfile meebi-planner-lora.gguf`.
3. Put `meebi-planner-lora.gguf` in `%LOCALAPPDATA%\com.meeket.meebi\ai` next to the model. The app loads it the next time it starts, and plans the same way without it.

Tuning is worth doing once the learning file holds a few hundred entries from real use; until then the worked examples in each prompt and the plan check do most of the work.

## The learning pull request

`/api/learn` adds new entries to `src/learning/ask-corpus.json` on one branch (`learning/ask-corpus`) and keeps one pull request open from it to `main`. Every user on every device adds to the same PR. Entries hold the request pattern, the plan and the column headings it needs, never data values. Review the PR before merging. Once it's merged, the entries ship in every build.

Over time this file becomes the training set for a model of your own: every entry is a request (`pattern`) paired with the structured plan that carried it out (`plan`).

## Server settings (Vercel → Project → Settings → Environment Variables)

| Variable | Needed for | Notes |
| --- | --- | --- |
| `GEMINI_API_KEY` | `/api/plan`, `/api/understand` | Server only. Never put it in client code or commit it. |
| `GEMINI_MODEL` | optional | Tried first, before `gemini-flash-latest`, `gemini-flash-lite-latest`, `gemini-2.5-flash`, `gemini-2.5-flash-lite`. A busy, retired or used-up model moves on to the next. |
| `LEARN_SHARING` | `/api/learn` | Must be `on` for the server to store or serve any shared learning. **Off by default** (QA hold): without it, GET returns no entries and POST stores nothing. Even when on, only records made of approved template fields (template words and `{cN}`/`{vN}` slots; see `shareableEntry` in `src/engine/brain/learn.ts`) are stored or served; a record still holding an email, a name or an account number is dropped. |
| `VITE_SHARED_LEARNING` | build | Must be `on` at build time for the app to fetch or send shared learning. Off by default; Ask still learns on each device. |
| `LEARN_GITHUB_TOKEN` | `/api/learn` | Fine-grained token for the repository with **Contents: read and write** and **Pull requests: read and write**. Without it, nothing is shared, and Ask still learns on each device. |
| `LEARN_GITHUB_REPO` | optional | Default `Meeketank/MeeBI`. |
| `LEARN_BRANCH` / `LEARN_BASE` | optional | Defaults `learning/ask-corpus` and `main`. |
| `UPSTASH_REDIS_REST_URL` / `UPSTASH_REDIS_REST_TOKEN` | optional | Shared rate limits across server instances (same as `/api/understand`). If the store fails, lower per-instance limits apply instead. |
| `ASSIST_FALLBACK_DAILY_CAP` | optional | Requests a day per server instance while the store can't be used (default 200). `0` pauses the helper instead. |

## Files

- `src/engine/brain/plan.ts`: the plan format, the headings-only outline, plan validation.
- `src/engine/brain/prompt.ts`: the prompt Gemini gets and how its reply is read.
- `src/engine/brain/learn.ts`: patterns, slots, lookup, entry validation, and the closest learned plans for a prompt.
- `src/engine/brain/verify.ts`: MeeBI's check of a plan against the request.
- `scripts/train-ask.ts`: the checked seed cases and the fine-tuning export.
- `src/store/brain.ts`: in the app: when to use the brain, memory, calling `/api/plan`, carrying out and checking a plan.
- `api/plan.ts`, `api/learn.ts`: the server side.
- `src/learning/ask-corpus.json`: the learning file (seeded with examples).
