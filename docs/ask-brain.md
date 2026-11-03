# Ask's brain: Gemini planner and learning file

Ask first tries MeeBI's built-in reader. When that reader can't follow a request, is unsure of its answer, gives an answer that leaves out a column the request named, or the request has several steps ("do this, then that, then rename it"), Ask hands the request to the brain:

1. **Memory.** The request is matched against what MeeBI has learned: this device's entries, the shared learning file (`src/learning/ask-corpus.json`), and the entries on the open learning pull request (fetched from `GET /api/learn`). A hit costs no Gemini call.
2. **Gemini.** On a miss, the app posts the request and the **table and column headings with their types** to `/api/plan`. No cell values, samples or counts are sent. The server strips anything else a client sends before it builds the prompt. Gemini answers with a JSON plan (charts, a dashboard page, heat maps, renames, measures, plain questions).
3. **Questions: blanks filled on the device.** For a question, Gemini never gets a number. It writes the sentence with blanks (`{f1.top} has the highest average profit, at {f1.topValue}`) and lists the figures it needs by column name (`average of Profit by Region`). MeeBI works each figure out from the data on this device and fills the blanks. Words Gemini used for values ("women") are matched on the device to what the data holds ("Female").
4. **Sheet edits by MeeBI.** Cleaning, sorting, filtering, deleting rows, removing duplicates, formatting and new columns come back as plain commands ("delete rows where Qty is empty") that MeeBI's own Macros engine runs, one undo step each.
5. **Build and check.** MeeBI's own engine carries the plan out step by step and checks every visual a second way (the groups must add up to the total worked out without the split). Renames are read back from the model to confirm they took. The answer shows what passed, what failed and what was not checked.
6. **Learn.** A plan that fitted the data cleanly is stored as a pattern. Column names become slots (`make {c1} chart by {c2}`) and words the person chose become value slots (`rename table to {v1}`), so the entry also serves the same kind of request on other data. The entry is queued and posted to `/api/learn` in the background.

**Offline**, on the website Ask uses its built-in understanding only, and says so once a visit in a short note.

## Offline Q&A in the desktop app

The Windows app has its own planner built in: llama.cpp is compiled into `MeeBI.exe` (Rust crate `llama-cpp-2`, see `src-tauri/src/ai.rs`), so there is no second program or background service. It reads the same headings-only prompt as Gemini and can only write JSON (a grammar forces it), so the rest of the brain works unchanged. In the app, Ask tries: memory, then the offline model, then the built-in reader.

- **Model:** Qwen3 4B, 4-bit (`Qwen3-4B-Q4_K_M.gguf`, about 2.5 GB, Apache 2.0). It is downloaded once into `%LOCALAPPDATA%\com.meeket.meebi\ai`, resumed if interrupted, checked against its SHA-256, and removed on uninstall. Licences are in `src-tauri/THIRD-PARTY-NOTICES.txt`, which ships with the app.
- **Installer choice:** after installing, the installer asks once: set it up **now** (MeeBI shows a progress window the first time it opens, which can be sent to the background) or **later** (MeeBI downloads it quietly a minute after it starts). A silent install picks later. The answer is kept in `ai-setup` next to `MeeBI.exe`, so updates don't ask again.
- **Hardware:** runs on the CPU with 8 GB of memory; the first request loads the model (a few seconds), later ones reuse it.
- Until it is ready, Ask uses the built-in reader and says so once.

When nothing sensible can be built, the planner returns one short question, and Ask shows it as the answer so the person can reply. The person never talks to Gemini directly, and there is no switch to turn it on or off.

## The learning pull request

`/api/learn` adds new entries to `src/learning/ask-corpus.json` on one branch (`learning/ask-corpus`) and keeps one pull request open from it to `main`. Every user on every device adds to the same PR. Entries hold the request pattern, the plan and the column headings it needs, never data values. Review the PR before merging. Once it's merged, the entries ship in every build.

Over time this file becomes the training set for a model of your own: every entry is a request (`pattern`) paired with the structured plan that carried it out (`plan`).

## Server settings (Vercel → Project → Settings → Environment Variables)

| Variable | Needed for | Notes |
| --- | --- | --- |
| `GEMINI_API_KEY` | `/api/plan`, `/api/understand` | Server only. Never put it in client code or commit it. |
| `GEMINI_MODEL` | optional | Tried first, before `gemini-flash-latest`, `gemini-flash-lite-latest`, `gemini-2.5-flash`, `gemini-2.5-flash-lite`. A busy, retired or used-up model moves on to the next. |
| `LEARN_GITHUB_TOKEN` | `/api/learn` | Fine-grained token for the repository with **Contents: read and write** and **Pull requests: read and write**. Without it, nothing is shared, and Ask still learns on each device. |
| `LEARN_GITHUB_REPO` | optional | Default `Meeketank/MeeBI`. |
| `LEARN_BRANCH` / `LEARN_BASE` | optional | Defaults `learning/ask-corpus` and `main`. |
| `UPSTASH_REDIS_REST_URL` / `UPSTASH_REDIS_REST_TOKEN` | optional | Shared rate limits across server instances (same as `/api/understand`). |

## Files

- `src/engine/brain/plan.ts`: the plan format, the headings-only outline, plan validation.
- `src/engine/brain/prompt.ts`: the prompt Gemini gets and how its reply is read.
- `src/engine/brain/learn.ts`: patterns, slots, lookup and entry validation.
- `src/store/brain.ts`: in the app: when to use the brain, memory, calling `/api/plan`, carrying out and checking a plan.
- `api/plan.ts`, `api/learn.ts`: the server side.
- `src/learning/ask-corpus.json`: the learning file (seeded with examples).
