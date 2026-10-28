# MeeBI AI Engine: server-side model planner (initial implementation)

This branch adds an optional online language-model planning service that integrates with MeeBI's existing **validated task-plan executor**. It does not create or train an LLM, and does not claim ChatGPT-equivalent performance.

## Deployment

1. Deploy MeeBI to Vercel as usual.
2. Operate or provision an HTTPS, OpenAI-compatible `/v1/chat/completions` inference endpoint separately (for example vLLM on GPU infrastructure). Standard Vercel Functions do not provide dedicated GPU inference.
3. Configure these **server-only** Vercel environment variables:
   - `MEEBI_AI_ENDPOINT`: full HTTPS URL for the chat-completions endpoint, e.g. `https://your-model-host.example/v1/chat/completions`
   - `MEEBI_AI_MODEL`: the model identifier offered by that inference service.
   - `MEEBI_AI_TOKEN`: optional bearer credential, **never** expose to Vite or client-side variables.
4. Redeploy. Open **Ask about your data → Local task planner → Understand with online AI**.
5. Review the plan and approve **Apply**. Generated instructions cannot directly execute code.

Without these variables the planner reports that online inference is unconfigured and the existing deterministic interpreter remains available.

## Threat model and privacy

- The online planner transmits the user's natural-language request, metadata (table/column/measure names, formulas, relationships), and optional conversation history. **Never the rows or binary file bytes.**
- Names, measures, user requests, and history can themselves contain sensitive information. Do not enable the online option without informing users and verifying your inference provider's retention policy.
- Server receives only bounded, sanitized fields; unknown object properties are discarded.
- Model output is parsed as a task-plan JSON object, checked against the exact workbook schema, then checked again in the browser.
- Mutations require a visible preview and explicit **Apply**. Existing task execution verifies workbook identity and schema and supports rollback.
- Never put the inference token in the browser. Use a dedicated endpoint controlled by the operator; configure network restrictions and authentication at the model host.
- The same-origin check reduces casual browser cross-origin abuse; it is **not user authentication or rate limiting**. Before making this endpoint broadly available, add per-user auth, abuse controls, quotas, monitoring, and server-side identity enforcement. Treat the branch as an integration foundation, not a production-secure hosted AI service.
- Prompt injection can be embedded in sheet names or user text. Structured validation mitigates tool misuse but cannot guarantee inference correctness.
- The compiler refuses unknown tools or missing columns; do not automatically relax this validation because a model is convincing.

## Architecture

```text
Ask / Local task planner
  ├── existing deterministic interpreter (offline, no API)
  └── online AI client
       → /api/ai-plan (Vercel Edge)
       → configured HTTPS self-hosted inference
       → model produces JSON plan, not final data
       → validateTaskPlan(schema)
       → client validateTaskPlan(schema)
       → human previews/approves
       → executeTaskPlan (existing MeeBI verified calculation executor)
```

## What remains before a full AI assistant

This is the first deployable model-planner integration. A complete data assistant still needs a properly licensed and benchmarked instruct model, tool-result feedback loops, multi-turn agent orchestration, grounded natural-language explanations of actual results, pagination/retrieval for huge schema, auth/quotas, end-to-end tests on real workbooks, and reliable dedicated inference hosting. Do not measure quality by source-code length alone.

Run `npm run typecheck` and `npm test -- --run src/engine/__tests__/ai-engine.test.ts` before merging. CI must be green; measure accuracy on held-out tasks rather than training phrases.


## Conversational agent integration

The **Ask → Online MeeBI AI** tab now provides a bounded conversational tool loop:

- `api/ai-chat.ts` asks the configured model for structured actions.
- `conversation.ts` validates model requests and blocks arbitrary tools.
- `runtime.ts` executes only validated query/profile actions against the user's existing workbook, then feeds bounded observations back to the model.
- `OnlineAIChat.tsx` stores bounded conversation turns per workbook in current application memory.
- Editing and chart proposals are never automatically applied: users must explicitly approve a validated plan.
- Tool evidence can be inspected separately from the generated prose.

**Important:** This is not a deployed or trained model, and it is not production-ready without inference service setup and authentication. The model may still misunderstand commands or hallucinate conclusions in prose, so answers need independent benchmark verification. The public demo must not enable expensive inference without abuse protections. Persistent user data, full file semantic retrieval, comprehensive tool support and long-horizon agentic reliability are still outside this PR.
