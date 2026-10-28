# MeeBI self-hosted inference

This deploys **model inference only**. It does not run inside Vercel Functions or GitHub Actions. Users of MeeBI open the normal Vercel website; model files stay on your GPU host.

## Deploy

1. Provision a GPU host with a supported NVIDIA GPU, CUDA driver and Docker GPU Container Toolkit. Size memory for your model and concurrency; a model's advertised parameter count is not its total runtime VRAM requirement.
2. Copy `.env.example` to `.env` and generate a strong `VLLM_API_KEY`. Never commit this file. Check the selected model's license and resource requirements.
3. Run `docker compose --env-file .env up -d` in this directory. The server listens on **127.0.0.1:8000 only**.
4. Put a properly configured **HTTPS reverse proxy** in front of it. Publish only `/v1/chat/completions` to MeeBI and block everything else. Enforce network allowlisting where possible, log redacted requests, restrict size/rate, and protect the model from public use. The vLLM API key **does not protect every possible server endpoint**; do not expose raw port 8000.
5. Set server-side Vercel variables: `MEEBI_AI_ENDPOINT=https://your-model.example/v1/chat/completions`, `MEEBI_AI_MODEL=Qwen/Qwen3-8B`, and `MEEBI_AI_TOKEN=<same model API key>`.
6. Run `node inference/smoke-test.mjs` from an operator machine with `AI_SMOKE_*` variables. Run a real workbook exercise through the Ask UI before enabling access for users.

No provider inference API is required, but GPU hosting **costs money**. No keys may be placed in `VITE_*` variables or frontend bundles.

The sample default is [Qwen3-8B](https://huggingface.co/Qwen/Qwen3-8B), served by [vLLM](https://docs.vllm.ai/). A model in this class is **not** ChatGPT-equivalent; test accuracy before deployment. If you use a model with separate thinking mode, configure non-thinking structured output as in the compose file. The model server has no access to workbook files and cannot edit data directly.

## Security and production readiness

The Vercel AI routes have no application user identity yet. Merely checking a browser Origin header is not authentication and is not a distributed rate limiter. Do not enable public paid GPU inference until the deployment has user authentication, authorization, per-user distributed quotas, WAF / DoS protections, telemetry and an incident response plan. The default AI feature should stay disabled until those controls exist.

Query observations may contain **real group labels and numbers** (including sensitive values) sent to inference for follow-up reasoning. Display explicit consent before enabling. Do not claim that the online engine sends only schema metadata.

This example is an infrastructure recipe, **not an already deployed server**.
