---
title: TikTok Creator Data Analysis
type: docker
sdk: docker
app_port: 7860
---

# TikTok Creator Data Analysis

Free Hugging Face Spaces deployment package.

Environment variables recommended in Space Settings:

- APP_MODE=analysis
- ALLOW_ANALYSIS_WITHOUT_OLLAMA=1
- ADMIN_TOKEN=your-private-admin-token
- PORT=7860

Notes:

- This cloud package only includes the data analysis dashboard.
- Local Chrome/KYT-first collection is intentionally disabled in cloud mode.
- If Ollama is not reachable from the cloud, the dashboard still works with rule-based metrics.
- Historical reports are stored inside the Space container. Free Spaces may reset storage when rebuilt/restarted, so export important reports if needed.
