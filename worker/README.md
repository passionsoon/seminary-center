# 논산 신학부 운영센터 — Cloudflare Worker

Cloudflare Workers Builds가 이 폴더(worker/)를 `npx wrangler deploy`로 배포합니다.
데이터는 Durable Object(Core)에 저장되고, 매일 밤 구글 시트로 백업됩니다.
