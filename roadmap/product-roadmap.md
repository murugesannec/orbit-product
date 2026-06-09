# Product Roadmap

## Priorities: P0 = must do, P1 = high value, P2 = future

---

## P0 — Credo Live (Q3 2026, Weeks 1–7)
Credo team owns #1. We support #2 and own delivery.

### Phase 0: Foundation Fixes (Week 1–2)
- [ ] Fix hardcoded `localhost:5000` → `environment.ts` config
- [ ] Decouple Zoho Books from student CRM status (add native MySQL fields)
- [ ] Expose AI content-type selector in Angular (WHATSAPP / EMAIL / CALL_SCRIPT / SMS)
- [ ] Upgrade GPT-3.5-turbo → GPT-4o in aiService.js
- [ ] Add .env validation on API startup
- [ ] Cloud deployment (single provider)

### Phase 1: Close Gaps (Week 3–7)
- [ ] Attendance module (tbl_attendance, daily marking, % reports)
- [ ] Trainer payment automation (per-head calc, batch-completion trigger)
- [ ] Certificate generation (PDF, tbl_certificates, Drive upload, auto-trigger)
- [ ] Audit trail (tbl_audit_logs, middleware hook, admin viewer)

---

## P0 → P1 — Revenue Multipliers (Q4 2026, Weeks 8–14)
This is where Credo becomes a paying customer and we prove the SaaS model.

### Phase 2: WhatsApp + AI Intelligence
- [ ] WhatsApp Business API — one-click send from lead card
- [ ] Payment reminder automation via WhatsApp
- [ ] Batch notifications via WhatsApp (recording ready, class reminder)
- [ ] AI Next Best Action engine (prioritised daily lead list per rep)
- [ ] Revenue forecast dashboard (HOT leads → expected admissions)
- [ ] Sales rep performance analytics
- [ ] ONNX model retraining with real Credo conversion data

---

## P1 — Scale (Q1 2027, Weeks 15–20)
- [ ] Placement Management Module (full pipeline)
- [ ] Self-serve signup + onboarding flow
- [ ] Multi-branch support
- [ ] Referral / partner program
- [ ] Onboard 10 paying institutes

---

## P1 — AI Moat (Q2 2027, Weeks 21–28)
- [ ] Call Intelligence — Whisper STT + GPT-4o coaching (Python FastAPI microservice)
- [ ] AI coaching cards per sales call
- [ ] Manager dashboard — rep performance vs. AI recommendations
- [ ] Cross-customer model improvements
- [ ] API marketplace for integrations
- [ ] Series A preparation

---

## Future (Post Series A)
- Mobile app (Android-first for sales reps)
- Southeast Asia expansion
- C-Orbit AI orchestration layer (generic platform)
- Compliance AI vertical
