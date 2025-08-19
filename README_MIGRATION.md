# Migration Pack (Always-On Friendly)

Ky paketim e bën më të lehtë migrimin nga Render në platforma që janë **gjithmonë live**.

## Çfarë përmban
- `Dockerfile` – i përshtatshëm për shumicën e PaaS/Cloud (AWS, Fly.io, DO, etj.).
- `apprunner.yaml` – konfigurim për **AWS App Runner** (stateless).
- `fly.toml` – konfigurim bazë për **Fly.io** (me persistent volumes për SQLite).
- `app_patched.py` – variant i `app.py` që lexon path-in e databazës nga `CLIENTS_DB_PATH`.

> **Këshillë e rëndësishme për të dhënat**: Filesystem-i i shumicës së PaaS është **ephemeral**.
> - Nëse përdor **SQLite**, sigurohu për **volume** (p.sh. Fly.io) ose përdor **ECS Fargate + EFS** në AWS.
> - Zgjidhja më e thjeshtë: kalimi në **DB të menaxhuar** (Neon/Supabase/RDS) me `DATABASE_URL`.

---

## OPSIONI 1 — AWS App Runner (më i thjeshti në AWS; *stateless*)
1. Shto këtë repo në ECR (Docker build & push) ose lidh App Runner direkt me GitHub.
2. App Runner do lexojë `apprunner.yaml` ose përdor komandat e deklaruara.
3. Vendos **Environment variables** në panel (p.sh. `DATABASE_URL` nëse kalon në Postgres).
4. Health check: përdor `GET /` ose `GET /health` që të kthejë 200.

> Në App Runner, **mos u mbështet te SQLite në disk** për ruajtje afatgjatë; përdor **RDS/Neon/Supabase**.

## OPSIONI 2 — AWS ECS Fargate + EFS (always-on **me** disk persistent)
- Përdor **Copilot CLI** për thjeshtësi:
  ```bash
  copilot init --app qenani-app --name api --type "Load Balanced Web Service" --dockerfile ./Dockerfile --port 8080
  # pas krijimit:
  copilot storage init --name data --type EFS --svc api --path /var/data
  copilot deploy --name api
  ```
- Pastaj në kod përdor `CLIENTS_DB_PATH=/var/data/clients.db`.

## OPSIONI 3 — Fly.io (shumë i thjeshtë për SQLite me volume)
```bash
fly launch --no-deploy
fly volumes create data --size 1
# në fly.toml shto mounts sipas shembullit dhe pastaj:
fly deploy
```
Drejtimi i DB-së:
```bash
CLIENTS_DB_PATH=/var/data/clients.db fly deploy --env CLIENTS_DB_PATH=/var/data/clients.db
```

## Patch i kodit (DB path nga ENV)
- Shiko `app_patched.py`: merr `CLIENTS_DB_PATH` nëse ekziston, ndryshe përdor `clients.db` në root.

### Si ta përdorësh patch-in
- Zëvendëso `app.py` me `app_patched.py` **ose** bëj merge manualisht ndryshimet e shënuara poshtë.

