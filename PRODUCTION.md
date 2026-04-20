# Production Deployment

## Build dan Jalankan

```bash
cp .env.example .env
openssl rand -base64 48
docker compose build
docker compose up -d db redis
docker compose run --rm app flask --app wsgi:app db init
docker compose run --rm app flask --app wsgi:app db migrate -m "initial production schema"
docker compose run --rm app flask --app wsgi:app db upgrade
docker compose up -d
```

## Membuat Super Admin Pertama

Bootstrap default dinonaktifkan secara default. Untuk membuat super admin awal, isi `.env`:

```env
ENABLE_BOOTSTRAP_SUPER_ADMIN=true
DEFAULT_SUPER_ADMIN_USERNAME=nama_admin_awal
DEFAULT_SUPER_ADMIN_PASSWORD=password-panjang-minimal-16-karakter
```

Jalankan sekali:

```bash
docker compose run --rm app flask --app wsgi:app shell -c "from app import create_app; create_app()"
```

Setelah akun dibuat, kembalikan:

```env
ENABLE_BOOTSTRAP_SUPER_ADMIN=false
DEFAULT_SUPER_ADMIN_USERNAME=
DEFAULT_SUPER_ADMIN_PASSWORD=
```

Lalu restart:

```bash
docker compose up -d --force-recreate app
```

## Backup PostgreSQL Manual

```bash
docker compose exec app env POSTGRES_HOST=db BACKUP_DIR=/app/backups sh scripts/backup_postgres.sh
```
