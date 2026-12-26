# Backup otomatis — repo alanu-bot-desain

- Dibuat: 2026-12-26 10:00 WIB
- Sumber: VPS `bot-server-ws0o`, folder home `/home/indra`

## Isi branch ini

- `alanu-backup.tar.gz` — isi folder `/home/indra/alanu` (1 MB)

Tiap arsip berisi SELURUH isi folder project (kode, memori bot, data, .env),
kecuali `.git`, `venv`, `node_modules`, dan file log.

## Cara balikin kalau VPS hilang
1. Download file `.tar.gz` di branch `backup` ini.
2. Taruh di home server baru, lalu jalankan: `tar xzf NAMAFILE.tar.gz`
3. Pasang ulang kebutuhannya (venv Python / `npm install`).
4. Pasang ulang service systemd / pm2, lalu nyalakan.

> Branch ini DITIMPA otomatis tiap hari jam 03.00 WIB.
