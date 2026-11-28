# Putting the portal on a server

You need a Linux server (Ubuntu 22.04 or newer is fine; 1 GB RAM is enough), a domain name pointing to it, and about one hour.

## A. With Docker (recommended)
1. Install Docker and nginx: `sudo apt install docker.io docker-compose-v2 nginx certbot python3-certbot-nginx`
2. Copy this folder to the server, for example `/opt/library`.
3. `cp .env.example .env` and edit it. Keep `DEMO_MODE=false`. Do **not** set `SEED_ON_EMPTY`.
4. Start: `docker compose up -d --build`
5. Create the first librarian (use a strong password):
   `docker compose exec library node src/create-librarian.js chief "Chief Librarian" "YourStrongPassword"`
6. HTTPS: copy `deploy/nginx.conf` to `/etc/nginx/sites-available/library`, put your domain in it, link it into `sites-enabled`, run `sudo certbot --nginx -d your.domain`, then `sudo nginx -t && sudo systemctl reload nginx`.
7. Open `https://your.domain`, sign in as the librarian, register students (the portal shows a temporary password once), and add books.

Update later: copy the new files, run `docker compose up -d --build`. The database is in the `library-data` volume and is kept.

## B. Without Docker
1. Install Node.js 20+ and `sqlite3`. Copy the folder to `/opt/library`, run `npm ci --omit=dev`.
2. Create a user `library`, edit `/opt/library/.env`, copy `deploy/library.service` to `/etc/systemd/system/`, then `sudo systemctl enable --now library`.
3. Create the librarian: `npm run create-librarian -- chief "Chief Librarian" "YourStrongPassword"`.
4. nginx and HTTPS as in A6.

## C. Backups (do this on day one)
The whole library is one file (`data/library.db`). Run `deploy/backup.sh` every night from cron, and copy the backups to another place (another server or cloud storage). Test a restore once.

## D. Real SMS reminders
Create an Africa's Talking account, then in `.env` set `SMS_PROVIDER=africastalking`, `AT_USERNAME`, `AT_API_KEY`. Test with one student phone first. Reminders are checked every hour and when the librarian presses "Send reminders now". Keep in mind SMS costs money per message.

## E. Before you sell it
- Ask UR-CST who owns the project (student project rules differ). Agree in writing before selling to anyone.
- You hold students' names, phones and e-mails. Rwanda has a personal data protection law; get proper advice, write a short privacy notice and keep backups safe.
- Decide the offer: for example setup fee plus yearly support per school. Offer a free pilot at UR-CST first and ask the library for a written reference.
- Keep the Python program as your teaching and demo version; this web version is the product.
