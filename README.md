# UR-CST Library Portal (web version)

Same library rules as the Python program, now as a real web system that many people can use at the same time from a phone or a computer.

| Part | Technology | Where |
|---|---|---|
| Database | SQL (SQLite file) | `db/schema.sql`, `db/seed.js` |
| Backend | Node.js + Express (REST API) | `src/` |
| Frontend | HTML + CSS + JavaScript (no framework) | `public/` |
| Tests | Node test runner | `test/` (17 tests) |
| Hosting kit | Docker, nginx, systemd, backup | `Dockerfile`, `docker-compose.yml`, `deploy/` |

## Rules built in
- A book can be kept 14 days (`LOAN_DAYS`).
- After the due date the fine is RWF 500 per late day (`FINE_PER_DAY`).
- One reminder on each of the 3 days before the due date, then a late warning every day. Each reminder is sent once only.
- A student can hold 3 books (`MAX_BOOKS`; our assumption, change it in `.env`).
- Lost book: book cost + late fine go to the student's debts; librarians get a notification.
- Students see: all books and their status, books they hold, lost books, what they pay, and messages.
- Librarians: record returns, lost books, payments, register students, approve donations, add/hide/remove books, see the analysis charts.

## Run it on your computer (2 minutes)
Needs Node.js 20 or newer.

    npm install
    cp .env.example .env            # optional; defaults work
    SEED_ON_EMPTY=true DEMO_MODE=true npm start
    # open http://localhost:3000

Demo logins (sample data only):
- Students: 222001001, 222001002, 222001003, password `student2026`
- Librarian: `librarian`, password `library2026`
- With `DEMO_MODE=true` the librarian header shows **Next day (demo)**. Press it 11 times to see the first reminder (3 days left), then late warnings and RWF 500 per day.

Run the tests: `npm test`

## Going live
See `DEPLOY.md`. In short: no sample data, real librarian account (`npm run create-librarian`), HTTPS, backups.

## API (for other apps, e.g. a mobile app)
`POST /api/login`, `GET /api/books?q=&status=&subject=&sort=`, `POST /api/loans`, `GET /api/my/loans`, `GET /api/my/debts`, `GET /api/my/messages`, `POST /api/donations`, and `/api/admin/...` for librarians. Login sets an HttpOnly cookie.

## Security in this version
Passwords are hashed with scrypt; sessions are random tokens stored hashed; login is limited to 10 failed tries per 15 minutes; all SQL uses prepared statements; the browser page never inserts server text as HTML; security headers and a strict content policy are set. A professional security review is still advised before many students use it.

## Known limits (honest list)
- SQLite handles one library comfortably. For many libraries on one server, move to PostgreSQL.
- SMS sending (Africa's Talking) is written but not tested against a real account. Portal messages work now.
- Docker files were written but not built in the place where this was created. Test the build once on your server.
- No password reset by e-mail yet: the librarian resets it at the desk.
- One copy per book code (no multiple copies of one title).
