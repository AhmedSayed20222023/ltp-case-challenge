# LTP Case Challenge

Let's Think Pathology: a timed, sequential case challenge for oral pathology students.

- `index.html`: the challenge page (single file, images embedded).
- `Code.gs`: Google Apps Script backend that writes answers to a Google Sheet.

## Deploy
1. Create a Google Sheet, then Extensions → Apps Script.
2. Paste `Code.gs` into `Code.gs` and `index.html` into a new HTML file named `index`.
3. Set `OPEN_AT` and `CLOSE_AT` at the top of `Code.gs` (Cairo time, +02:00).
4. Deploy → New deployment → Web app (Execute as: Me, Access: Anyone).

Keep this repository private: it contains the case questions.
