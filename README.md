# Gran Rifa Navideña 🎄

Web app I used to sell and draw a real family raffle in December 2026: 50 raffles of 15 numbers (750 tickets) and 30 prizes.

**[Live demo](https://francbernalf.github.io/rifa-2026/)** · admin panel: add `#admin` to the URL (password: `demo`)

The demo uses fictional buyers and example bank details, and stores everything in your own browser.

![Public page](capturas/publica.png)

## Features

- Pick one or several numbers, or a whole raffle at a discounted price
- Reserve with a bank transfer receipt or as cash to be collected
- Sold numbers are locked for everyone else, with a server-side lock against double booking
- Admin panel: payments, pending cash, releasing numbers and adding late sales
- Animated prize draw, with winners published on the public page
- Mobile-first layout, light and dark themes

| Admin panel | Prize draw |
|---|---|
| ![Admin panel](capturas/panel.png) | ![Prize draw](capturas/sorteo.png) |

## How it works

- **Frontend:** a single `index.html` (HTML, CSS and vanilla JavaScript, no build step) on GitHub Pages
- **Backend:** Google Apps Script (`backend/Code.gs`) as a small JSON API
- **Storage:** Google Sheets for reservations and results, Google Drive for receipts

With `API_URL` empty in `index.html`, the page runs in demo mode with an in-browser mock of the same API.
