# Park Trivia

A nature learning app with quiz games, starting with U.S. national parks. Built with [Expo](https://expo.dev) (React Native) and TypeScript.

**Work in progress.** Right now the app is a single home screen. See [ROADMAP.md](ROADMAP.md) for the build steps.

## How to run it

You need [Node.js](https://nodejs.org) installed. Then, in this folder:

```bash
npm install      # download the libraries the app uses (first time only)
npm run web      # open the app in your web browser
npm start        # start the dev server; scan the QR code with Expo Go on a phone
```

To use a phone, install **Expo Go** from the Play Store or App Store and keep the phone on the same Wi-Fi as the computer.

## Where the questions come from

All questions live in one Excel file, [content/parks.xlsx](content/parks.xlsx). It's the master copy.
A Python script, [scripts/build_content.py](scripts/build_content.py), turns it into
[src/data/content.json](src/data/content.json), which the app reads.

**Never edit `src/data/content.json` by hand.** It's made by the script, and the next run replaces it.
Change the Excel file instead.

The script needs Python 3. Set it up once, in this folder:

```bash
python3 -m venv .venv                       # make a private Python just for this project
.venv/bin/pip install -r requirements.txt   # install the libraries the script uses
```

## Updating questions

1. Edit `content/parks.xlsx` in Excel and save it.
2. **Close the file in Excel.** The script may add IDs to it, and Excel would overwrite them if it stayed open.
3. Run `npm run content`. It fills in IDs for new rows, rewrites `src/data/content.json`, and prints a report.
4. Read the report: what was included, rows held back and why, new IDs, and any problems.
5. Look over the changes (`git status`, `git diff src/data/content.json`).
6. Commit both files together, then push:
   ```bash
   git add content/parks.xlsx src/data/content.json
   git commit -m "Update questions"
   git push
   ```

On every push, GitHub runs the tests and `npm run content:check`. That check fails if an ID is blank,
an ID is used twice, or `content.json` doesn't match the Excel file (usually meaning step 3 was skipped).

Other commands:

```bash
npm run content:check   # write nothing; just check that everything is up to date
npm run content:test    # run the script's tests
```
