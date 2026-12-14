# Roadmap

Each step ends with something that works.

| Step | What you'll have | What you'll learn | Status |
|---|---|---|---|
| 0. Setup | A GitHub repo and an empty Expo app running in the browser and on the phone (Expo Go) | Node and npm, how a project is laid out, git commit and push | Done |
| 1. Content script | Excel files in the repo, a Python script that makes the JSON and lists problems, and GitHub checking it on every push | Turning messy input into checked data, writing tests, automatic checks | In progress |
| 2. Note cards | Home screen, a General section, and note cards using the real questions | React components, moving between screens, keeping track of what's on screen | Not started |
| 3. Publish | GitHub puts the app on GitHub Pages on every push, and it's on the home screen | Automatic publishing (CI/CD), hosting | Not started |
| 4. Trivia and mastery | Multiple choice with fun facts, and progress saved on the phone | Game logic, saving data on the device, unit tests | Not started |
| 5. Park pages and pictures | Yellowstone, Grand Teton and Yosemite pages, and the first images | Reusing screens with different data, handling images | Not started |
| 6. Checking for new content | The app grabs new questions without a rebuild | Fetching data from the internet, caching, working offline | Not started |

After that: the real Android install by USB, then more games.

## Step 0 checklist
- [x] Node, npm, git and Python installed
- [x] Expo Go on the phone
- [x] Expo app created and running in the browser
- [x] Running on the phone with Expo Go
- [x] CLAUDE.md, ROADMAP.md and README.md added
- [x] Public GitHub repo created and first push done

## Step 1 checklist
- [x] Excel file in the repo as content/parks.xlsx
- [x] Python virtual environment (.venv) and requirements.txt
- [x] Multi-park answers changed to "Park List: State" and "Park List: Best time to visit"
- [x] Script makes src/data/content.json and prints a report
- [x] ID column added and IDs filled in on every question tab and Pairs
- [x] Check mode (`npm run content:check`)
- [x] Tests for the script (`npm run content:test`)
- [x] GitHub Actions workflow added
- [x] README: "Updating questions" section
- [ ] Pushed, and the GitHub check shows a green check mark
