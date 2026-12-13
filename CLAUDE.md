# Notes for Claude Code

## The project
A nature learning app with quiz games, starting with U.S. national parks. Built with Expo (React Native) and TypeScript. A Python script (added in step 1) turns Excel files into the app's question data. Planning and decisions happen in a separate Claude chat; ROADMAP.md shows the build steps.

## How to work with Josh
- Josh is learning app development. Explain every change in plain words: what it does and why. Say what's common practice when there's a choice.
- Keep code simple and readable over clever. Josh needs to be able to explain it in an interview.
- Only do the current step in ROADMAP.md. If something isn't decided, ask instead of guessing.
- Small, clear commits. Josh reviews changes and commits and pushes himself unless he says otherwise.
- Check off items in ROADMAP.md as they're finished.

## Rules
- The repo is public. Never add keys, passwords or personal info.
- The Excel files are the master copy of all questions. The app's JSON data is generated from them by the script. Never edit the generated JSON by hand.
- Don't add libraries unless they're needed, and explain why when you do.
