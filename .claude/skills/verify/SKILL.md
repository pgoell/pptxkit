---
name: verify
description: Run a change in the real pptxkit package and keep evidence that it works. Use before every commit that changes behaviour and before opening a pull request.
---

# Verify a change

Passing tests are not this. To verify is to use the package the way its user will, and to keep what you saw. Its users are a Node script in an agent skill and a page in a browser, and both install it first.

One run is one command. It does Launch, Drive and Cleanup below and writes the evidence:

```sh
mise run verify
```

It takes a few seconds. `verify-out/report.txt` holds one `ok` or `FAIL` line per flow, and a `FAIL` makes the command exit 1.

The script drives the flows that must always work. [features/README.md](features/README.md) lists every feature and how to drive it. A change of your own needs its own flow: drive it by hand first, then add it to the script and the map once it has to hold for every later change.

## Launch

There is no server. The script packs the checkout with `npm pack`, installs the tarball in an empty project under `verify-out/work/`, and uses it from there. Files that `package.json` leaves out of the package are missing there, as they are for a user.

## Doctor

Read-only, when a run looks odd:

```sh
mise x node@22 -- node --version   # v22.x
mise x node@24 -- node --version   # v24.x
google-chrome --version || chromium --version
npm pack --dry-run                 # the files a user gets
```

Two runs at once in one checkout share `verify-out/`, so run one at a time. Two worktrees do not share it.

## Drive

The flows that must always work are the ones in [features/install.md](features/install.md), [features/round-trip.md](features/round-trip.md), [features/powerpoint.md](features/powerpoint.md) and [features/deck.md](features/deck.md).

For a change that reads or writes a `.pptx`, also open the result in PowerPoint. Only PowerPoint shows whether it repairs the file, and this machine has none. Write the file to `verify-out/`, and say under "Not checked" in the pull request what a person has to open and what they should look for. LibreOffice opening a file is no proof that PowerPoint will.

## Evidence

Paste `verify-out/report.txt` under Testing in the pull request. It has no port and no time in it, so three runs of one tree give the same bytes. Add what the flow of your own change showed: the command and its output, the list of changed parts, or a PNG of the slide.

Never use a real deck as evidence. The repo is public.

## Cleanup

A run that passes removes `verify-out/work/` and keeps the report. A run that fails keeps `verify-out/work/` for you to look at, and the next run empties it. Other files you put in `verify-out/` stay. The script stops the web server it starts and never touches another Chrome.

## Rules

- Drive the flow your change touches, and the flows that must always work.
- When a check still fails after three attempts at a fix, stop and ask a person. Say what you tried.
- Never make a check pass by skipping it, running it again or adding a sleep. Fix the cause of a flaky check, or delete the check and write down why.
