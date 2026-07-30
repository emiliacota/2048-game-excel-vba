# 2048 Game — Excel VBA

A recreation of the popular puzzle game **2048**, built entirely in Excel using VBA. Players combine numbered tiles on a 4×4 grid to reach the 2048 tile.

## Features

- Keyboard controls for tile movement
- Random tile generation after each move
- Dynamic tile merging (matching numbers combine into one)
- Game Over detection
- Simple, efficient UI built directly on the spreadsheet grid

## How to Play

1. Download `game_2048.xlsm`
2. Open it in Excel and **enable macros** when prompted (required — the game logic runs on VBA)
3. Click **Start** to begin a new game
4. Use the arrow keys to move tiles

## Project Structure

```
2048-excel-vba/
├── README.md
├── game_2048.xlsm       ← the playable game file
├── src/                 ← VBA source, extracted for readability
│   ├── Sheet1.cls        (core game logic: movement, merging, random tiles, game over)
│   ├── Module1.bas
│   ├── frm2048.frm
│   └── ThisWorkbook.cls
└── presentation/
    └── final_2048.pdf    ← project write-up and walkthrough
```

## What I Learned

This project was built after following introductory VBA tutorials, applying core concepts such as:

- Variables, Subs, and Functions
- Working with ranges and cell values on a spreadsheet grid
- Event-driven programming (button clicks, form events)

I also experimented with techniques that went beyond the tutorial material, including custom tile-movement animation (a brief visual "flash" on merge) and using `Randomize` for tile generation.

## Challenges

- Getting the project to save correctly without losing macro functionality
- A bug where random tile generation worked internally but didn't visually update the grid
- Working within the UI limitations of building a game inside a spreadsheet

## Tech

Excel VBA (no external libraries or add-ins required).
