# Leaderboard Ranking Tool

Ranks players from an Excel leaderboard using a multi-step tiebreaker system.

## Input

**File:** `leaderboard.xlsx` - Single sheet containing:
- **Top table**: Player scores per event (22 events)
- **Bottom table**: Player spending per event

Values like "D$Q", "DQ", "-", or empty cells are treated as 0.

## Output

**File:** `leaderboard_ranked.xlsx` - Contains ranked players with:
- Rank, Player name, Total points, Total spend
- Individual event scores and spending
- Unresolved ties highlighted in **RED**

## Ranking Criteria (in priority order)

1. **Total Points** (descending) - Higher is better
2. **Total Spend** (ascending) - Lower spending ranks higher among tied players
3. **Countback System** - Compare sorted scores:
   - Sort each player's event scores in descending order
   - Compare highest score first, then second highest, etc.
   - This considers both highest absolute score AND frequency of high scores
4. **Alphabetical Order** - Final fallback; these players are highlighted in red

## Setup & Usage

```powershell
pip install -r requirements.txt
python rank_leaderboard.py
```

## Potential Additional Tiebreaker

**Most Recent Event Performance** could be used as a further tiebreaker:

- Compare scores in the most recent event (Event 22) first
- If still tied, compare Event 21, then Event 20, and so on
- Higher score in the more recent event wins

**Rationale:**
- Rewards current form over historical performance
- Uses existing data without requiring additional information
- Intuitive and easy to explain to players
- Encourages continued engagement throughout the series
