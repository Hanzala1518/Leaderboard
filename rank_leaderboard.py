"""
Leaderboard Ranking Tool
Ranks players by: total points, total spending, countback system, then alphabetical order.
Unresolved ties are highlighted in red in the output Excel file.
"""

import warnings
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font

warnings.filterwarnings("ignore", category=FutureWarning)

INPUT_FILE = "leaderboard.xlsx"
OUTPUT_FILE = "leaderboard_ranked.xlsx"
SHEET_NAME = "Leaderboard"
SCORES_HEADER_ROW = 1
SPEND_HEADER_ROW = 31
PLAYER_COL = "Player"


def normalize_scores(df, cols):
    """Convert DQ-like values to 0 and ensure numeric types."""
    df_copy = df.copy()
    for col in cols:
        if col in df_copy.columns:
            df_copy[col] = df_copy[col].replace({"D$Q": 0, "DQ": 0, "-": 0, "": 0, None: 0})
            df_copy[col] = pd.to_numeric(df_copy[col], errors="coerce").fillna(0).astype(float)
    return df_copy


def get_sorted_scores(row, score_cols):
    """Return player's scores sorted in descending order for countback comparison."""
    scores = [row[col] for col in score_cols if col in row.index]
    return sorted(scores, reverse=True)


def main():
    print(f"Reading data from {INPUT_FILE}...")
    
    # Read scores table
    scores_df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME, header=SCORES_HEADER_ROW)
    scores_df = scores_df[scores_df[scores_df.columns[0]].notna()]
    scores_df = scores_df[pd.to_numeric(scores_df[scores_df.columns[0]], errors='coerce').notna()]
    
    # Read spending table
    spend_df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME, header=SPEND_HEADER_ROW)
    spend_df = spend_df[spend_df[spend_df.columns[0]].notna()]
    spend_df = spend_df[pd.to_numeric(spend_df[spend_df.columns[0]], errors='coerce').notna()]
    
    # Keep only relevant columns (Player + score/spend columns)
    score_cols_actual = [PLAYER_COL] + [col for col in scores_df.columns if 'Pts' in str(col)]
    spend_cols_actual = [PLAYER_COL] + [col for col in spend_df.columns if '$m' in str(col)]
    scores_df = scores_df[score_cols_actual]
    spend_df = spend_df[spend_cols_actual]
    
    # Normalize values (convert DQ/- to 0)
    print("Processing data...")
    scores_df = normalize_scores(scores_df, [col for col in scores_df.columns if col != PLAYER_COL])
    spend_df = normalize_scores(spend_df, [col for col in spend_df.columns if col != PLAYER_COL])
    
    # Merge scores and spending
    merged_df = pd.merge(scores_df, spend_df, on=PLAYER_COL, how="outer").fillna(0)
    
    # Identify columns after merge
    score_cols = [col for col in merged_df.columns if 'Pts' in str(col)]
    spend_cols = [col for col in merged_df.columns if '$m' in str(col)]
    
    # Compute totals
    merged_df["total_points"] = merged_df[score_cols].sum(axis=1)
    merged_df["total_spend"] = merged_df[spend_cols].sum(axis=1)
    
    # Compute countback columns (sorted scores for each player)
    print("Applying ranking criteria...")
    merged_df["sorted_scores"] = merged_df.apply(lambda row: get_sorted_scores(row, score_cols), axis=1)
    num_events = len(score_cols)
    cb_cols = [f"cb{i+1}" for i in range(num_events)]
    for i in range(num_events):
        merged_df[cb_cols[i]] = merged_df["sorted_scores"].apply(lambda x, idx=i: x[idx] if idx < len(x) else 0)
    
    # Sort: total_points (desc), total_spend (asc), countback cols (desc), player name (asc)
    sort_cols = ["total_points", "total_spend"] + cb_cols + [PLAYER_COL]
    sort_ascending = [False, True] + [False] * num_events + [True]
    merged_df = merged_df.sort_values(by=sort_cols, ascending=sort_ascending).reset_index(drop=True)
    merged_df["rank"] = merged_df.index + 1
    
    # Detect unresolved ties
    tie_key_cols = ["total_points", "total_spend"] + cb_cols
    merged_df["tie_key"] = merged_df[tie_key_cols].astype(str).agg("_".join, axis=1)
    tie_counts = merged_df["tie_key"].value_counts()
    merged_df["still_tied"] = merged_df["tie_key"].apply(lambda x: tie_counts[x] > 1)
    
    # Prepare output
    output_cols = ["rank", PLAYER_COL, "total_points", "total_spend"] + score_cols + spend_cols + ["still_tied"]
    output_df = merged_df[[col for col in output_cols if col in merged_df.columns]]
    
    # Write to Excel
    print(f"Writing to {OUTPUT_FILE}...")
    output_df.to_excel(OUTPUT_FILE, sheet_name="RankedLeaderboard", index=False)
    
    # Apply red highlighting for unresolved ties
    wb = load_workbook(OUTPUT_FILE)
    ws = wb["RankedLeaderboard"]
    headers = [cell.value for cell in ws[1]]
    player_col_idx = headers.index(PLAYER_COL) + 1
    still_tied_col_idx = headers.index("still_tied") + 1
    
    for row_idx in range(2, ws.max_row + 1):
        if ws.cell(row=row_idx, column=still_tied_col_idx).value == True:
            ws.cell(row=row_idx, column=player_col_idx).font = Font(color="FF0000")
    
    # Hide the still_tied column
    ws.column_dimensions[ws.cell(row=1, column=still_tied_col_idx).column_letter].hidden = True
    wb.save(OUTPUT_FILE)
    
    # Summary
    num_tied = output_df["still_tied"].sum()
    print(f"\nRanking complete! Output saved to: {OUTPUT_FILE}")
    print(f"Total players ranked: {len(output_df)}")
    if num_tied > 0:
        print(f"Unresolved ties: {num_tied} player(s) highlighted in red")


if __name__ == "__main__":
    main()
