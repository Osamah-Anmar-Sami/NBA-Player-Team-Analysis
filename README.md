# NBA Player & Team Performance Analysis

[![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-Interactive%20Workbook-217346?logo=microsoftexcel&logoColor=white)](https://drive.google.com/drive/folders/188X5W5k87QVFX8BhgHvsm1nvyG_W9n0J?usp=drive_link)

## 1. Project Overview

This project explores historical NBA player and team performance using **Microsoft Excel**. It transforms basketball game-level data into interactive analytical reports to examine player statistics, offensive and defensive performance, playmaking, discipline, and team results.

The workbook uses Excel's data analysis and visualization capabilities, including Pivot Tables, Pivot Charts, slicers, formulas, and conditional formatting.

## 2. Project Objectives

- Analyze individual NBA player performance across games and seasons.
- Evaluate offensive, defensive, and playmaking contributions.
- Examine player efficiency and advanced performance metrics.
- Analyze team performance and game outcomes.
- Compare Regular Season and Playoff performance.
- Build interactive reports that make basketball statistics easier to explore.

## 3. Data Source

The project uses the following dataset:

- **Dataset:** Historical NBA Data and Player Box Scores
- **Platform:** Kaggle
- **Source:** https://www.kaggle.com/datasets/eoinamoore/historical-nba-data-and-player-box-scores

The dataset contains historical NBA game and player statistics used to build the analytical workbook.

## 4. Workbook Structure

The Excel workbook is organized into data, preparation, and analytical worksheets.

| Worksheet | Purpose |
|---|---|
| `ImportantNotes` | Documentation and workbook notes |
| `PlayerStatistics` | Player-level statistical data |
| `PlayerPerformaceStatistics` | Additional player performance data |
| `TeamPerformanceStatistics` | Team-level statistical data |
| `CleanedGames` | Prepared game-level dataset |
| `TeamPerformance` | Team performance analysis |
| `PlayerPerformance` | Player performance analysis |
| `PlayerOffensivePerformance` | Offensive performance analysis |
| `PlayerGameSummary` | Player game summary |
| `PlayerPlayMaking` | Playmaking analysis |
| `PlayerDefensePerformance` | Defensive performance analysis |
| `PlayerMistakesAndDiscipline` | Turnovers and discipline analysis |
| `PlayerPerformanceMetrics` | Advanced player performance metrics |

*The workbook also contains chart sheets used to present selected analytical results.*

## 5. Interactive Filters

The reports use Excel slicers to filter the analysis dynamically.

| Filter | Field | Available Use |
|---|---|---|
| Player Name | `PlayerName` | Select an individual player |
| Team Name | `Home Team` | Select a team |
| Game Type | `GameType` | Filter Regular Season or Playoffs |

These filters allow users to explore different players, teams, and competition types without manually changing the underlying data.

## 6. Analytical Views & Key Metrics

The workbook contains seven analytical views.

### 6.1 Player Game Summary

Provides an overview of a player's game-level performance.

**Key metrics:**
- Games Played
- Points
- Rebounds
- Assists
- Steals
- Blocks
- Turnovers
- Field Goals Made and Attempted
- Three-Pointers Made and Attempted
- Free Throws Made and Attempted

### 6.2 Player Offensive Performance

Evaluates scoring output and shooting efficiency.

**Key metrics:**
- Points
- Field Goal Percentage
- Three-Point Percentage
- Free Throw Percentage
- True Shooting Percentage
- Effective Field Goal Percentage
- Offensive Rating
- Usage Rate

### 6.3 Player Playmaking

Examines a player's ability to create scoring opportunities and manage possessions.

**Key metrics:**
- Assists
- Assist-to-Turnover Ratio
- Assists Ratio
- Turnovers
- Usage Rate

### 6.4 Player Defense Performance

Evaluates defensive contributions and rebounding performance.

**Key metrics:**
- Defensive Rebounds
- Offensive Rebounds
- Total Rebounds
- Steals
- Blocks

### 6.5 Player Mistakes & Discipline

Examines ball security, turnovers, and personal fouls.

**Key metrics:**
- Turnovers
- Personal Fouls
- Assist-to-Turnover Ratio
- Turnovers per Game

### 6.6 Player Performance Metrics

Combines selected traditional and advanced metrics to evaluate overall player performance.

**Key metrics:**
- Player Efficiency Rating (PER)
- True Shooting Percentage
- Effective Field Goal Percentage
- Offensive Rating
- Defensive Rating
- Usage Rate
- Assist Ratio
- Rebound Percentage
- Win Shares (if available in the source data)

### 6.7 Team Performance

Analyzes team-level game results and statistical performance.

**Key metrics:**
- Games Played
- Wins and Losses
- Win Percentage
- Points Scored
- Points Allowed
- Point Differential
- Field Goal Performance
- Three-Point Performance
- Free Throw Performance
- Rebounds
- Assists
- Turnovers

## 7. Excel Features & Technologies

**Tools**
- Microsoft Excel
- Pivot Tables
- Pivot Charts
- Slicers
- Conditional Formatting

**Excel Functions**
- `XLOOKUP`
- `VLOOKUP`
- `INDEX`
- `MATCH`
- `IF`
- `IFERROR`
- `SUMIFS`
- `YEAR`
- `MONTH`
- `TEXT`
- `CONCAT`

**Analytical Techniques**
- Descriptive Analysis
- Performance Comparison
- Trend Analysis
- Statistical Aggregation
- KPI Analysis

## 8. Dashboard Screenshots

The following screenshots showcase the player analytical reports.

### Player Game Summary

![Player Game Summary](./Screenshots/Player%20Games%20Summary.png)

### Player Offensive Performance

![Player Offensive Performance](./Screenshots/Player%20Offensive%20Performance.png)

### Player Playmaking

![Player Playmaking](./Screenshots/Player%20Play%20Making%20Performance%20.png)

### Player Defense Performance

![Player Defense Performance](./Screenshots/Player%20Defense%20Performance.png)

### Player Mistakes & Discipline

![Player Mistakes and Discipline](./Screenshots/Player%20Mistakes%20And%20Discipline.png)

### Player Performance Metrics

![Player Performance Metrics](./Screenshots/Player%20Performance%20Metrics.png)

*The Team Performance analytical view is included in the workbook. Add its screenshot here when available.*

## 9. Data Schema Reference

The workbook uses player-level and team-level statistical fields, including:

- **Player information:** Player name, player ID, team, game type, game date.
- **Game information:** Game ID, season, home team, away team, game result.
- **Scoring:** Points, field goals, three-pointers, free throws.
- **Rebounding:** Offensive rebounds, defensive rebounds, total rebounds.
- **Playmaking:** Assists, turnovers, assist-to-turnover ratio.
- **Defense:** Steals, blocks, defensive rebounds.
- **Advanced metrics:** True shooting percentage, effective field goal percentage, offensive rating, defensive rating, usage rate, and player efficiency metrics.

*Refer to the workbook's source worksheets for the complete field names and definitions.*

## 10. Usage

1. Download or clone this repository.
2. Open `NBA Data.xlsx` using Microsoft Excel.
3. Navigate to the analytical worksheets.
4. Use the slicers to select a player, team, or game type.
5. Explore the Pivot Tables, charts, and performance metrics.

## 11. Project Notes

- The analysis is based on historical NBA game and player statistics.
- The workbook is designed for interactive exploration using Excel.
- Some metrics may be repeated across analytical views because they serve different analytical purposes.
- Advanced metrics are included where the required source fields are available.
- The README describes the analytical views and workbook structure; the Excel file remains the source of the complete calculations and data.

  
