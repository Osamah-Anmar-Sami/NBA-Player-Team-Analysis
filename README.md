# 🏀 NBA Player & Team Analysis (Excel)

## 📁 Repository Overview

This project analyzes historical NBA player and team performance using Microsoft Excel. It explores individual player statistics, team performance, offensive and defensive contributions, playmaking abilities, and advanced basketball metrics across multiple seasons.

The workbook combines Excel Tables, Pivot Tables, Pivot Charts, interactive Slicers, Conditional Formatting, trend indicators, and Excel functions to create dynamic analytical reports.

---

## 📌 Project Summary

This project provides a comprehensive analysis of historical NBA player and team performance through **7 interactive analytical views (6 Player Views + 1 Team View)**.

The analysis focuses on the following areas:

1. **Player Game Summary:** Evaluates games played, points, minutes, wins, and plus/minus performance across seasons.
2. **Player Offensive Performance:** Analyzes scoring, shooting efficiency, field goals, three-pointers, free throws, turnovers, and offensive ratings.
3. **Player Playmaking:** Examines assists, assist-to-turnover ratios, assists ratios, and possession metrics.
4. **Player Defense Performance:** Tracks blocks, steals, offensive rebounds, defensive rebounds, and total rebounds.
5. **Player Mistakes & Discipline:** Evaluates personal fouls, turnovers, and turnover ratios.
6. **Player Performance Metrics:** Analyzes efficiency, double-doubles, triple-doubles, and advanced performance indicators.
7. **Team Performance:** Examines scoring, shooting, playmaking, defense, rebounding, pace, and advanced team efficiency metrics.

The project demonstrates practical Excel skills in:

- Historical sports performance analysis.
- Data organization and statistical reporting.
- KPI tracking and performance measurement.
- Seasonal trend analysis.
- Interactive reporting and visualization.
- Advanced Excel formulas and functions.

**Key Objective:** Develop interactive Excel reports that provide insights into individual player contributions and overall team performance across historical NBA seasons.

---

## 📂 Data Source

- **Kaggle Dataset:** [Historical NBA Data and Player Box Scores](https://www.kaggle.com/datasets/eoinamoore/historical-nba-data-and-player-box-scores)

---

## 📑 Workbook Structure & Worksheets

The workbook (`NBA Data`) is organized into dedicated data, summary, and chart worksheets.

**Core & Game Data:**
- `ImportantNotes`
- `PlayerStatistics`
- `PlayerPerformaceStatistics`
- `TeamPerformanceStatistics`
- `CleanedGames`

**Team Performance:**
- `TeamPerformance`

**Player Views:**
- `PlayerPerformance`
- `PlayerOffensivePerformance`
- `PlayerGameSummary`
- `PlayerPlayMaking`
- `PlayerDefensePerformance`
- `PlayerMistakesAndDiscipline`
- `PlayerPerformanceMetrics`

The workbook also includes corresponding chart worksheets for the analytical views.

---

## 🎛️ Interactive Slicers & Filter Context

Views and Pivot Charts update dynamically based on the active slicers.

**Player Performance Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Team Performance Slicers:**
- `Team Name` (`Home Team`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Example Workbook Selections:**
- **Player Performance:** LeBron James.
- **Team Performance:** 76ers.

The slicers allow users to explore different players, teams, and game types without manually changing the underlying Pivot Tables or charts.

---

## 🔧 Features & Excel Capabilities Used

### 1. Pivot Tables & Pivot Charts
- Dynamic player performance breakdowns.
- Dynamic team performance breakdowns.
- Season-by-season statistical comparisons.
- Interactive visualizations connected to slicers.

### 2. Conditional Formatting & Trend Indicators
- Directional trend arrows alongside numerical season metrics.
- Visual identification of performance changes.
- Season-by-season trend comparisons.

### 3. Excel Functions Used

**Lookup & Reference:**
- `XLOOKUP`
- `VLOOKUP`
- `INDEX`
- `MATCH`

**Conditional & Error Handling:**
- `IF`
- `IFERROR`
- `SUMIFS`

**Date, Text & String Functions:**
- `YEAR`
- `MONTH`
- `TEXT`
- `CONCAT`

---

## 📊 What You'll Find & Key Metrics Tracked

This section covers all **7 analytical views (6 Player Views + 1 Team View)**, including tracked fields, summary metrics, and sample highlights from the workbook.

The six Player Performance views are filtered by `Player Name` and `Game Type`, while the Team Performance view is filtered by `Team Name` and `Game Type`.

### 1. Player Game Summary

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PersonalID`, `PlayerName`, `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `PlayerTeamName`, `PlayerTeamID`, `OpponentTeamName`, `OpponentTeamID`, `PlayerWin`, `PlayerHome`, `PlayerNumMinutes`, `PlayerPoints`, `PlayerPlusMinusPoints`

**Summary Metrics & Sample Highlights:**

Tracks:
- Games Played
- Points
- Minutes Played
- Wins
- Plus/Minus Points

**LeBron James Sample Highlights (2003–2004 to 2024–2025):**
- Peak `Points`: 2,999 (2017–2018) and 2,878 (2005–2006).
- Peak `Minutes Played`: 4,034 (2006–2007) and 3,937 (2010–2011).
- Peak `Win` count: 77 (2012–2013) and 76 (2008–2009).
- `PlusMinusPoints`: Sample values of 10 (2008–2009) and 9 (2015–2016).

### 2. Player Offensive Performance

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PlayerPoints`, `Player2PointsMade`, `PlayerThreePointersMade`, `PlayerThreePointersAttempted`, `PlayerThreePointersPercentage`, `PlayerThreePointersMissed`, `PlayerFreeThrowsMade`, `PlayerFreeThrowsAttempted`, `PlayerFreeThrowsPercentage`, `PlayerMissedFreeThrows`, `PlayerFieldGoalsMade`, `PlayerFieldGoalsAttempted`, `PlayerFieldGoalsPercentage`, `PlayerFieldGoalsMissed`, `PlayerTurnovers`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`

**Summary Metrics & Sample Highlights:**

Tracks:
- Points
- Two-Point Field Goals Made
- Three-Pointers Made
- Free Throws Made
- Field Goals Made and Attempted
- Field Goal Percentage
- Three-Point Percentage
- Free Throw Percentage
- Turnovers
- Effective Field Goal Percentage
- True Shooting Percentage
- Offensive Rating
- Fantasy Points

**LeBron James Sample Highlights:**
- `Points`: 2,478 (2005–2006), 2,304 (2008–2009), and 2,258 (2009–2010).
- `Offensive Rating`: 113.28 (2012–2013) and 110.42 (2013–2014).
- `TrueShootingPercentage`: 0.65 in both 2012–2013 and 2013–2014.

### 3. Player Playmaking

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PlayerAssists`, `PlayerAssistToTurnoverRatio`, `PlayerAssistsRatio`, `PlayerPossession`, `PlayerTurnovers`

**Summary Metrics & Sample Highlights:**

Tracks:
- Assists
- Assist-to-Turnover Ratio
- Assists Ratio
- Possessions
- Turnovers

**LeBron James Sample Highlights:**
- Peak `Assists`: 945 (2017–2018) and 787 (2016–2017).
- `Assist To Turnover Ratio`: 3.57 (2019–2020) and 3.21 (2009–2010).
- `Assists Ratio`: 42 (2019–2020) and 36 (2023–2024).

### 4. Player Defense Performance

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PlayerBlocks`, `PlayerSteals`, `PlayerReboundsDefensive`, `PlayerReboundsOffensive`, `PlayerReboundsTotal`

**Summary Metrics & Sample Highlights:**

Tracks:
- Blocks
- Steals
- Defensive Rebounds
- Offensive Rebounds
- Total Rebounds

**LeBron James Sample Highlights:**
- Peak `Total Rebounds`: 909 (2017–2018) and 803 (2012–2013 and 2016–2017).
- `Rebounds Defensive`: 781 (2017–2018).
- `Rebounds Offensive`: 153 (2015–2016) and 149 (2007–2008).
- `Steals`: Up to 177 (2004–2005).
- `Blocks`: Up to 105 (2008–2009).

### 5. Player Mistakes & Discipline

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PlayerFoulsPersonal`, `PlayerTurnovers`, `PlayerTurnoverRatio`, `PlayerAssistToTurnoverRatio`

**Summary Metrics & Sample Highlights:**

Tracks:
- Personal Fouls
- Turnovers
- Turnover Ratio
- Assist-to-Turnover Ratio

**LeBron James Sample Highlights:**
- `Fouls Personal`: 225 (2005–2006) and 219 (2010–2011), decreasing to 80 (2023–2024).
- `Turnover Ratio`: 10.447 (2008–2009) and 15.830 (2016–2017).

### 6. Player Performance Metrics

**View Type:** Player Performance  
**Example Player:** LeBron James

**Active Slicers:**
- `Player Name` (`PlayerName`)
- `Game Type` (`GameType` — `Regular Season` or `Playoffs`)

**Tracked Fields:**

`PlayerEfficiency`, `PlayerDouble-Double`, `PlayerTriple-Double`, `PlayerPossession`, `PlayerAssistsRatio`, `PlayerTurnoverRatio`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`

**Summary Metrics & Sample Highlights:**

Tracks:
- Efficiency
- Double-Double
- Triple-Double
- Possessions
- Assists Ratio
- Turnover Ratio
- Effective Field Goal Percentage
- True Shooting Percentage
- Fantasy Points
- Offensive Rating

**LeBron James Sample Highlights:**
- Peak `Double-Double` count: 67 (2017–2018) and 52 (2016–2017).
- Peak `Triple-Double` count: 22 (2017–2018) and 16 (2016–2017).
- `Efficiency`: 34 (2017–2018) and 33 (2009–2010).

### 7. Team Performance

**View Type:** Team Performance  
**Example Team:** 76ers

**Active Slicers:**
- `Team Name` (`Home Team`)
- `GameType` (`Playoffs` or `Regular Season`)

**Example Team Selections:**

`76ers`, `Bobcats`, `Bucks`, `Bullets`, `Bulls`, `Cavaliers`, `Celtics`, `Clippers`, and other available teams.

**Tracked Fields (`TeamPerformance` View):**

**Game & Team Context:**

`GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `HomeTeamID`, `HomeTeamName`, `HomeTeamCity`, `AwayTeamID`, `AwayTeamCity`, `AwayTeamName`, `HomeTeamScore`, `AwayTeamScore`, `Winner`, `PointDifferential`, `HomeTeamNumMinutes`, `AwayTeamNumMinutes`, `HomeTeamPlusMinusPoints`, `OpponentPlusMinusPoints`

**Scoring & Shooting:**

`Score`, `TwoPointsMade`, `ThreePointersMade`, `FreeThrowsMade`, `HomeTeamFieldGoalsAttempted`, `HomeTeamFieldGoalsMade`, `HomeTeamMissedFieldGoals`, `HomeTeamFieldGoalsPercentage`, `HomeTeamThreePointersAttempted`, `HomeTeamThreePointersMade`, `HomeTeamMissedThreePointers`, `HomeTeamThreePointsPercentage`, `HomeTeamFreeThrowsAttempted`, `HomeTeamFreeThrowsMade`, `HomeTeamMissedFreeThrows`, `HomeTeamFreeThrowsPercentage`, `AwayTeamFieldGoalsAttempted`, `AwayTeamFieldGoalsMade`, `AwayTeamMissedFieldGoals`, `AwayTeamFieldGoalsPercentage`, `AwayTeamThreePointsAttempted`, `AwayTeamThreePointsMade`, `AwayTeamMissedThreePointers`, `AwayTeamThreePointsPercentage`, `AwayTeamFreeThrowsAttempted`, `AwayTeamFreeThrowsMade`, `AwayTeamMissedFreeThrows`, `AwayTeamFreeThrowsPercentage`, `AwayTeam2PointMade`

**Playmaking, Defense, Rebounding & Discipline:**

`Assists`, `AwayTeamAssists`, `Blocks`, `AwayTeamBlocks`, `Steals`, `AwayTeamSteals`, `ReboundsDefensive`, `ReboundsOffensive`, `ReboundsTotal`, `AwayTeamReboundsDefensive`, `AwayTeamReboundsOffensive`, `AwayTeamReboundsTotal`, `ReboundsPercentage`, `AwayTeamReboundsPercentage`, `FoulsPersonal`, `AwayTeamFoulsPersonal`, `Turnovers`, `AwayTeamTurnovers`

**Pace, Efficiency & Ratings:**

`HomeTeamPossessions`, `AwayTeamPossessions`, `PACE`, `AwayTeamPace`, `OffensiveEfficiency`, `DefensiveEfficiency`, `HomeTeamOffensiveEfficiency`, `AwayTeamOffensiveEfficiency`, `HomeTeamDefensiveEfficiency`, `AwayTeamDefensiveEfficiency`, `NetRating`, `HomeTeamNetRating`, `AwayTeamNetRating`, `TurnOverRatio`, `HomeTeamTurnOverRatio`, `AwayTeamTurnOverRatio`, `AssistsToTurnOverRatio`, `HomeTeamAssistsToTurnOverRatio`, `AwayTeamAssistsToTurnOverRatio`, `TrueShootingPercentag`, `HomeTeamTrueShootingPercentag`, `AwayTeamTrueShootingPercentage`, `EffectiveFieldGoalsPercentage`, `HomeTeamEffectiveFieldGoalsPercentage`, `AwayTeamEffectiveFieldGoalsPercentage`, `FreeThrowsRate`, `HomeTeamFreeThrowsRate`, `AwayTeamFreeThrowsRate`, `ThreePointsRate`, `HomeTeamThreePointsRate`, `AwayTeamThreePointsRate`, `OffensivReboundPercentage`, `HomeTeamOffensivReboundPercentage`, `AwayTeamOffensivReboundPercentage`, `DefensiveReboundPercentage`, `HomeTeamDefensiveReboundPercentage`, `AwayTeamDefensiveReboundPercentage`, `AssistsRatio`, `HomeTeamAssistsRatio`, `AwayTeamAssistsRatio`, `AssistsPercentage`, `HomeTeamAssistsPercentage`, `AwayTeamAssistsPercentage`, `StateImpact`, `HomeTeamStateImpact`, `AwayTeamStateImpact`, `PIE`, `HomeTeamPIE`, `AwayTeamPIE`

**Summary Metrics & Sample Highlights:**

Tracks:
- Team Score
- Two-Point Field Goals Made
- Three-Pointers Made
- Free Throws Made
- Assists
- Blocks
- Steals
- Rebounds
- Personal Fouls
- Turnovers
- Pace
- Offensive Efficiency
- Defensive Efficiency
- Net Rating
- True Shooting Percentage
- Effective Field Goal Percentage
- Assist-to-Turnover Ratio
- Rebound Percentages
- Player Impact Estimate (PIE)
- State Impact

**76ers Sample Highlights:**
- `1983–1984`: Score 4,532, Assists 1,085, Net Rating 5.18, PIE 0.55.
- `1984–1985`: Score 4,776, Assists 1,110, Net Rating 8.04, PIE 0.55.
- Peak `NetRating`: 11.42 (1989–1990).
- Peak `OffensiveEfficiency`: 119.38 (1989–1990).

---

## 🖼️ Screenshots

The following screenshots illustrate selected player performance views from the Excel workbook.

### 1. Player Defense Performance

Compares season-by-season `Blocks`, `Steals`, `Rebounds Defensive`, `Rebounds Offensive`, and `Total Rebounds` across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Defense Performance](./Screenshots/Player%20Defense%20Performance.png)

### 2. Player Games Summary

Tracks seasonal `Game Played`, `Points`, `Minutes Played`, `Win`, and `PlusMinusPoints` from `2003–2004` to `2024–2025` (example: LeBron James).

![Player Games Summary](./Screenshots/Player%20Games%20Summary.png)

### 3. Player Mistakes And Discipline

Displays seasonal `Fouls Personal` alongside `Turnover Ratio` trends across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Mistakes And Discipline](./Screenshots/Player%20Mistakes%20And%20Discipline.png)

### 4. Player Offensive Performance

Visualizes scoring, shooting efficiency (`EffectiveFieldGoalPercentage`, `TrueShootingPercentage`), `Turnovers`, `Offensive Rating`, and `Fantasy Points` across seasons (example: LeBron James).

![Player Offensive Performance](./Screenshots/Player%20Offensive%20Performance.png)

### 5. Player Performance Metrics

Tracks seasonal `Efficiency`, `Double-Double`, and `Triple-Double` counts from `2003–2004` through `2024–2025` (example: LeBron James).

![Player Performance Metrics](./Screenshots/Player%20Performance%20Metrics.png)

### 6. Player Play Making Performance

Shows season-by-season `Assists`, `Assist To Turnover Ratio`, and `Assists Ratio` across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Play Making Performance](./Screenshots/Player%20Play%20Making%20Performance%20.png)

---

## 📋 Schema Reference

### Player Performance Schema

`PersonalID`, `PlayerName`, `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `PlayerTeamName`, `PlayerTeamID`, `OpponentTeamName`, `OpponentTeamID`, `PlayerWin`, `PlayerHome`, `PlayerNumMinutes`, `PlayerPoints`, `PlayerAssists`, `PlayerBlocks`, `PlayerSteals`, `PlayerFieldGoalsAttempted`, `PlayerFieldGoalsMade`, `PlayerFieldGoalsPercentage`, `PlayerFieldGoalsMissed`, `PlayerThreePointersAttempted`, `PlayerThreePointersMade`, `PlayerThreePointersPercentage`, `PlayerThreePointersMissed`, `PlayerFreeThrowsAttempted`, `PlayerFreeThrowsMade`, `PlayerMissedFreeThrows`, `PlayerFreeThrowsPercentage`, `Player2PointsMade`, `PlayerReboundsDefensive`, `PlayerReboundsOffensive`, `PlayerReboundsTotal`, `PlayerFoulsPersonal`, `PlayerTurnovers`, `PlayerPlusMinusPoints`, `PlayerPossession`, `PlayerAssistToTurnoverRatio`, `PlayerAssistsRatio`, `PlayerTurnoverRatio`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`, `PlayerEfficiency`, `PlayerDouble-Double`, `PlayerTriple-Double`

### Team / Game Schema

`GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `HomeTeamID`, `HomeTeamName`, `HomeTeamCity`, `AwayTeamID`, `AwayTeamCity`, `AwayTeamName`, `HomeTeamScore`, `AwayTeamScore`, `Winner`, `HomeTeamAssists`, `AwayTeamAssists`, `HomeTeamBlocks`, `AwayTeamBlocks`, `HomeTeamSteals`, `AwayTeamSteals`, `HomeTeamFieldGoalsAttempted`, `HomeTeamFieldGoalsMade`, `HomeTeamMissedFieldGoals`, `HomeTeamFieldGoalsPercentage`, `HomeTeamThreePointersAttempted`, `HomeTeamThreePointsAttempted`, `HomeTeamThreePointersMade`, `HomeTeamThreePointersMade`, `HomeTeamMissedThreePointers`, `HomeTeamMissedThreePointers`, `HomeTeamThreePointsPercentage`, `HomeTeamThreePointsPercentage`, `HomeTeamFreeThrowsAttempted`, `HomeTeamFreeThrowsMade`, `HomeTeamFreeThrowsMade`, `HomeTeamMissedFreeThrows`, `HomeTeamFreeThrowsPercentage`, `HomeTeam2PointsMade`, `HomeTeam2PointMade`, `HomeTeamReboundsDefensive`, `HomeTeamReboundsOffensive`, `HomeTeamReboundsTotal`, `HomeTeamReboundsPercentage`, `HomeTeamFoulsPersonal`, `HomeTeamTurnovers`, `HomeTeamPlusMinusPoints`, `OpponentPlusMinusPoints`, `HomeTeamNumMinutes`, `AwayTeamNumMinutes`, `HomeTeamPossessions`, `HomeTeamOffensiveEfficiency`, `HomeTeamDefensiveEfficiency`, `HomeTeamNetRating`, `HomeTeamTurnOverRatio`, `HomeTeamAssistsToTurnOverRatio`, `PointDifferential `, `HomeTeamTrueShootingPercentag`, `AwayTeamTrueShootingPercentage`, `HomeTeamEffectiveFieldGoalsPercentage`, `AwayTeamEffectiveFieldGoalsPercentage`, `HomeTeamFreeThrowsRate`, `HomeTeamThreePointsRate`, `HomeTeamPACE`, `AwayTeamPace`, `HomeTeamOffensivReboundPercentage`, `HomeTeamDefensiveReboundPercentage`, `HomeTeamAssistsRatio`, `HomeTeamAssistsPercentage`, `HomeTeamStateImpact`, `AwayTeamStateImpact`, `HomeTeamPIE`, `AwayTeamPIE`

---

## 📝 Data & Workbook Notes

**Active Filters:**

Displayed numbers and charts reflect the active slicer selections:

- Player Performance views: `Player Name` + `Game Type` (example: LeBron James).
- Team Performance view: `Team Name` + `Game Type` (example: 76ers).

**Workbook Naming & Original Headers:**

Several worksheet names and column headers retain their original labels, including:

- `PlayerMistakesAndDisciplinChart`
- `PlayerPerformaceStatistics`
- `TrueShootingPercentag`
- `OffensivReboundPercentage`
- `StateImpact`

These original labels are preserved to maintain consistency with the Excel workbook.

**Metric Interpretation:**

The numerical highlights represent the selected workbook views and their underlying aggregations. They should be interpreted in the context of the selected player, team, game type, and season.

---

## 🚀 Usage

1. Download or clone this repository.
2. Open the `NBA Data.xlsx` workbook using Microsoft Excel.
3. Navigate between the data, summary, and chart worksheets using the bottom sheet tabs.
4. Select a player using the `Player Name` slicer to explore individual performance.
5. Select a team using the `Team Name` slicer to explore team performance.
6. Use the `Game Type` slicer to switch between `Regular Season` and `Playoffs`.
7. Explore the Pivot Tables, Pivot Charts, and seasonal performance indicators.

---

## 🛠️ Tools & Technologies

- **Microsoft Excel**
- Excel Tables
- Pivot Tables
- Pivot Charts
- Slicers
- Conditional Formatting
- Excel Formulas & Functions
- Data Visualization
- Sports Analytics

---

## 🎯 Project Objectives

- Analyze historical NBA player performance across seasons.
- Evaluate offensive, defensive, and playmaking contributions.
- Compare team performance and efficiency metrics.
- Identify historical performance trends and patterns.
- Build interactive Excel reports using Pivot Tables and Slicers.
- Demonstrate practical spreadsheet-based analytical skills.
