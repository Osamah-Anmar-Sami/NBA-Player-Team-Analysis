# 🏀 NBA Player & Team Analysis (Excel)

## 📁 Repository Overview
This project analyzes NBA player and team performance using Excel tables, Pivot Tables, trend indicators, and charts across historical seasons. It covers individual player performance and team performance dynamically filtered through slicers.

---

## Data Source
- **Kaggle Dataset**: [Historical NBA Data and Player Box Scores](https://www.kaggle.com/datasets/eoinamoore/historical-nba-data-and-player-box-scores)

---

## 📑 Workbook Structure & Worksheets

The workbook (`NBA Data`) is organized into dedicated data, summary, and chart tabs:

* **Core & Game Data:** `ImportantNotes`, `PlayerStatistics`, `PlayerPerformaceStatistics`, `TeamPerformanceStatistics`, `CleanedGames`
* **Team Performance:** `TeamPerformance`
* **Player Views:** `PlayerPerformance`, `PlayerOffensivePerformance`, `PlayerGameSummary`, `PlayerPlayMaking`, `PlayerDefensePerformance`, `PlayerMistakesAndDiscipline`, `PlayerPerformanceMetrics` (alongside their corresponding chart sheets).

---

## 🎛️ Interactive Slicers & Filter Context

Views and Pivot Charts update dynamically based on the active slicers:

* **Player Performance Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Team Performance Slicers:** `Team Name` (`Home Team`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Example Snapshots in Workbook:** The player performance views shown in the workbook illustrate a selected player slice (**LeBron James**), while the team performance view illustrates a selected team slice (**76ers**).

---

## 🔧 Features & Excel Capabilities Used

* **Pivot Tables & Pivot Charts:** Dynamic visual breakdowns driven by `Player Name` + `Game Type` for Player Performance and `Team Name` + `Game Type` for Team Performance (`Regular Season` and `Playoffs`).
* **Conditional Formatting & Trend Indicators:** Directional trend arrows alongside numerical season metrics.
* **Excel Functions Used:**
  * **Lookup & Reference:** `XLOOKUP`, `VLOOKUP`, `INDEX`, `MATCH`
  * **Conditional & Error Handling:** `IF`, `IFERROR`, `SUMIFS`
  * **Date, Text & String Functions:** `YEAR`, `MONTH`, `TEXT`, `CONCAT`

---

## 📊 What You’ll Find & Key Metrics Tracked (7 Views: 6 Player + 1 Team)

This section covers all **7 analytical views** (**6 Player views** filtered by `Player Name` + `Game Type`, and **1 Team view** filtered by `Team Name` + `Game Type`), including all tracked fields and key highlights from the workbook and screenshots.

### 1. Player Game Summary (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PersonalID`, `PlayerName`, `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `PlayerTeamName`, `PlayerTeamID`, `OpponentTeamName`, `OpponentTeamID`, `PlayerWin`, `PlayerHome`, `PlayerNumMinutes`, `PlayerPoints`, `PlayerPlusMinusPoints`
* **Summary Metrics & Sample Highlights (LeBron James View across `2003–2004` to `2024–2025`):** Tracks `Game Played`, `Points`, `Minutes Played`, `Win`, and `PlusMinusPoints`—such as peak `Points` of `2,999` (`2017–2018`) and `2,878` (`2005–2006`), peak `Minutes Played` of `4,034` (`2006–2007`) and `3,937` (`2010–2011`), peak `Win` count of `77` (`2012–2013`) and `76` (`2008–2009`), and `PlusMinusPoints` values such as `10` (`2008–2009`) and `9` (`2015–2016`)[cite: 2, 3, 4, 16, 29]

### 2. Player Offensive Performance (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PlayerPoints`, `Player2PointsMade`, `PlayerThreePointersMade`, `PlayerThreePointersAttempted`, `PlayerThreePointersPercentage`, `PlayerThreePointersMissed`, `PlayerFreeThrowsMade`, `PlayerFreeThrowsAttempted`, `PlayerFreeThrowsPercentage`, `PlayerMissedFreeThrows`, `PlayerFieldGoalsMade`, `PlayerFieldGoalsAttempted`, `PlayerFieldGoalsPercentage`, `PlayerFieldGoalsMissed`, `PlayerTurnovers`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`
* **Summary Metrics & Sample Highlights (LeBron James View):** Tracks `Points`, `TwoPointsMade`, `ThreePointersMade`, `FreeThrowsMade`, `Turnovers`, `EffectiveFieldGoalPercentage`, `TrueShootingPercentage`, `Offensive Rating`, and `Fantasy Points`—such as `Points` reaching `2,478` (`2005–2006`), `2,304` (`2008–2009`), and `2,258` (`2009–2010`), `Offensive Rating` reaching `113.28` (`2012–2013`) and `110.42` (`2013–2014`), and `TrueShootingPercentage` reaching `0.65` in `2012–2013` and `2013–2014`[cite: 13, 14, 15, 16, 31]

### 3. Player Playmaking (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PlayerAssists`, `PlayerAssistToTurnoverRatio`, `PlayerAssistsRatio`, `PlayerPossession`, `PlayerTurnovers`
* **Summary Metrics & Sample Highlights (LeBron James View):** Tracks `Assists`, `Assist To Turnover Ratio`, and `Assists Ratio`—such as peak `Assists` of `945` (`2017–2018`) and `787` (`2016–2017`), `Assist To Turnover Ratio` values such as `3.57` (`2019–2020`) and `3.21` (`2009–2010`), and `Assists Ratio` reaching `42` (`2019–2020`) and `36` (`2023–2024`)[cite: 11, 12, 16, 33]

### 4. Player Defense Performance (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PlayerBlocks`, `PlayerSteals`, `PlayerReboundsDefensive`, `PlayerReboundsOffensive`, `PlayerReboundsTotal`
* **Summary Metrics & Sample Highlights (LeBron James View):** Tracks `Blocks`, `Steals`, `Rebounds Defensive`, `Rebounds Offensive`, and `Total Rebounds`—such as peak `Total Rebounds` of `909` (`2017–2018`) and `803` (`2012–2013` and `2016–2017`), `Rebounds Defensive` reaching `781` (`2017–2018`), `Rebounds Offensive` reaching `153` (`2015–2016`) and `149` (`2007–2008`), `Steals` up to `177` (`2004–2005`), and `Blocks` up to `105` (`2008–2009`)[cite: 9, 10, 16, 28]

### 5. Player Mistakes & Discipline (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PlayerFoulsPersonal`, `PlayerTurnovers`, `PlayerTurnoverRatio`, `PlayerAssistToTurnoverRatio`
* **Summary Metrics & Sample Highlights (LeBron James View):** Tracks `Fouls Personal` and `Turnover Ratio` across seasons—such as `Fouls Personal` ranging from `225` (`2005–2006`) and `219` (`2010–2011`) down to `80` (`2023–2024`), and `Turnover Ratio` values between `10.447` (`2008–2009`) and `15.830` (`2016–2017`)[cite: 7, 8, 16, 30]

### 6. Player Performance Metrics (Player View — Example: LeBron James)
* **Active Slicers:** `Player Name` (`PlayerName`) and `Game Type` (`GameType` — `Regular Season` or `Playoffs`)
* **Tracked Fields:** `PlayerEfficiency`, `PlayerDouble-Double`, `PlayerTriple-Double`, `PlayerPossession`, `PlayerAssistsRatio`, `PlayerTurnoverRatio`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`
* **Summary Metrics & Sample Highlights (LeBron James View):** Tracks `Efficiency`, `Double-Double`, and `Triple-Double` across `2003–2004` through `2024–2025`—such as peak `Double-Double` count of `67` (`2017–2018`) and `52` (`2016–2017`), peak `Triple-Double` count of `22` (`2017–2018`) and `16` (`2016–2017`), and `Efficiency` reaching `34` (`2017–2018`) and `33` (`2009–2010`)[cite: 5, 6, 16, 17, 32]

### 7. Team Performance (Team View — Example: 76ers)
* **Active Slicers:** `Team Name` (`Home Team`, e.g., `76ers`, `Bobcats`, `Bucks`, `Bullets`, `Bulls`, `Cavaliers`, `Celtics`, `Clippers`) and `GameType` (`Playoffs`, `Regular Season`)
* **Tracked Fields (`TeamPerformance` View):**
  * **Game & Team Context:** `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `HomeTeamID`, `HomeTeamName`, `HomeTeamCity`, `AwayTeamID`, `AwayTeamCity`, `AwayTeamName`, `HomeTeamScore`, `AwayTeamScore`, `Winner`, `PointDifferential`, `HomeTeamNumMinutes`, `AwayTeamNumMinutes`, `HomeTeamPlusMinusPoints`, `OpponentPlusMinusPoints`
  * **Scoring & Shooting:** `Score`, `TwoPointsMade`, `ThreePointersMade`, `FreeThrowsMade`, `HomeTeamFieldGoalsAttempted`, `HomeTeamFieldGoalsMade`, `HomeTeamMissedFieldGoals`, `HomeTeamFieldGoalsPercentage`, `HomeTeamThreePointersAttempted`, `HomeTeamThreePointersMade`, `HomeTeamMissedThreePointers`, `HomeTeamThreePointsPercentage`, `HomeTeamFreeThrowsAttempted`, `HomeTeamFreeThrowsMade`, `HomeTeamMissedFreeThrows`, `HomeTeamFreeThrowsPercentage`, `AwayTeamFieldGoalsAttempted`, `AwayTeamFieldGoalsMade`, `AwayTeamMissedFieldGoals`, `AwayTeamFieldGoalsPercentage`, `AwayTeamThreePointsAttempted`, `AwayTeamThreePointsMade`, `AwayTeamMissedThreePointers`, `AwayTeamThreePointsPercentage`, `AwayTeamFreeThrowsAttempted`, `HomeTeamFreeThrowsMade`, `AwayTeamFreeThrowsMade`, `AwayTeamMissedFreeThrows`, `AwayTeamFreeThrowsPercentage`, `AwayTeam2PointMade`
  * **Playmaking, Defense, Rebounding & Discipline:** `Assists`, `AwayTeamAssists`, `Blocks`, `AwayTeamBlocks`, `Steals`, `AwayTeamSteals`, `ReboundsDefensive`, `ReboundsOffensive`, `ReboundsTotal`, `AwayTeamReboundsDefensive`, `AwayTeamReboundsOffensive`, `AwayTeamReboundsTotal`, `ReboundsPercentage`, `AwayTeamReboundsPercentage`, `FoulsPersonal`, `AwayTeamFoulsPersonal`, `Turnovers`, `AwayTeamTurnovers`
  * **Pace, Efficiency & Ratings:** `HomeTeamPossessions`, `AwayTeamPossessions`, `PACE`, `AwayTeamPace`, `OffensiveEfficiency`, `DefensiveEfficiency`, `HomeTeamOffensiveEfficiency`, `AwayTeamOffensiveEfficiency`, `HomeTeamDefensiveEfficiency`, `AwayTeamDefensiveEfficiency`, `NetRating`, `HomeTeamNetRating`, `AwayTeamNetRating`, `TurnOverRatio`, `HomeTeamTurnOverRatio`, `AwayTeamTurnOverRatio`, `AssistsToTurnOverRatio`, `HomeTeamAssistsToTurnOverRatio`, `AwayTeamAssistsToTurnOverRatio`, `TrueShootingPercentag`, `HomeTeamTrueShootingPercentag`, `AwayTeamTrueShootingPercentage`, `EffectiveFieldGoalsPercentage`, `HomeTeamEffectiveFieldGoalsPercentage`, `AwayTeamEffectiveFieldGoalsPercentage`, `FreeThrowsRate`, `HomeTeamFreeThrowsRate`, `AwayTeamFreeThrowsRate`, `ThreePointsRate`, `HomeTeamThreePointsRate`, `AwayTeamThreePointsRate`, `OffensivReboundPercentage`, `HomeTeamOffensivReboundPercentage`, `AwayTeamOffensivReboundPercentage`, `DefensiveReboundPercentage`, `HomeTeamDefensiveReboundPercentage`, `AwayTeamDefensiveReboundPercentage`, `AssistsRatio`, `HomeTeamAssistsRatio`, `AwayTeamAssistsRatio`, `AssistsPercentage`, `HomeTeamAssistsPercentage`, `AwayTeamAssistsPercentage`, `StateImpact`, `HomeTeamStateImpact`, `AwayTeamStateImpact`, `PIE`, `HomeTeamPIE`, `AwayTeamPIE`
* **Summary Metrics & Sample Highlights (76ers View):** Across `1983–1984` (`Score`: `4532`, `Assists`: `1085`, `NetRating`: `5.18`, `PIE`: `0.55`) and `1984–1985` (`Score`: `4776`, `Assists`: `1110`, `NetRating`: `8.04`, `PIE`: `0.55`), with `NetRating` reaching `11.42` in `1989–1990` and `OffensiveEfficiency` reaching `119.38` in `1989–1990`[cite: 21, 22, 23, 24, 25, 26, 27]
---

## 🖼️ Screenshots

* **Player Defense Performance:** Compares season-by-season `Blocks`, `Steals`, `Rebounds Defensive`, `Rebounds Offensive`, and `Total Rebounds` across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Defense Performance](./Screenshots/Player%20Defense%20Performance.jpg)

* **Player Games Summary:** Tracks seasonal `Game Played`, `Points`, `Minutes Played`, `Win`, and `PlusMinusPoints` from `2003–2004` to `2024–2025` (example: LeBron James).

![Player Games Summary](./Screenshots/Player%20Games%20Summary.jpg)

* **Player Mistakes And Discipline:** Displays seasonal `Fouls Personal` alongside `Turnover Ratio` trends across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Mistakes And Discipline](./Screenshots/Player%20Mistakes%20And%20Discipline.jpg)

* **Player Offensive Performance:** Visualizes scoring, shooting efficiency (`EffectiveFieldGoalPercentage`, `TrueShootingPercentage`), `Turnovers`, `Offensive Rating`, and `Fantasy Points` across seasons (example: LeBron James).

![Player Offensive Performance](./Screenshots/Player%20Offensive%20Performance.jpg)

* **Player Performance Metrics:** Tracks seasonal `Efficiency`, `Double-Double`, and `Triple-Double` counts from `2003–2004` through `2024–2025` (example: LeBron James).

![Player Performance Metrics](./Screenshots/Player%20Performance%20Metrics.jpg)

* **Player Play Making Performance:** Shows season-by-season `Assists`, `Assist To Turnover Ratio`, and `Assists Ratio` across `2003–2004` through `2024–2025` (example: LeBron James).

![Player Play Making Performance](./Screenshots/Player%20Play%20Making%20Performance%20.jpg)

---

## 📋 Schema Reference

### Player Performance Schema
`PersonalID`, `PlayerName`, `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `PlayerTeamName`, `PlayerTeamID`, `OpponentTeamName`, `OpponentTeamID`, `PlayerWin`, `PlayerHome`, `PlayerNumMinutes`, `PlayerPoints`, `PlayerAssists`, `PlayerBlocks`, `PlayerSteals`, `PlayerFieldGoalsAttempted`, `PlayerFieldGoalsMade`, `PlayerFieldGoalsPercentage`, `PlayerFieldGoalsMissed`, `PlayerThreePointersAttempted`, `PlayerThreePointersMade`, `PlayerThreePointersPercentage`, `PlayerThreePointersMissed`, `PlayerFreeThrowsAttempted`, `PlayerFreeThrowsMade`, `PlayerMissedFreeThrows`, `PlayerFreeThrowsPercentage`, `Player2PointsMade`, `PlayerReboundsDefensive`, `PlayerReboundsOffensive`, `PlayerReboundsTotal`, `PlayerFoulsPersonal`, `PlayerTurnovers`, `PlayerPlusMinusPoints`, `PlayerPossession`, `PlayerAssistToTurnoverRatio`, `PlayerAssistsRatio`, `PlayerTurnoverRatio`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`, `PlayerEfficiency`, `PlayerDouble-Double`, `PlayerTriple-Double`

### Team / Game Schema
`GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `HomeTeamID`, `HomeTeamName`, `HomeTeamCity`, `AwayTeamID`, `AwayTeamCity`, `AwayTeamName`, `HomeTeamScore`, `AwayTeamScore`, `Winner`, `HomeTeamAssists`, `AwayTeamAssists`, `HomeTeamBlocks`, `AwayTeamBlocks`, `HomeTeamSteals`, `AwayTeamSteals`, `HomeTeamFieldGoalsAttempted`, `HomeTeamFieldGoalsMade`, `HomeTeamMissedFieldGoals`, `HomeTeamFieldGoalsPercentage`, `HomeTeamThreePointersAttempted`, `HomeTeamThreePointsAttempted`, `HomeTeamThreePointersMade`, `HomeTeamThreePointersMade`, `HomeTeamMissedThreePointers`, `HomeTeamMissedThreePointers`, `HomeTeamThreePointsPercentage`, `HomeTeamThreePointsPercentage`, `HomeTeamFreeThrowsAttempted`, `HomeTeamFreeThrowsMade`, `HomeTeamFreeThrowsMade`, `HomeTeamMissedFreeThrows`, `HomeTeamFreeThrowsPercentage`, `HomeTeam2PointsMade`, `HomeTeam2PointMade`, `HomeTeamReboundsDefensive`, `HomeTeamReboundsOffensive`, `HomeTeamReboundsTotal`, `HomeTeamReboundsPercentage`, `HomeTeamFoulsPersonal`, `HomeTeamTurnovers`, `HomeTeamPlusMinusPoints`, `OpponentPlusMinusPoints`, `HomeTeamNumMinutes`, `AwayTeamNumMinutes`, `HomeTeamPossessions`, `HomeTeamOffensiveEfficiency`, `HomeTeamDefensiveEfficiency`, `HomeTeamNetRating`, `HomeTeamTurnOverRatio`, `HomeTeamAssistsToTurnOverRatio`, `PointDifferential `, `HomeTeamTrueShootingPercentag`, `AwayTeamTrueShootingPercentage`, `HomeTeamEffectiveFieldGoalsPercentage`, `AwayTeamEffectiveFieldGoalsPercentage`, `HomeTeamFreeThrowsRate`, `HomeTeamThreePointsRate`, `HomeTeamPACE`, `AwayTeamPace`, `HomeTeamOffensivReboundPercentage`, `HomeTeamDefensiveReboundPercentage`, `HomeTeamAssistsRatio`, `HomeTeamAssistsPercentage`, `HomeTeamStateImpact`, `AwayTeamStateImpact`, `HomeTeamPIE`, `AwayTeamPIE`

---

## 📝 Data & Workbook Notes
* **Active Filters:** Displayed numbers and charts reflect active slicer selections—specifically `Player Name` + `Game Type` for Player Performance views (example: **LeBron James**) and `Team Name` + `Game Type` for Team Performance views (example: **76ers**)
* **Workbook Naming & Original Headers:** Several worksheet names and column headers in the workbook retain their original labels (such as `PlayerMistakesAndDisciplinChart`, `PlayerPerformaceStatistics`, `TrueShootingPercentag`, `OffensivReboundPercentage`, and `StateImpact`)

---

## 🚀 Usage
1. Open the `NBA Data` Excel workbook (`.xlsx`) in Microsoft Excel
2. Navigate between the summary, data, and chart worksheets using the bottom sheet tabs
3. Use the slicers (`Player Name` and `Game Type` for Player Performance; `Team Name` and `Game Type` for Team Performance) to filter across `Regular Season` and `Playoffs`
