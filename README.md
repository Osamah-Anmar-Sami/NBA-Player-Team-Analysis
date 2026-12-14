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

## 📊 What You’ll Find & Key Metrics Tracked (Sections 1–6)

Sections **1–5** reflect dynamic Player Performance views filtered by `Player Name` and `Game Type` (example: **LeBron James**), while **Section 6** covers Team Performance (`TeamPerformance`) filtered by `Team Name` and `Game Type` (example: **76ers**).

### 1. Player Game Summary (Example: LeBron James)
* **Tracked Fields:** `GameID`, `GameDate`, `Month`, `Day Of Week`, `Year`, `Season`, `GameType`, `PlayerTeamName`, `OpponentTeamName`, `PlayerHome`, `PlayerWin`, `PlayerNumMinutes`, `PlayerPoints`, `PlayerPlusMinusPoints`
* **Example Highlights (LeBron James View):** Peak `Points` of `2,999` (`2017–2018`) and `2,878` (`2005–2006`), peak `Minutes Played` of `4,034` (`2006–2007`) and `3,937` (`2010–2011`), and peak `Win` count of `77` (`2012–2013`) and `76` (`2008–2009`).

### 2. Player Offensive Performance (Example: LeBron James)
* **Tracked Fields:** `PlayerPoints`, `Player2PointsMade`, `PlayerThreePointersMade`, `PlayerThreePointersAttempted`, `PlayerThreePointersPercentage`, `PlayerThreePointersMissed`, `PlayerFreeThrowsMade`, `PlayerFreeThrowsAttempted`, `PlayerFreeThrowsPercentage`, `PlayerMissedFreeThrows`, `PlayerFieldGoalsMade`, `PlayerFieldGoalsAttempted`, `PlayerFieldGoalsPercentage`, `PlayerFieldGoalsMissed`, `PlayerTurnovers`, `PlayerEffectiveFieldGoalPercentage`, `PlayerTrueShootingPercentage`, `PlayerFantasyPoints`, `PlayerOffensiveRating`
* **Example Highlights (LeBron James View):** `Points` reaching `2,478` (`2005–2006`), `2,304` (`2008–2009`), and `2,258` (`2009–2010`), with `TrueShootingPercentage` reaching `0.65` in `2012–2013` and `2013–2014`.

### 3. Player Playmaking (Example: LeBron James)
* **Tracked Fields:** `PlayerAssists`, `PlayerAssistToTurnoverRatio`, `PlayerAssistsRatio`, `PlayerPossession`
* **Example Highlights (LeBron James View):** Peak `Assists` of `945` (`2017–2018`) and `787` (`2016–2017`), with high `Assist To Turnover Ratio` values such as `3.57` (`2019–2020`) and `3.21` (`2009–2010`).

### 4. Player Defense Performance (Example: LeBron James)
* **Tracked Fields:** `PlayerBlocks`, `PlayerSteals`, `PlayerReboundsDefensive`, `PlayerReboundsOffensive`, `PlayerReboundsTotal`
* **Example Highlights (LeBron James View):** Peak `Total Rebounds` of `909` (`2017–2018`) and `803` (`2012–2013` and `2016–2017`), alongside `Steals` up to `177` (`2004–2005`) and `Blocks` up to `105` (`2008–2009`).

### 5. Player Mistakes & Discipline (Example: LeBron James)
* **Tracked Fields:** `PlayerFoulsPersonal`, `PlayerTurnovers`, `PlayerTurnoverRatio`, `PlayerAssistToTurnoverRatio`
* **Example Highlights (LeBron James View):** `Fouls Personal` ranging from `225` (`2005–2006`) and `219` (`2010–2011`) down to `80` (`2023–2024`), with `Turnover Ratio` values between `10.447` (`2008–2009`) and `15.830` (`2016–2017`).

### 6. Team Performance (Teams Only — Example: 76ers)
* **Active Slicers:** `Home Team` (e.g., `76ers`, `Bobcats`, `Bucks`, `Bullets`, `Bulls`, `Cavaliers`, `Celtics`, `Clippers`) and `GameType` (`Playoffs`, `Regular Season`).
* **Tracked Team Metrics (`TeamPerformance` View):**
  * **Scoring & Shooting:** `Season`, `Score`, `TwoPointsMade`, `ThreePointersMade`, `FreeThrowsMade`
  * **Playmaking, Defense & Rebounding:** `Assists`, `Blocks`, `Steals`, `ReboundsDefensive`, `ReboundsOffensive`, `ReboundsPercentage`, `FoulsPersonal`, `Turnovers`
  * **Pace, Efficiency & Ratings:** `PACE`, `OffensiveEfficiency`, `DefensiveEfficiency`, `NetRating`, `TurnOverRatio`, `AssistsToTurnOverRatio`, `TrueShootingPercentag`, `EffectiveFieldGoalsPercentage`, `FreeThrowsRate`, `ThreePointsRate`, `OffensivReboundPercentage`, `DefensiveReboundPercentage`, `AssistsRatio`, `AssistsPercentage`, `StateImpact`, `PIE`
* **Example Highlights (76ers View):** Across `1983–1984` (`Score`: `4532`, `Assists`: `1085`, `NetRating`: `5.18`, `PIE`: `0.55`) and `1984–1985` (`Score`: `4776`, `Assists`: `1110`, `NetRating`: `8.04`, `PIE`: `0.55`), with `NetRating` reaching `11.42` in `1989–1990` and `OffensiveEfficiency` reaching `119.38` in `1989–1990`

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
