# Mass PPT Maker — Project Rules

## Advent Candle Hymn Rule

1. **No Recommendations**: Never include any `"Light the Advent Candle"` hymns (`light_the_advent_candle_1` through `light_the_advent_candle_5`) in hymn recommendations or suggested hymn pools (such as `LITURGICAL_HYMN_POOLS` and `getSuggestedHymns` in `webapp/index.html`).
2. **Advent-Only Automatic Insertion**: For each week of Advent (1st, 2nd, 3rd, and 4th Sunday of Advent) — and **only** during Advent (never during Christmas, Ordinary Time, Lent, or Easter) — automatically add the corresponding week's `"Light the Advent Candle"` hymn (`assets/light_the_advent_candle_<week>.md`, weeks 1–4) immediately after the Entrance hymn (with a divider slide separating Entrance -> Advent Candle -> Confessio).
3. **Exact 2-Slide Format & Title**:
   - **Slide 1**: Main title/header must be `"Advent Candle"`, displaying only the Advent candle verse relevant to that week.
   - **Slide 2**: Displays only the chorus (with the standard end-of-hymn banner `assets/_assets/_hymn_end_banner.png`).
   - Never add extra verses or additional slides for the Advent Candle hymn.
