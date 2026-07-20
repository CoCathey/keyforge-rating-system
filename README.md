# KeyforgeRatingSystem
Early Version of a Player Ranking System for Keyforge using the Elo System

## Discord + Challonge Matchup Bot

`matchup_bot.py` is a Discord bot that watches a Challonge tournament and
pings players in Discord the moment their match is ready to play.

### 1. Get a Challonge API key

1. Log in at [challonge.com](https://challonge.com).
2. Go to **Settings → Developer API** (<https://challonge.com/settings/developer>)
   and copy your API key.

### 2. Create the Discord bot

1. Go to the [Discord Developer Portal](https://discord.com/developers/applications)
   and click **New Application**.
2. In the left sidebar open **Bot**, click **Reset Token**, and copy the token
   (this is your `DISCORD_TOKEN` — keep it secret).
3. In the left sidebar open **OAuth2 → URL Generator**:
   - Scopes: check `bot` and `applications.commands`
   - Bot permissions: check `Send Messages` (and `Mention Everyone` is **not** needed)
4. Open the generated URL in your browser and invite the bot to your server.

### 3. Run the bot

```bash
pip install -r requirements.txt

export DISCORD_TOKEN="your-bot-token"
export CHALLONGE_USERNAME="your-challonge-username"
export CHALLONGE_API_KEY="your-challonge-api-key"

python matchup_bot.py
```

Settings (watched tournament, name links) are saved to `bot_state.json`, so
the bot picks up where it left off after a restart.

### 4. Use it in Discord

| Command | Who | What it does |
|---|---|---|
| `/watch tournament:<url or slug>` | Admin | Start watching a Challonge tournament; matchups are announced in the current channel (or pass `channel:`) |
| `/unwatch` | Admin | Stop watching |
| `/link challonge_name:<name>` | Players | Link your Discord account to your name in the bracket so the bot can @ you |
| `/unlink` | Players | Remove your link |
| `/matches` | Anyone | List all matches that are ready right now |
| `/mymatch` | Anyone | Show your current matchup |

The bot checks Challonge every 60 seconds. When a match becomes "open"
(both players are decided), it posts something like:

> 🎴 **Match ready!** Round 2: **Alice** (@alice) vs **Bob** (@bob)
> Play your game, then report the score on Challonge.

Players who ran `/link` get a real @-mention (a notification); everyone else
is shown by their bracket name.

Notes:

- Tournaments on a community subdomain (`https://myclub.challonge.com/mytourney`)
  work too — just paste the full URL into `/watch`.
- Group stages / two-stage tournaments are supported.
- Scores are still reported on Challonge itself; the bot only announces matchups.
