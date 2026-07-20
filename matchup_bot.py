# Discord bot that watches a Challonge tournament and pings players
# when their match is ready to be played.
#
# Required packages:
# pip install -r requirements.txt
#
# Required environment variables:
#   DISCORD_TOKEN      - bot token from https://discord.com/developers/applications
#   CHALLONGE_USERNAME - your challonge.com username
#   CHALLONGE_API_KEY  - API key from https://challonge.com/settings/developer

import difflib
import json
import logging
import os
import re
from pathlib import Path
from typing import Optional

import aiohttp
import discord
from discord import app_commands
from discord.ext import tasks

CHALLONGE_API = "https://api.challonge.com/v1"
STATE_FILE = Path(__file__).with_name("bot_state.json")
POLL_SECONDS = 60

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("matchup_bot")

#####################################################
# Per-guild settings are kept in a small JSON file so the bot
# remembers tournaments and name links across restarts.
# {
#   "guilds": {
#     "<guild id>": {
#       "tournament": "challonge-slug",
#       "channel_id": 1234,
#       "links": {"challonge name (lowercase)": discord_user_id},
#       "announced": [match ids already pinged]
#     }
#   }
# }


def load_state():
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text())
    return {"guilds": {}}


def save_state(state):
    STATE_FILE.write_text(json.dumps(state, indent=2))


def guild_config(state, guild_id):
    return state["guilds"].setdefault(
        str(guild_id), {"tournament": None, "channel_id": None, "links": {}, "announced": []}
    )
#####################################################


# Challonge accepts either a plain slug (challonge.com/myslug -> "myslug")
# or "subdomain-myslug" for tournaments hosted on a community subdomain.
def parse_tournament(value):
    value = value.strip()
    m = re.match(r"https?://(?:([\w-]+)\.)?challonge\.com/(?:[a-z]{2}/)?([\w-]+)", value)
    if m:
        subdomain, slug = m.groups()
        if subdomain and subdomain != "www":
            return f"{subdomain}-{slug}"
        return slug
    return value
#####################################################


class ChallongeClient:
    def __init__(self, username, api_key):
        self.auth = aiohttp.BasicAuth(username, api_key)
        self.session = None

    async def _get(self, path, **params):
        if self.session is None:
            self.session = aiohttp.ClientSession(auth=self.auth)
        async with self.session.get(f"{CHALLONGE_API}{path}", params=params) as resp:
            resp.raise_for_status()
            return await resp.json()

    async def tournament(self, slug):
        data = await self._get(f"/tournaments/{slug}.json")
        return data["tournament"]

    async def participants(self, slug):
        data = await self._get(f"/tournaments/{slug}/participants.json")
        return [p["participant"] for p in data]

    async def open_matches(self, slug):
        data = await self._get(f"/tournaments/{slug}/matches.json", state="open")
        return [m["match"] for m in data]

    async def close(self):
        if self.session is not None:
            await self.session.close()
#####################################################


# Matches reference participants by id, and during group stages they use
# separate "group player" ids, so map every known id back to the participant.
def participant_map(participants):
    by_id = {}
    for p in participants:
        by_id[p["id"]] = p
        for gid in p.get("group_player_ids") or []:
            by_id[gid] = p
    return by_id


def display_name(participant):
    return participant.get("display_name") or participant.get("name") or "???"


# "**Name** (@mention)" if the player linked their Discord, otherwise "**Name**"
def player_text(participant, links):
    if participant is None:
        return "???"
    name = display_name(participant)
    user_id = links.get(name.lower())
    if user_id:
        return f"**{name}** (<@{user_id}>)"
    return f"**{name}**"


def round_text(match):
    rnd = match.get("round")
    if rnd is None:
        return "Match"
    if rnd < 0:
        return f"Losers round {-rnd}"
    return f"Round {rnd}"


def match_line(match, by_id, links):
    p1 = by_id.get(match.get("player1_id"))
    p2 = by_id.get(match.get("player2_id"))
    return f"{round_text(match)}: {player_text(p1, links)} vs {player_text(p2, links)}"
#####################################################


class MatchupBot(discord.Client):
    def __init__(self, challonge):
        super().__init__(intents=discord.Intents.default())
        self.tree = app_commands.CommandTree(self)
        self.challonge = challonge
        self.state = load_state()

    async def setup_hook(self):
        await self.tree.sync()
        self.poll.start()

    async def on_ready(self):
        log.info("Logged in as %s", self.user)

    # The main loop: every POLL_SECONDS, look for matches that just became
    # "open" on Challonge and ping the players in the configured channel.
    @tasks.loop(seconds=POLL_SECONDS)
    async def poll(self):
        changed = False
        for guild_id, cfg in self.state["guilds"].items():
            if not cfg.get("tournament") or not cfg.get("channel_id"):
                continue
            try:
                matches = await self.challonge.open_matches(cfg["tournament"])
                new = [m for m in matches if m["id"] not in cfg["announced"]]
                if not new:
                    continue
                by_id = participant_map(await self.challonge.participants(cfg["tournament"]))
                channel = self.get_channel(cfg["channel_id"])
                if channel is None:
                    log.warning("Channel %s not found for guild %s", cfg["channel_id"], guild_id)
                    continue
                for match in new:
                    await channel.send(
                        f"🎴 **Match ready!** {match_line(match, by_id, cfg['links'])}\n"
                        "Play your game, then report the score on Challonge."
                    )
                    cfg["announced"].append(match["id"])
                    changed = True
            except Exception:
                log.exception("Poll failed for guild %s", guild_id)
        if changed:
            save_state(self.state)

    @poll.before_loop
    async def before_poll(self):
        await self.wait_until_ready()

    async def close(self):
        self.poll.cancel()
        await self.challonge.close()
        await super().close()
#####################################################


def register_commands(bot):
    @bot.tree.command(description="Watch a Challonge tournament and announce matchups here")
    @app_commands.describe(
        tournament="Challonge URL or slug (e.g. https://challonge.com/mytourney)",
        channel="Channel to announce matchups in (defaults to this one)",
    )
    @app_commands.default_permissions(manage_guild=True)
    @app_commands.guild_only()
    async def watch(
        interaction: discord.Interaction,
        tournament: str,
        channel: Optional[discord.TextChannel] = None,
    ):
        await interaction.response.defer()
        slug = parse_tournament(tournament)
        try:
            info = await bot.challonge.tournament(slug)
        except aiohttp.ClientResponseError as e:
            await interaction.followup.send(
                f"Couldn't find that tournament on Challonge (HTTP {e.status}). "
                "Double-check the URL/slug and that your API key can see it."
            )
            return
        cfg = guild_config(bot.state, interaction.guild_id)
        if cfg["tournament"] != slug:
            cfg["announced"] = []
        cfg["tournament"] = slug
        cfg["channel_id"] = (channel or interaction.channel).id
        save_state(bot.state)
        await interaction.followup.send(
            f"Now watching **{info['name']}** — I'll announce new matchups in "
            f"<#{cfg['channel_id']}>. Players: use `/link` so I can @ you!"
        )

    @bot.tree.command(description="Stop watching the current tournament")
    @app_commands.default_permissions(manage_guild=True)
    @app_commands.guild_only()
    async def unwatch(interaction: discord.Interaction):
        cfg = guild_config(bot.state, interaction.guild_id)
        cfg["tournament"] = None
        cfg["announced"] = []
        save_state(bot.state)
        await interaction.response.send_message("Stopped watching. Use `/watch` to start again.")

    @bot.tree.command(description="Link your Discord account to your Challonge player name")
    @app_commands.describe(challonge_name="Your name as it appears in the Challonge bracket")
    @app_commands.guild_only()
    async def link(interaction: discord.Interaction, challonge_name: str):
        await interaction.response.defer(ephemeral=True)
        cfg = guild_config(bot.state, interaction.guild_id)
        if not cfg["tournament"]:
            await interaction.followup.send("No tournament is being watched yet — ask an admin to run `/watch`.")
            return
        participants = await bot.challonge.participants(cfg["tournament"])
        names = [display_name(p) for p in participants]
        wanted = challonge_name.strip().lower()
        exact = [n for n in names if n.lower() == wanted]
        if not exact:
            close = difflib.get_close_matches(challonge_name, names, n=3, cutoff=0.4)
            hint = f" Did you mean: {', '.join(close)}?" if close else ""
            await interaction.followup.send(f"No player named **{challonge_name}** in the bracket.{hint}")
            return
        # One Discord account per player: drop any previous link for this user
        cfg["links"] = {k: v for k, v in cfg["links"].items() if v != interaction.user.id}
        cfg["links"][exact[0].lower()] = interaction.user.id
        save_state(bot.state)
        await interaction.followup.send(f"Linked you to **{exact[0]}** — you'll be pinged when your match is ready.")

    @bot.tree.command(description="Unlink your Discord account from the bracket")
    @app_commands.guild_only()
    async def unlink(interaction: discord.Interaction):
        cfg = guild_config(bot.state, interaction.guild_id)
        cfg["links"] = {k: v for k, v in cfg["links"].items() if v != interaction.user.id}
        save_state(bot.state)
        await interaction.response.send_message("Unlinked.", ephemeral=True)

    @bot.tree.command(description="List all matches that are ready to play right now")
    @app_commands.guild_only()
    async def matches(interaction: discord.Interaction):
        await interaction.response.defer()
        cfg = guild_config(bot.state, interaction.guild_id)
        if not cfg["tournament"]:
            await interaction.followup.send("No tournament is being watched yet — ask an admin to run `/watch`.")
            return
        open_matches = await bot.challonge.open_matches(cfg["tournament"])
        if not open_matches:
            await interaction.followup.send("No matches are ready right now.")
            return
        by_id = participant_map(await bot.challonge.participants(cfg["tournament"]))
        lines = [match_line(m, by_id, cfg["links"]) for m in open_matches]
        await interaction.followup.send(
            "**Open matches:**\n" + "\n".join(lines),
            allowed_mentions=discord.AllowedMentions.none(),
        )

    @bot.tree.command(description="Show your current matchup, if you have one")
    @app_commands.guild_only()
    async def mymatch(interaction: discord.Interaction):
        await interaction.response.defer(ephemeral=True)
        cfg = guild_config(bot.state, interaction.guild_id)
        if not cfg["tournament"]:
            await interaction.followup.send("No tournament is being watched yet — ask an admin to run `/watch`.")
            return
        linked = [name for name, uid in cfg["links"].items() if uid == interaction.user.id]
        if not linked:
            await interaction.followup.send("You haven't linked a Challonge name yet — use `/link` first.")
            return
        by_id = participant_map(await bot.challonge.participants(cfg["tournament"]))
        for match in await bot.challonge.open_matches(cfg["tournament"]):
            players = [by_id.get(match.get("player1_id")), by_id.get(match.get("player2_id"))]
            if any(p is not None and display_name(p).lower() in linked for p in players):
                await interaction.followup.send(match_line(match, by_id, cfg["links"]))
                return
        await interaction.followup.send("You have no match ready right now — you're waiting on other results.")


def main():
    token = os.environ.get("DISCORD_TOKEN")
    challonge_user = os.environ.get("CHALLONGE_USERNAME")
    challonge_key = os.environ.get("CHALLONGE_API_KEY")
    missing = [
        name
        for name, value in [
            ("DISCORD_TOKEN", token),
            ("CHALLONGE_USERNAME", challonge_user),
            ("CHALLONGE_API_KEY", challonge_key),
        ]
        if not value
    ]
    if missing:
        raise SystemExit(f"Missing environment variables: {', '.join(missing)}")

    bot = MatchupBot(ChallongeClient(challonge_user, challonge_key))
    register_commands(bot)
    bot.run(token)


if __name__ == "__main__":
    main()
