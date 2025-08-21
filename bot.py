import discord
from discord.ext import commands
import openpyxl
import os
import json
import re
import requests

# -----------------------
TOKEN = "MTQwODEzMjA0NzA5MjA1NjEwNQ.GvsxJu.QnxfqwStmh1C-T3INT-9e1_wQvOFL7U_84-MKY"  # Replace with your bot token
DEFAULT_CHANNEL_ID = 1396105479696027709  # Replace with default command channel
CONFIG_FILE = "bot_config.json"
# -----------------------

intents = discord.Intents.default()
intents.message_content = True
intents.members = True  # Required for user lookups
bot = commands.Bot(command_prefix="!", intents=intents)

# -----------------------
# CONFIG MANAGEMENT
# -----------------------
def load_config():
    if not os.path.exists(CONFIG_FILE):
        return {"excel_files": [], "keywords": {}, "message_templates": {}, "sheet_channel_links": {}}
    with open(CONFIG_FILE, "r") as f:
        return json.load(f)

def save_config(cfg):
    with open(CONFIG_FILE, "w") as f:
        json.dump(cfg, f, indent=4)

config = load_config()

def get_excel_by_keyword(keyword: str):
    return config.get("keywords", {}).get(keyword)

# -----------------------
# EXCEL HELPERS
# -----------------------
def get_or_create_column(ws, column_name: str):
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == column_name:
            return col
    # Column does not exist, create it
    new_col = ws.max_column + 1
    ws.cell(row=1, column=new_col).value = column_name
    return new_col

def get_all_drivers_in_column(ws, column_name: str):
    col_index = get_or_create_column(ws, column_name)
    drivers = []
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row=row, column=col_index).value
        if val:
            drivers.append(val)
    return drivers

# -----------------------
# BOT EVENTS
# -----------------------
@bot.event
async def on_ready():
    print(f"✅ Logged in as {bot.user}")

# -----------------------
# COMMANDS
# -----------------------
@bot.command()
async def commands(ctx):
    cmds = """
📜 **Available Commands**
- `!add_excel <driver> Under <column> keyword <keyword>` → Add driver to a column
- `!transfer_excel <driver> Under <old_column> to <new_column> keyword <keyword>` → Transfer driver
- `!add_excel_sheet <url>` → Download and register an Excel sheet from a URL
- `!add_keyword <keyword> <excel_file>` → Add keyword for Excel sheet
- `!link_sheet_channel <keyword> <channel_id>` → Link Excel sheet to Discord channel
- `!edit_message <channel_id>: <new_template>` → Edit lineup message template
- `!message_send <message_template> to <channel_id>` → Send custom message
- `!commands` → Show this list
"""
    await ctx.send(cmds)

# -----------------------
# ADD EXCEL SHEET VIA URL
# -----------------------
@bot.command()
async def add_excel_sheet(ctx, url: str):
    try:
        local_filename = url.split("/")[-1]
        if os.path.exists(local_filename):
            await ctx.send(f"⚠️ File `{local_filename}` already exists locally.")
        else:
            r = requests.get(url)
            r.raise_for_status()
            with open(local_filename, "wb") as f:
                f.write(r.content)
            await ctx.send(f"✅ Excel sheet downloaded and added: `{local_filename}`")

        if local_filename not in config["excel_files"]:
            config["excel_files"].append(local_filename)
            save_config(config)
    except Exception as e:
        await ctx.send(f"❌ Failed to download Excel sheet: {e}")

# -----------------------
# ADD KEYWORD
# -----------------------
@bot.command()
async def add_keyword(ctx, keyword: str, excel_file_path: str):
    if not os.path.exists(excel_file_path):
        await ctx.send("❌ Excel file not found. Provide a valid path or downloaded file.")
        return

    config.setdefault("keywords", {})
    config["keywords"][keyword] = excel_file_path
    save_config(config)
    await ctx.send(f"✅ Keyword `{keyword}` associated with `{excel_file_path}`")

# -----------------------
# LINK EXCEL SHEET TO CHANNEL
# -----------------------
@bot.command()
async def link_sheet_channel(ctx, keyword: str, channel_id: int):
    config.setdefault("sheet_channel_links", {})
    config["sheet_channel_links"][keyword] = channel_id
    save_config(config)
    await ctx.send(f"✅ Linked sheet with keyword `{keyword}` to channel <#{channel_id}>")

# -----------------------
# ADD DRIVER
# -----------------------
@bot.command()
async def add_excel(ctx, *, args):
    if ctx.channel.id != DEFAULT_CHANNEL_ID:
        return
    match = re.match(r"(.+) Under (.+) keyword (.+)", args)
    if not match:
        await ctx.send("❌ Invalid format. Use: `!add_excel <driver> Under <column> keyword <keyword>`")
        return

    driver, column_name, keyword = match.groups()
    file = get_excel_by_keyword(keyword)
    if not file:
        await ctx.send(f"⚠️ No Excel sheet associated with keyword `{keyword}`. Use !add_keyword first.")
        return

    wb = openpyxl.load_workbook(file)
    ws = wb.active

    col_index = get_or_create_column(ws, column_name)
    row = 2
    while ws.cell(row=row, column=col_index).value is not None:
        row += 1

    ws.cell(row=row, column=col_index).value = driver
    wb.save(file)

    await ctx.send(f"✅ Added **{driver}** under **{column_name}**")
    await update_lineup_message(ws, keyword, column_name)

# -----------------------
# TRANSFER DRIVER
# -----------------------
@bot.command()
async def transfer_excel(ctx, *, args):
    if ctx.channel.id != DEFAULT_CHANNEL_ID:
        return
    match = re.match(r"(.+) Under (.+) to (.+) keyword (.+)", args)
    if not match:
        await ctx.send("❌ Invalid format. Use: `!transfer_excel <driver> Under <old_column> to <new_column> keyword <keyword>`")
        return

    driver, old_column, new_column, keyword = match.groups()
    file = get_excel_by_keyword(keyword)
    if not file:
        await ctx.send(f"⚠️ No Excel sheet associated with keyword `{keyword}`. Use !add_keyword first.")
        return

    wb = openpyxl.load_workbook(file)
    ws = wb.active

    old_col_index = get_or_create_column(ws, old_column)
    new_col_index = get_or_create_column(ws, new_column)

    # Find driver in old column
    found_row = None
    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=old_col_index).value == driver:
            found_row = row
            break

    if not found_row:
        await ctx.send(f"❌ Driver **{driver}** not found under **{old_column}**")
        return

    ws.cell(row=found_row, column=old_col_index).value = None

    row = 2
    while ws.cell(row=row, column=new_col_index).value is not None:
        row += 1
    ws.cell(row=row, column=new_col_index).value = driver

    wb.save(file)
    await ctx.send(f"🔄 Transferred **{driver}** from **{old_column}** → **{new_column}**")
    await update_lineup_message(ws, keyword, old_column)
    await update_lineup_message(ws, keyword, new_column)

# -----------------------
# EDIT MESSAGE TEMPLATE
# -----------------------
@bot.command()
async def edit_message(ctx, *, args):
    if ": " not in args:
        await ctx.send("❌ Invalid format. Use `!edit_message <channel_id>: <new_template>`")
        return

    channel_id_str, template = args.split(": ", 1)
    channel_id = int(channel_id_str.strip())
    config.setdefault("message_templates", {})
    config["message_templates"][str(channel_id)] = template
    save_config(config)
    await ctx.send(f"✅ Template for channel <#{channel_id}> updated.")

# -----------------------
# SEND CUSTOM MESSAGE
# -----------------------
@bot.command()
async def message_send(ctx, *, args):
    if " to " not in args:
        await ctx.send("❌ Invalid format. Use `!message_send <message_template> to <channel_id>`")
        return

    msg, channel_id_str = args.rsplit(" to ", 1)
    channel_id = int(channel_id_str.strip())
    channel = bot.get_channel(channel_id)
    if not channel:
        await ctx.send("❌ Channel not found or bot has no access.")
        return

    await channel.send(msg)
    await ctx.send(f"✅ Message sent to <#{channel_id}>")

# -----------------------
# UPDATE LINEUP MESSAGE
# -----------------------
async def update_lineup_message(ws, keyword, column_name):
    channel_id = config.get("sheet_channel_links", {}).get(keyword)
    if not channel_id:
        return  # No linked channel

    channel = bot.get_channel(channel_id)
    if not channel:
        return

    template = config.get("message_templates", {}).get(str(channel_id), "**{team_name} Lineup**\n{drivers}")

    # Get drivers from column
    drivers_raw = get_all_drivers_in_column(ws, column_name)
    drivers_clean = []
    for d in drivers_raw:
        d_name = re.sub(r"\(.*?\)", "", d).strip()
        member = discord.utils.find(lambda m: m.name == d_name or m.display_name == d_name, channel.guild.members)
        if member:
            drivers_clean.append(f"{member.mention}")
        else:
            drivers_clean.append(d_name)

    drivers_text = "\n".join(drivers_clean)
    msg_text = template.replace("{team_name}", column_name).replace("{drivers}", drivers_text)

    # Edit previous message if exists
    async for message in channel.history(limit=200):
        if message.author == bot.user and column_name in message.content:
            await message.edit(content=msg_text)
            break
    else:
        await channel.send(msg_text)

# -----------------------
# RUN BOT
# -----------------------
bot.run(TOKEN)