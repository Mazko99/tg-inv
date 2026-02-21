from __future__ import annotations

import os
from dotenv import load_dotenv
from telethon import TelegramClient

load_dotenv()

api_id = int(os.getenv("TG_API_ID", "0"))
api_hash = os.getenv("TG_API_HASH", "")
session = os.getenv("TG_SESSION", "sessions/tg_user")

async def main():
    async with TelegramClient(session, api_id, api_hash) as client:
        me = await client.get_me()
        print("ME:", me.id, me.username, "BOT?", getattr(me, "bot", None))

if __name__ == "__main__":
    import asyncio
    asyncio.run(main())
