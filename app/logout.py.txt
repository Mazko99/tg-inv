from telethon import TelegramClient

api_id = 123456
api_hash = "your_api_hash"

with TelegramClient("tg_inviter", api_id, api_hash) as client:
    client.log_out()
    print("Logged out")
