import os, time, json, urllib.request, urllib.error
token = os.environ["BOT_TOKEN"]
chat_id = int(os.environ["ALLOWED_CHAT_ID"])
base = "https://api.telegram.org/bot" + token + "/"
def api(method, **data):
    req = urllib.request.Request(base + method, json.dumps(data).encode(), {"Content-Type":"application/json"})
    with urllib.request.urlopen(req, timeout=65) as r:
        return json.load(r)["result"]
me = api("getMe")
expected = os.getenv("EXPECTED_BOT_USERNAME","").lstrip("@")
if expected and me["username"].lower() != expected.lower():
    raise SystemExit("Unexpected bot identity")
chat = api("getChat", chat_id=chat_id)
title = os.getenv("EXPECTED_CHAT_TITLE")
if title and chat.get("title") != title:
    raise SystemExit("Unexpected chat title")
member = api("getChatMember", chat_id=chat_id, user_id=me["id"])
if member["status"] != "creator" and not member.get("can_delete_messages"):
    raise SystemExit("Bot needs delete messages permission")
print("Moderator ready", flush=True)
offset = 0
last_health = 0
while True:
    try:
        updates = api("getUpdates", offset=offset, timeout=45, allowed_updates=["message","edited_message"])
        if time.monotonic() - last_health >= 300 or not last_health:
            print("Telegram polling healthy", flush=True)
            last_health = time.monotonic()
        for update in updates:
            msg = update.get("message") or update.get("edited_message") or {}
            doc = msg.get("document") or {}
            archive = doc.get("file_name","").lower().endswith((".zip",".rar",".xls",".xlsx",".xlsm",".xlsb",".xlt",".xltx",".xltm",".xlam",".xla"))
            topic_edit = "forum_topic_edited" in msg
            membership_notice = "new_chat_members" in msg or "left_chat_member" in msg
            if msg.get("chat",{}).get("id") == chat_id and (archive or topic_edit or membership_notice):
                try:
                    api("deleteMessage", chat_id=chat_id, message_id=msg["message_id"])
                    print("Topic edit notice deleted" if topic_edit else "Membership notice deleted" if membership_notice else "Blocked file deleted", flush=True)
                except urllib.error.HTTPError as e:
                    print("Delete failed:", e.code, flush=True)
            offset = update["update_id"] + 1
    except urllib.error.HTTPError as e:
        print("Telegram polling HTTP error:", e.code, flush=True)
        last_health = 0
        time.sleep(10 if e.code in (409, 429) else 5)
    except Exception as e:
        print("Polling error:", type(e).__name__, flush=True)
        last_health = 0
        time.sleep(5)
