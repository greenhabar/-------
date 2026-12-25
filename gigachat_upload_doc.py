from gigachat import GigaChat
from gigachat.models import Chat, Messages, MessagesRole
import os

import base64

client_id = "9b896c28-1c9a-4cb4-9faf-be6dbbefa407"
secret = "fc9f067f-d817-408e-9fb1-64d15c5a1508"

# Формируем строку и кодируем в Base64
credentials_string = f"{client_id}:{secret}"
encoded_credentials = base64.b64encode(credentials_string.encode()).decode()


def giga_upload(file, prompt, model):
    with GigaChat(
        credentials=encoded_credentials,
        scope="GIGACHAT_API_PERS",
        verify_ssl_certs=False,   # для прода лучше поставить Russian Trusted Root CA
        model=model,
        timeout=300
    ) as giga:
        with open(file, "rb") as f:
           uploaded = giga.upload_file(f)
        resp = giga.chat(Chat(
            messages=[Messages(
                role=MessagesRole.USER,
                content=prompt,
                attachments=[uploaded.id_],
            )],
            temperature=0.1,
        ))
        result_tz = resp.choices[0].message.content
        return result_tz