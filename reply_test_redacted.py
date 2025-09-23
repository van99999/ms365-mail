from office365.graph_client import GraphClient
from office365.outlook.mail.item_body import ItemBody

import base64
import os

def send_email_with_attachment():
    # Azure AD application credentials
    client_id = "YOUR_CLIENT_ID"
    client_secret = "YOUR_CLIENT_SECRET"
    tenant_id = "YOUR_TENANT"
    
    # Initialize Graph client using the recommended method
    client = GraphClient(tenant=tenant_id).with_client_secret(
        client_id=client_id,
        client_secret=client_secret
    )
    
    sender_email = "YOUR_SENDER_EMAIL"  # 需要指定发送者邮箱
    target_email = "YOUR_TARGET_EMAIL"
    query = f"contains(subject, 'Sample') and from/emailAddress/address eq '{target_email}'"
    # Retrieve the latest 10 messages from the sender's mailbox
    messages = client.users[sender_email].messages.filter(query).top(10).get().execute_query()

    print(f"Retrieved {len(messages)} messages.")
    for msg in messages:
        print(f"Subject: {msg.subject}")
    first_message = messages[-1]  # Get the most recent message

    html_path = "Mail.html"
    # HTML content
    html_body = open(html_path, "r", encoding="utf-8").read()

    message_body = ItemBody.html(html_body)
    # Prepare attachment
    attachment_path = "Attachment.pdf"
    attachment_name = os.path.basename(attachment_path)

    # Read and encode attachment
    with open(attachment_path, "rb") as file:
        attachment_content = base64.b64encode(file.read()).decode('utf-8')

    #reply_message = first_message.reply(comment="OK")
    #reply_message.execute_query()
    reply_message = client.users[sender_email].messages.add(
            subject=first_message.subject,
            body=message_body,
            to_recipients=[first_message.get_property("from").emailAddress],
        ).add_file_attachment(
            attachment_name, content_type="application/pdf", base64_content=attachment_content
        ).execute_query()
    reply_message.send().execute_query()
    #reply_message.execute_query()
    print(first_message.get_property("from").emailAddress)
    print(first_message.get_property("conversation_id"))
    print(reply_message.get_property("body"))

    
if __name__ == "__main__":
    send_email_with_attachment()