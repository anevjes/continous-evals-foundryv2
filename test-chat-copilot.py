import os
import json
import requests
from dotenv import load_dotenv
from azure.core.exceptions import ClientAuthenticationError
from azure.identity import InteractiveBrowserCredential

load_dotenv()

# -------------------------------------------------------------------------
# Prerequisites:
# 1. Define AZURE_CLIENT_ID and AZURE_TENANT_ID in your .env file.
#    These correspond to your App Registration in Entra ID that has the 
#    Copilot Chat permissions configured.
# 2. The app/user requires the extensive set of permissions mandated by the
#    Microsoft 365 Copilot Chat API (Delegated permissions):
#    - Sites.Read.All
#    - Mail.Read
#    - People.Read.All
#    - OnlineMeetingTranscript.Read.All
#    - Chat.Read
#    - ChannelMessage.Read.All
#    - ExternalItem.Read.All
#    (Ensure you have granted Admin Consent if required for these scopes)
# 3. This API is in BETA and subject to change.
# -------------------------------------------------------------------------

def get_graph_token():
    print("[1/4] Acquiring Graph API Token (Interactive Flow)...")
    
    client_id = os.environ.get("AZURE_CLIENT_ID")
    tenant_id = os.environ.get("AZURE_TENANT_ID")
    redirect_uri = os.environ.get("AZURE_REDIRECT_URI", "http://localhost")
    
    if not client_id:
        raise ValueError("Missing AZURE_CLIENT_ID in environment variables. Please add it to your .env file.")
    
    # Use InteractiveBrowserCredential to log in the user, but attributed to 
    # the specific App Registration (Client ID) that holds the permissions.
    # Note: Ensure the App Registration is configured as a "Public Client" 
    # (Mobile & Desktop applications) in Entra ID with a Redirect URI of http://localhost
    cred = InteractiveBrowserCredential(
        client_id=client_id,
        tenant_id=tenant_id,
        redirect_uri=redirect_uri
    )
    
    # Scopes required for Copilot Chat (delegated flow)
    # Using /.default requests all pre-configured permissions on the App Registration
    try:
        token = cred.get_token("https://graph.microsoft.com/.default")
        return token.token
    except ClientAuthenticationError as e:
        # Catch common configuration error AADSTS7000218: 
        # "The request body must contain the following parameter: 'client_assertion' or 'client_secret'"
        if "7000218" in str(e):
            print("\n" + "="*80)
            print("ERROR: Public Client Flow NOT Enabled")
            print("="*80)
            print("The App Registration is configured as a 'Confidential Client' (Web App) but\n"
                  "this script allows user login as a 'Public Client' (Mobile/Desktop App).")
            print("\nTo fix this:")
            print("1. Go to Azure Portal > App Registrations > Your App")
            print("2. Navigate to 'Authentication'")
            print("3. Scroll to 'Advanced settings' > 'Allow public client flows'")
            print("4. Toggle it to 'Yes' and click Save.")
            print("="*80 + "\n")
        raise e

def create_conversation(access_token):
    print("[2/4] Creating new Copilot Conversation...")
    url = "https://graph.microsoft.com/beta/copilot/conversations"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    # POST to create a new conversation
    response = requests.post(url, headers=headers, json={})
    
    if response.status_code == 201:
        data = response.json()
        conv_id = data.get("id")
        print(f"      Conversation Created. ID: {conv_id}")
        return conv_id
    else:
        print(f"Error creating conversation: {response.status_code} - {response.text}")
        exit(1)

def send_chat_message(access_token, conversation_id, user_query):
    print(f"[3/4] Sending Query to Copilot: '{user_query}'...")
    url = f"https://graph.microsoft.com/beta/copilot/conversations/{conversation_id}/chat"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    payload = {
        "message": {
            "text": user_query
        },
        # locationHint is often required
        "locationHint": {
            "timeZone": "America/New_York" 
        }
    }
    
    response = requests.post(url, headers=headers, json=payload)
    
    if response.status_code == 200:
        return response.json()
    else:
        print(f"Error sending message: {response.status_code} - {response.text}")
        return None

def main():
    try:
        token = get_graph_token()
        
        # Step 1: Create a conversation
        # NOTE: If consistent conversation history is needed, you might store and reuse this ID.
        conv_id = create_conversation(token)
        
        # Step 2: Ask questions

        query = "What is the status of my inbox?"
        
        result = send_chat_message(token, conv_id, query)
        
        if result:
            print("[4/4] parsing Response...")
            # The response contains a list of messages (history + new response)
            # We look for the last message from the assistant/model
            messages = result.get("messages", [])
            for msg in reversed(messages):
                # The response text is usually in the last message
                if "text" in msg and msg.get("text"):
                    print("\n--- COPILOT RESPONSE ---")
                    print(msg["text"])
                    
                    # Check for citations/attributions
                    if "attributions" in msg and msg["attributions"]:
                        print("\n[Citations]")
                        for attr in msg["attributions"]:
                            if attr.get("attributionType") == "citation":
                                print(f"- {attr.get('providerDisplayName')}: {attr.get('seeMoreWebUrl')}")
                    break

    except Exception as e:
        print(f"An error occurred: {str(e)}")

if __name__ == "__main__":
    main()
