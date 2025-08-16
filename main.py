import os
import json
import win32com.client
import pandas as pd
from openai import OpenAI
from flask import Flask, render_template, request, jsonify, Response
import pythoncom
from docx import Document
from openai import OpenAIError
import time
import datetime
import requests
import openpyxl
from dotenv import load_dotenv

load_dotenv()



app = Flask(__name__)

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")



client = OpenAI(api_key=OPENAI_API_KEY)

VERIFY_TOKEN = "IRT_TEST"
ACCESS_TOKEN = ''
PHONE_NUMBER_ID = "703573156176962"

# Load Excel file with vendor data
EXCEL_FILE = r""
WHATSAPP_LOG_FILE = r""


def get_vendors_using_ai(service):
    """AI extracts vendors related to the selected service from Excel"""
    df = pd.read_excel(EXCEL_FILE)

    # Convert Excel to JSON format for AI
    excel_data = df.to_json(orient="records")

    # Use OpenAI to find relevant vendors
    prompt = f"""You are an AI that extracts vendor details. 
    Given this vendor data in JSON format:
    {excel_data}

    Extract ONLY the vendors providing '{service}' in **valid JSON format** like:
    [
        {{"vendor_name": "Vendor1", "email": "email1"}},
        {{"vendor_name": "Vendor2", "email": "email2"}}
    ]

    **Return only the JSON. No extra text.**
    """

    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[{"role": "system", "content": "Extract vendors and return only valid JSON."},
                  {"role": "user", "content": prompt}]
    )

    ai_output = response.choices[0].message.content.strip()
    
    # Remove Markdown JSON code block (```json ... ```)
    ai_output = ai_output.replace("```json", "").replace("```", "").strip()

    print(f"📜 AI Raw Output: {ai_output}")

    try:
        vendors_list = json.loads(ai_output)

        # Ensure correct key names
        for vendor in vendors_list:
            if "name" in vendor:
                vendor["vendor_name"] = vendor.pop("name")

        print(f"✅ Extracted Vendors: {vendors_list}")
        return vendors_list

    except json.JSONDecodeError as e:
        print(f"❌ JSON Parsing Error: {e}")
        return []


def log_to_excel(name, wa_id, message, timestamp):
    import datetime
    ts = datetime.datetime.fromtimestamp(int(timestamp)).strftime('%Y-%m-%d %H:%M:%S')

    new_data = {
        "Name": [name],
        "WhatsApp Number": [wa_id],
        "Message": [message],
        "Timestamp": [ts]
    }
    new_df = pd.DataFrame(new_data)

    if os.path.exists(WHATSAPP_LOG_FILE):
        try:
            old_df = pd.read_excel(WHATSAPP_LOG_FILE, engine='openpyxl')  
        except Exception as e:
            print(f"⚠️ Error reading existing Excel file: {e}")
            old_df = pd.DataFrame()  # Start fresh if read fails
        combined_df = pd.concat([old_df, new_df], ignore_index=True)
    else:
        combined_df = new_df

    combined_df.to_excel(WHATSAPP_LOG_FILE, index=False, engine='openpyxl') 
    print("📝 WhatsApp log updated.")


def generate_rfp(company_name, service, budget, timeline, remarks):
    """Generates an AI-created RFP document and saves it as a Word file."""
    prompt = f"""
    Generate a formal Request for Proposal (RFP) document for:
    - Company Name: {company_name}
    - Service Required: {service}
    - Budget: {budget}
    - Timeline: {timeline}
    - Additional Remarks: {remarks}

    The document should be professionally formatted with an introduction, project scope, deliverables, evaluation criteria, and contact details.
    """
    
    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[{"role": "system", "content": "Generate a structured RFP document."},
                  {"role": "user", "content": prompt}]
    )
    rfp_text = response.choices[0].message.content.strip()
    
    # Save to Word file
    doc = Document()
    doc.add_paragraph(rfp_text)
    rfp_filename = f"rfp_{company_name.replace(' ', '_')}.docx"
    rfp_filepath = os.path.join(os.getcwd(), rfp_filename)
    doc.save(rfp_filepath)
    
    print(f"📄 RFP Document saved: {rfp_filepath}")
    return rfp_filepath


def send_email(to_email, subject, body, attachment=None):
    pythoncom.CoInitialize()  # ✅ Ensures COM objects are initialized

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = to_email.strip()  # ✅ Strip spaces to fix "\xa0" issue
        mail.Subject = subject
        mail.Body = body

        if attachment:
            mail.Attachments.Add(attachment)
            print(f"📎 Attached file: {attachment}")

        mail.Send()
        print(f"📧 Email sent successfully to {to_email}")
    except Exception as e:
        print(f"❌ Email Sending Error: {e}")
    finally:
        pythoncom.CoUninitialize()  # ✅ Ensure proper cleanup


@app.route('/')
def index():
    """Render the main Send Emails page"""
    return render_template('index.html')

@app.route("/webhook", methods=["GET", "POST"])
def whatsapp_webhook():
    if request.method == "GET":
        # Webhook verification
        mode = request.args.get("hub.mode")
        token = request.args.get("hub.verify_token")
        challenge = request.args.get("hub.challenge")
        if mode == "subscribe" and token == VERIFY_TOKEN:
            return Response(challenge, status=200)
        return Response("Invalid verify token", status=403)

    if request.method == "POST":
        data = request.get_json()
        print("📩 Webhook Payload:", data)

        try:
            changes = data['entry'][0]['changes'][0]['value']

            if 'messages' in changes:
                contact = changes['contacts'][0]
                message = changes['messages'][0]

                name = contact['profile']['name']
                wa_id = contact['wa_id']
                message_text = message['text']['body']
                timestamp = int(message['timestamp'])

                # ✅ Reply text
                reply_text = f"Hi {name}, we received your message: {message_text}"

                # 🟢 Send reply via WhatsApp
                url = f"https://graph.facebook.com/v19.0/{PHONE_NUMBER_ID}/messages"
                headers = {
                    "Authorization": f"Bearer {ACCESS_TOKEN}",
                    "Content-Type": "application/json"
                }
                payload = {
                    "messaging_product": "whatsapp",
                    "to": wa_id,
                    "type": "text",
                    "text": {"body": reply_text}
                }

                r = requests.post(url, headers=headers, json=payload)
                print("✅ Sent:", r.status_code, r.text)

                # 📝 Log to Excel
                log_to_excel(name, wa_id, message_text, timestamp)

            elif 'statuses' in changes:
                status = changes['statuses'][0]
                print(f"📦 Status Update: Message ID {status['id']} - {status['status']} at {status['timestamp']}")
            else:
                print("⚠️ Neither messages nor statuses found.")

        except Exception as e:
            print("❌ Error handling webhook:", e)

        return jsonify({"status": "ok"})
    

@app.route('/send-email', methods=['POST'])
def send_email_route():
    pythoncom.CoInitialize() 
    """Handles the email sending process"""
    try:
        data = request.form
        company_name = data['company_name']
        service = data['service']
        budget = data['budget']
        timeline = data['timeline']
        remarks = data.get('remarks', '')

        print(f"📥 Received request to send email")
        print(f"📝 Form Data: {company_name}, {service}, {budget}, {timeline}, {remarks}")

        # Generate RFP document
        rfp_filepath = generate_rfp(company_name, service, budget, timeline, remarks)

        # Get vendors from AI processing
        vendors = get_vendors_using_ai(service)

        if not vendors:
            return jsonify({"error": "No vendors found for the selected service"}), 400

        outlook = win32com.client.Dispatch("Outlook.Application")

        # Send email to each vendor
        for vendor in vendors:
            vendor_name = vendor["vendor_name"]
            email = vendor["email"]

            email_body = f"""
            Dear {vendor_name},

            We are {company_name}, seeking proposals for {service}. 
            Budget: {budget}
            Timeline: {timeline}
            Additional Remarks: {remarks}

            Please find attached the RFP document and submit your proposal.

            Best regards,
            {company_name}
            """

            send_email(email, f"Request for Proposal: {service}", email_body, rfp_filepath)
            print(f"📧 Email sent to {vendor_name} ({email})")

        return jsonify({"message": "Emails sent successfully with RFP attachment!"})

    except Exception as e:
        print(f"❌ Error in send_email_route: {e}")
        return jsonify({"error": "Internal Server Error"}), 500

def get_outlook_emails():
    """Retrieve received emails from Outlook with error handling."""
    try:
        pythoncom.CoInitialize()  # Initialize COM for each thread if needed
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6)  # Use named constant if available (olFolderInbox)

        emails = []
        for msg in inbox.Items:
            if msg.Class == 43:  # Use named constant if available (olMail)
                try:  # Handle individual email processing errors
                    email_data = {
                        "subject": msg.Subject,
                        "body": msg.Body,
                        "sender_name": msg.SenderName,
                        "sender_email": msg.SenderEmailAddress,
                        "attachments": [att.FileName for att in msg.Attachments]
                    }
                    emails.append(email_data)
                except Exception as e:
                    print(f"Error processing email: {e}") # Log the error
        return emails
    except Exception as e:
        print(f"Error retrieving emails from Outlook: {e}") # Log the error
        return []  # Return empty list in case of error
    finally:
        pythoncom.CoUninitialize() # Important: Uninitialize COM when done

def summarize_email(email_body):
    """Summarizes long emails with retry logic and better token handling."""
    try:
        # Check for empty email body
        if not email_body:
            return ""

        words = email_body.split()
        if len(words) > 1000:  # Roughly 1000 words (~1500 tokens)
            # Consider chunking for very long emails if summarization is insufficient.
            for attempt in range(3):  # Retry up to 3 times
                try:
                    response = client.chat.completions.create(
                        model="gpt-4o",  # Or another suitable model
                        messages=[
                            {"role": "system", "content": "Summarize the following email, focusing on key details about the proposal."},
                            {"role": "user", "content": email_body}
                        ],
                        temperature = 0.2 # Reduce randomness
                    )
                    return response.choices[0].message.content
                except OpenAIError as e:
                    print(f"OpenAI API error (summarization, attempt {attempt + 1}): {e}") # Log the error
                    if e.http_status == 429:  # Rate limited
                        time.sleep(2 ** attempt)  # Exponential backoff
                    else:
                        return None # Give up if not rate limited
            return "Summarization failed after multiple retries."  # Or handle differently
        return email_body # Return original email body if not too long
    except Exception as e:
        print(f"Error in summarize_email: {e}") # Log the error
        return None

def is_proposal_email(email_body):
    """Checks if email is a proposal with retry logic."""
    try:
        summarized_body = summarize_email(email_body)
        if summarized_body is None:
            return False # Handle summarization failure

        for attempt in range(3):
            try:
                response = client.chat.completions.create(
                    model="gpt-4o",
                    messages=[
                        {"role": "system", "content": "Identify if the following email is a proposal. Answer with only 'yes' or 'no'."},
                        {"role": "user", "content": summarized_body}
                    ],
                    temperature = 0.0 # Force deterministic output
                )
                content = response.choices[0].message.content.lower()
                return "yes" in content # More robust check
            except OpenAIError as e:
                print(f"OpenAI API error (proposal check, attempt {attempt + 1}): {e}") # Log the error
                if e.http_status == 429:
                    time.sleep(2 ** attempt)
                else:
                    return False # Give up if not rate limited
        return False # Return False if all retries fail
    except Exception as e:
        print(f"Error in is_proposal_email: {e}") # Log the error
        return False

def extract_proposal_details(email_body):
    """Extracts proposal details with improved JSON handling and retry logic."""
    try:
        summarized_body = summarize_email(email_body)
        if summarized_body is None:
            return None

        prompt = f"""
        Extract the following details from the email:
        - Vendor Name
        - Service Offered
        - Proposed Cost
        - Timeline

        Email Content:
        {summarized_body}

        Return the results as a JSON object with keys "vendor_name", "service_offered", "proposed_cost", and "timeline".  If a piece of information is not present, use "Unknown".
        """

        for attempt in range(3):
            try:
                response = client.chat.completions.create(
                    model="gpt-4o",
                    messages=[
                        {"role": "system", "content": "Extract structured proposal details from an email and return them as a JSON object."},
                        {"role": "user", "content": prompt}
                    ],
                    temperature = 0.0 # Force deterministic output
                )
                content = response.choices[0].message.content
                try:
                    details = json.loads(content)
                    # Basic validation – adapt as needed:
                    required_keys = ["vendor_name", "service_offered", "proposed_cost", "timeline"]
                    if isinstance(details, dict) and all(key in details for key in required_keys):
                        return details
                    else:
                        print(f"Invalid JSON structure: {details}") # Log the error
                        return None # Or raise an exception
                except json.JSONDecodeError as e:
                    print(f"Invalid JSON returned by OpenAI: {content}, Error: {e}") # Log the error
                    return None # Or raise an exception
            except OpenAIError as e:
                print(f"OpenAI API error (details extraction, attempt {attempt + 1}): {e}") # Log the error
                if e.http_status == 429:
                    time.sleep(2 ** attempt)
                else:
                    return None # Give up if not rate limited
        return None # Return None if all attempts fail
    except Exception as e:
        print(f"Error in extract_proposal_details: {e}") # Log the error
        return None



@app.route('/retrieve-responses', methods=['POST'])
def retrieve_responses():
    selected_service = request.form.get("service")
    emails = get_outlook_emails()
    proposals = []

    if emails: # Only proceed if email retrieval was successful
        for email in emails:
            if is_proposal_email(email["body"]):
                details = extract_proposal_details(email["body"])
                if details and details.get("service_offered", "").lower() == selected_service.lower(): # Use .get to handle missing keys
                    proposals.append({
                        "vendor_name": email["sender_name"],
                        "vendor_email": email["sender_email"],
                        "service": details.get("service_offered", "Unknown"),
                        "proposed_cost": details.get("proposed_cost", "Unknown"),
                        "timeline": details.get("timeline", "Unknown")
                    })

    return jsonify({"responses": proposals})

@app.route('/responses')
def responses():
    return render_template('responses.html')  # Make sure you have responses.html

if __name__ == '__main__':
    app.run(debug=True, threaded=False)
