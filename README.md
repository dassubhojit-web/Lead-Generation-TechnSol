# Facebook Lead Ads Exporter

This project exports leads from Meta/Facebook Instant Forms into an Excel workbook.

It uses the official Meta Graph API. It does not log in with a Facebook email/password, because automated Facebook login/scraping is fragile and can violate platform rules.

## Setup

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

Edit `.env` and add:

- `FACEBOOK_ACCESS_TOKEN`: Page or System User access token with lead access.
- `FACEBOOK_PAGE_ID`: your Facebook Page ID, or set `FACEBOOK_FORM_IDS` for specific forms.

If `User-id.txt` contains only a valid access token, the script can use it as a fallback. If it contains an email/password, replace that with an access token or use `.env`.

## Run

Export every lead form on a Page:

```bash
source .venv/bin/activate
python export_facebook_leads.py
```

Export one specific form:

```bash
source .venv/bin/activate
python export_facebook_leads.py --form-id 123456789012345
```

Export leads for the Page/ad link you shared:

```bash
source .venv/bin/activate
python export_facebook_leads.py
```

Choose a file name:

```bash
source .venv/bin/activate
python export_facebook_leads.py --output exports/my_leads.xlsx
```

## Meta Access Notes

The access token generally needs:

- `leads_retrieval`
- Access to the Page that owns the lead form
- Leads Access assigned in Meta Business Manager

If Meta returns a permissions error, confirm the Page, app, token, and Leads Access settings in Meta Business Manager.

## Manual Lead Center fallback

If Meta does not offer `leads_retrieval` or `pages_manage_ads` for your app, export or copy the visible leads from Lead Center into a `.csv` or `.txt` file and run:

```bash
source .venv/bin/activate
python export_facebook_leads.py --manual-input intake_leads.txt
```

For text files, put one lead name per line. For CSV files, keep the first row as headers such as `Name,Email,Phone,Status`.

You can also copy visible text from the Lead Center page and paste it into a `.txt` file. The script ignores common Lead Center UI labels and keeps likely lead names.

## Browser download button fallback

To use the download button in Meta Lead Center:

```bash
source .venv/bin/activate
python download_leads_center.py --manual
```

The script opens Lead Center in a browser profile saved under `.browser-profile`. Log in to Facebook if prompted, click the top download button, choose the export option, and the script saves the downloaded file into `exports/`.

After the first login, future runs can try to click automatically:

```bash
source .venv/bin/activate
python download_leads_center.py
```

## Send Test Email To Exported Leads

Add SMTP settings to `.env`:

```env
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USE_SSL=false
SMTP_USERNAME=your_email@example.com
SMTP_PASSWORD=your_app_password
SMTP_FROM_EMAIL=your_email@example.com
SMTP_FROM_NAME=Your Name
```

Preview recipients from the latest export:

```bash
source .venv/bin/activate
python send_email_from_excel.py
```

Actually send the email body `Hello, This is test email`:

```bash
source .venv/bin/activate
python send_email_from_excel.py --send
```

## Send WhatsApp Message To Exported Leads

Add WhatsApp Cloud API settings to `.env`:

```env
WHATSAPP_PHONE_NUMBER_ID=your_whatsapp_business_phone_number_id
WHATSAPP_ACCESS_TOKEN=your_whatsapp_cloud_api_token
DEFAULT_PHONE_COUNTRY_CODE=1
```

Preview recipients from the latest export:

```bash
source .venv/bin/activate
python send_whatsapp_from_excel.py
```

Send the text message `Hello, This is test email`:

```bash
source .venv/bin/activate
python send_whatsapp_from_excel.py --send
```

For business-initiated WhatsApp messages outside the customer service window, use an approved template:

```bash
python send_whatsapp_from_excel.py --send --template-name your_template_name --template-language en_US
```
