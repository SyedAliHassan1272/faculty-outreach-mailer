import os, base64, time, random
from html import escape
import pandas as pd
from email.message import EmailMessage
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build

SCOPES = ['https://www.googleapis.com/auth/gmail.send']
DAILY_LIMIT = 300          # number of emails to send in one run
TEST_EMAIL = ''            # put your own email here to test; leave empty to send for real
FILTER_AI = True           # set to False to email every row
START_ROW = 129            # Excel row number to start from
END_ROW = 99999            # Excel row number to stop at
MIN_GAP, MAX_GAP = 20, 40  # random wait between two emails (seconds)
MAX_ERRORS_IN_ROW = 5      # stop the run after this many errors in a row
SRC, PROGRESS, CV = 'China.xlsx', 'China_progress.xlsx', 'CV.pdf'

# Emails are never sent to these addresses (my own)
BLOCKED = {'syed.m.aoon.shah@gmail.com', 'syedalihassann081@gmail.com'}

# Universities whose mail servers block our emails.
# Remove a domain from this set later if you want to try it again.
BLOCKED_DOMAINS = {'njust.edu.cn', 'mail.njust.edu.cn', 'nuist.edu.cn',
                   'jiangnan.edu.cn', 'cqupt.edu.cn', 'cust.edu.cn'}

SCHOOLS = {'cs': 'Computer Science', 'ai': 'Artificial Intelligence',
           'it': 'Information Technology', 'software': 'Software',
           'robotics': 'Robotics', 'cyber science': 'Cyber Science',
           'machine learning': 'Machine Learning',
           'information science': 'Information Science'}
KEYWORDS = ['intelligen', 'learning', 'vision', 'recognition', 'artificial',
            'image', 'detection', 'recommendation', 'robot', 'language',
            'neural', 'data', 'pattern', 'health', 'bioinformatics', 'perception']

# Fixes for misspelled university names in the data
FIXES = {
    'anhui agriculture university': 'Anhui Agricultural University',
    'anhui anhui university': 'Anhui University',
    'beijing forestry universit': 'Beijing Forestry University',
    'beijing institue of technology': 'Beijing Institute of Technology',
    'quinghi university': 'Qinghai University',
    'hefei university of techology': 'Hefei University of Technology',
    'henan univesity of technology': 'Henan University of Technology',
    'university of science and techology of china': 'University of Science and Technology of China',
    'yunan university': 'Yunnan University',
    'xian jiaotong university': "Xi'an Jiaotong University",
    'xinjiang uygur xinjiang university (xinjiang university)': 'Xinjiang University',
    'ocean university': 'Ocean University of China',
    'china university of geoscience': 'China University of Geosciences',
    'sun yat-sen university': 'Sun Yat-sen University',
    'inner mongolia university for the nationalities (normal)': 'Inner Mongolia University for the Nationalities',
    'educatino': '',                 # unclear name: the email will say "your university"
    'university of education': '',
}
SMALL = {'of', 'and', 'for', 'the', 'in'}

def clean_uni(name):
    key = str(name).strip().lower()
    if key in FIXES:
        return FIXES[key]
    out = []
    for i, w in enumerate(key.split()):
        if i > 0 and w in SMALL:
            out.append(w)
        else:
            out.append('-'.join(p.capitalize() for p in w.split('-')))
    return ' '.join(out)

def gmail_service():
    creds = None
    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        open('token.json', 'w').write(creds.to_json())
    return build('gmail', 'v1', credentials=creds)

def build_email(uni, school):
    sn = SCHOOLS.get(str(school).strip().lower())
    place = f"{uni} in the School of {sn}" if sn else uni

    p_greet = "Dear Professor,"
    p_intro = ("I hope this email finds you well. I am writing to express my keen interest in "
               f"pursuing my Master's degree under your supervision at {place}.")
    p_about = ("I am Sayed Ali Hassan Naqvi, a fresh graduate from The Islamia University of "
               "Bahawalpur, Pakistan, with a BS in Computer Science (CGPA 3.55/4.00). I have "
               "completed internships as an AI Engineer at DeepEmbed and as a Python intern at "
               "Enigmatix, and I am currently a Software Development intern at Strategic Systems "
               "International (SSI). My projects include ClinicalGPT, my final year project, an AI "
               "medical chatbot that processes text, voice and PDF reports using ClinicalBERT, Groq "
               "LLM, Pinecone and Whisper, and a YOLOv8-based skin disease detection model. I am "
               "highly motivated to continue my education and research in artificial intelligence "
               "and machine learning, and I believe that your expertise and research experience can "
               "provide me with valuable insights and guidance.")
    p_fit = (f"I am very interested in the research carried out at {uni}, and I believe my "
             "background in AI and machine learning could be a good fit for your group. I would be "
             "keen to learn more about your current research directions and to explore how I could "
             "contribute under your guidance.")
    p_csc = ("Furthermore, I am applying for the Chinese Government Scholarship (CSC), which, if "
             "awarded, would fully fund my studies and allow me to focus entirely on my studies and "
             "research work. If my profile fits your group, I would be grateful for a pre-admission "
             "or acceptance letter to support my application.")
    p_cv = ("I have attached my CV. I would be more than happy to discuss my academic and research "
            "experience with you further. If you would like any additional information from me, "
            "please do not hesitate to ask.")
    p_thanks = ("Thank you for taking the time to consider my request. I look forward to hearing "
                "from you soon.")

    plain = "\n\n".join([
        p_greet, p_intro, p_about, p_fit, p_csc, p_cv, p_thanks,
        "Best regards,\nSayed Ali Hassan Naqvi\nPakistan\n"
        "Email: syedalihassann081@gmail.com\nPhone/WhatsApp: +92 332 0674472\n"
        "LinkedIn: linkedin.com/in/sayed-alihassan-naqvi\nGitHub: github.com/SyedAliHassan1272"
    ])

    p = lambda t: f'<p style="margin:0 0 14px 0;">{escape(t)}</p>'
    html_body = f"""<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.6;color:#222;max-width:700px;">
{p(p_greet)}
{p(p_intro)}
{p(p_about)}
{p(p_fit)}
{p(p_csc)}
{p(p_cv)}
{p(p_thanks)}
<p style="margin:0;">Best regards,<br>
<b>Sayed Ali Hassan Naqvi</b><br>
Pakistan<br>
Email: <a href="mailto:syedalihassann081@gmail.com">syedalihassann081@gmail.com</a><br>
Phone/WhatsApp: <a href="tel:+923320674472">+92 332 0674472</a><br>
LinkedIn: <a href="https://linkedin.com/in/sayed-alihassan-naqvi">linkedin.com/in/sayed-alihassan-naqvi</a><br>
GitHub: <a href="https://github.com/SyedAliHassan1272">github.com/SyedAliHassan1272</a></p>
</div>"""
    return plain, html_body

def make_message(to, subject, plain, html_body):
    m = EmailMessage()
    m['To'], m['Subject'] = to, subject
    m.set_content(plain)
    m.add_alternative(html_body, subtype='html')
    with open(CV, 'rb') as f:
        m.add_attachment(f.read(), maintype='application', subtype='pdf',
                         filename='Sayed_AliHassan_Naqvi_CV.pdf')
    return {'raw': base64.urlsafe_b64encode(m.as_bytes()).decode()}

def save(df):
    if TEST_EMAIL:
        return
    try:
        df.to_excel(PROGRESS, index=False)
    except PermissionError:
        print("WARNING: China_progress.xlsx is open in Excel. Close it. Progress was not saved.")

def main():
    df = pd.read_excel(PROGRESS if os.path.exists(PROGRESS) else SRC)
    df['Sent'] = df['Sent'].astype(object)

    # Addresses that were already emailed, so nobody gets the same email twice
    sent_emails = set(
        df.loc[df['Sent'].astype(str) == 'Sent', 'Email']
        .dropna().astype(str).str.strip().str.lower())

    service = gmail_service()
    count = 0
    errors_in_row = 0

    for i, row in df.iterrows():
        excel_row = i + 2
        if excel_row < START_ROW or excel_row > END_ROW:
            continue
        if count >= DAILY_LIMIT:
            break

        status = str(row['Sent']) if pd.notna(row['Sent']) else ''
        if status == 'Sent' or status.startswith('Skipped'):
            continue

        email = row['Email']
        if pd.isna(email) or not str(email).strip():
            continue
        em = str(email).strip().lower()

        if em in BLOCKED:
            df.at[i, 'Sent'] = 'Skipped (own email)'
            continue
        if em.split('@')[-1] in BLOCKED_DOMAINS:
            continue          # this university blocks our emails; row stays unchanged
        if em in sent_emails:
            df.at[i, 'Sent'] = 'Skipped (duplicate email)'
            continue

        interest = str(row['Interest'])
        if FILTER_AI and not any(k in interest.lower() for k in KEYWORDS):
            df.at[i, 'Sent'] = 'Skipped (not AI/ML)'
            continue

        to_addr = TEST_EMAIL or str(email).strip()
        uni = clean_uni(row['Name'])
        subject = "Prospective Master's Student (CSC Scholarship)" + (f" – {uni}" if uni else "")
        plain, html_body = build_email(uni or 'your university', row['School'])

        try:
            service = gmail_service()     # fresh connection before every email
            service.users().messages().send(
                userId='me', body=make_message(to_addr, subject, plain, html_body)).execute()
            df.at[i, 'Sent'] = 'Sent'
            sent_emails.add(em)
            count += 1
            errors_in_row = 0
            print(f"Row {excel_row}: sent to {to_addr} ({count}/{DAILY_LIMIT})")
        except Exception as e:
            df.at[i, 'Sent'] = f'Error: {e}'
            errors_in_row += 1
            print(f"Row {excel_row}: ERROR {e}")
            if 'rateLimit' in str(e) or 'quota' in str(e).lower():
                save(df)
                break
            if errors_in_row >= MAX_ERRORS_IN_ROW:
                print(f"Stopping: {MAX_ERRORS_IN_ROW} errors in a row. Check your internet and try again.")
                save(df)
                break

        save(df)
        if count < DAILY_LIMIT:
            gap = random.uniform(MIN_GAP, MAX_GAP)
            print(f"   next email in {gap:.0f} seconds...")
            time.sleep(gap)

    save(df)
    print(f"Done. {count} emails sent.")

main()