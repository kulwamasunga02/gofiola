# Install python-docx via CLI: pip install python-docx

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Set standard margins (1 inch)
sections = doc.sections
for section in sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# Title
title_p = doc.add_paragraph()
title_run = title_p.add_run("MUKWAMEBA Privacy Policy")
title_run.font.name = "Calibri"
title_run.font.size = Pt(24)
title_run.font.bold = True
title_run.font.color.rgb = RGBColor(0, 51, 102)

# Subtitle
sub_p = doc.add_paragraph()
sub_run = sub_p.add_run("Last Updated: 23 August 2026")
sub_run.font.name = "Calibri"
sub_run.font.size = Pt(11)
sub_run.font.italic = True
sub_run.font.color.rgb = RGBColor(128, 128, 128)

# Intro
intro_p = doc.add_paragraph()
intro_p.add_run("MUKWAMEBA (“we,” “our,” or “the App”) is an online learning platform operated through Sobimi and available through the MUKWAMEBA mobile application and related online services.\n\nWebsite: ").font.name = "Calibri"
intro_p.add_run("https://sobimi.com").font.name = "Calibri"
doc.add_paragraph("This Privacy Policy explains how we collect, use, store, protect, and disclose information when you use MUKWAMEBA.")

sections_data = [
    ("1. Information We Collect", [
        "When you create or use a MUKWAMEBA account, we may collect:",
        "Full name", "Email address", "Phone number", "Account password or authentication information",
        "Profile photo, if provided", "Student account information", "Courses you enroll in",
        "Lessons and learning progress", "Quiz and examination results", "Certificates earned",
        "Payment and transaction information", "Technical information about your device and application usage",
        "We do not intentionally collect sensitive personal information unless it is necessary for a specific service and permitted by applicable law."
    ]),
    ("2. How We Use Your Information", [
        "We may use your information to:",
        "Create and manage your account", "Authenticate users", "Provide courses and educational content",
        "Track learning progress", "Provide quizzes and examinations", "Calculate examination results",
        "Issue certificates", "Process and verify payments", "Provide access to paid courses and content",
        "Provide offline learning features", "Send important account and course notifications",
        "Improve the MUKWAMEBA platform", "Prevent fraud, abuse, and unauthorized access",
        "Maintain the security and reliability of our services", "Respond to support requests"
    ]),
    ("3. Payments", [
        "MUKWAMEBA may support online payments and mobile-money or other payment methods.",
        "Payment information may be processed by third-party payment providers. Where applicable, payment providers process payment information according to their own privacy policies and terms.",
        "MUKWAMEBA does not intend to store complete bank-card information such as full card numbers when payment processing is handled by an authorized payment provider.",
        "We may retain information such as:",
        "Transaction ID", "Payment amount", "Currency", "Payment status", "Payment provider", "Date and time of payment", "Course purchased",
        "This information may be necessary to confirm purchases and provide access to paid content."
    ]),
    ("4. Educational Information", [
        "MUKWAMEBA may collect information about your educational activity, including:",
        "Courses viewed or purchased", "Lessons completed", "Video-learning progress", "Quiz answers", "Examination attempts", "Examination scores", "Certificates",
        "This information is used to provide educational services and track your progress."
    ]),
    ("5. Videos, PDFs and Offline Content", [
        "Some MUKWAMEBA courses may contain videos, PDFs, audio files, examinations, and other educational materials.",
        "Paid content may require an active enrollment or verified payment before access is granted.",
        "If you download content for offline learning, some information may be stored locally on your device so that the content can function offline.",
        "Access to paid content may be periodically verified when your device reconnects to the internet."
    ]),
    ("6. Account Security", [
        "We use reasonable technical and organizational measures to protect your information against unauthorized access, loss, misuse, alteration, or disclosure.",
        "However, no internet-based service can guarantee 100% security.",
        "You are responsible for keeping your password and account credentials confidential.",
        "Please contact us immediately if you believe your account has been accessed without authorization."
    ]),
    ("7. Third-Party Services", [
        "MUKWAMEBA may use third-party services to provide certain functions, such as authentication, cloud database services, cloud storage, payment processing, analytics, notifications, hosting, and error monitoring.",
        "These providers may process information on our behalf or according to their own privacy policies.",
        "We expect third-party service providers used by MUKWAMEBA to implement appropriate security measures."
    ]),
    ("8. Supabase", [
        "MUKWAMEBA may use Supabase for authentication, database, storage, and backend services.",
        "Information stored through these services may include your account information, course enrollment, learning progress, examination information, and other information required to operate the platform."
    ]),
    ("9. Cookies and Similar Technologies", [
        "Our website, Sobimi.com, may use cookies or similar technologies to keep users signed in, remember preferences, improve website functionality, understand website usage, improve our services, and maintain security.",
        "You may be able to control cookies through your browser settings."
    ]),
    ("10. Information Sharing", [
        "We do not sell your personal information.",
        "We may share information when necessary with payment providers, hosting/cloud providers, authentication providers, legal authorities (where required), and professional advisers.",
        "We only intend to share information that is reasonably necessary for the relevant purpose."
    ]),
    ("11. Children and Students", [
        "MUKWAMEBA provides educational content that may be used by students and younger learners.",
        "Where the platform is used by children, parents, guardians, schools, or teachers should ensure that use of the service is appropriate and complies with applicable laws.",
        "If you believe a child has provided personal information without appropriate authorization, please contact us so that we can review the situation and, where appropriate, delete the information."
    ]),
    ("12. Data Retention", [
        "We retain personal information for as long as reasonably necessary to provide services, maintain accounts, keep educational/payment records, meet legal requirements, resolve disputes, and maintain platform security.",
        "When information is no longer necessary, we may delete or anonymize it, subject to applicable legal requirements."
    ]),
    ("13. Your Privacy Rights", [
        "Depending on applicable law, you may have the right to request access, correction, or deletion of your data, request usage information, withdraw consents, or request copies of certain information."
    ]),
    ("14. Account Deletion", [
        "You may request deletion of your MUKWAMEBA account. Deletion may result in the loss of course progress, examination history, certificates, and access to purchased content.",
        "To request account deletion, contact us using the contact information below."
    ]),
    ("15. International Data Processing", [
        "Some service providers used by MUKWAMEBA may process or store information in countries other than Tanzania. Where this occurs, we will seek to use appropriate safeguards consistent with applicable data-protection requirements."
    ]),
    ("16. Changes to This Privacy Policy", [
        "We may update this Privacy Policy from time to time. When significant changes are made, we may provide notice through the application or website."
    ]),
    ("17. Contact Us", [
        "If you have questions about this Privacy Policy, personal-data requests, or account deletion, please contact MUKWAMEBA through:",
        "Website: https://sobimi.com",
        "Platform: MUKWAMEBA",
        "Operator: Sobimi"
    ])
]

for title, content in sections_data:
    h = doc.add_paragraph()
    hrun = h.add_run(title)
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(14)
    hrun.font.bold = True
    hrun.font.color.rgb = RGBColor(0, 51, 102)
    
    for item in content:
        p = doc.add_paragraph()
        if len(content) > 3 and not item.startswith("When") and not item.startswith("We") and not item.startswith("This") and not item.startswith("If") and not item.startswith("Website") and not item.startswith("Platform") and not item.startswith("Operator"):
            p.style = 'List Bullet'
        run = p.add_run(item)
        run.font.name = "Calibri"
        run.font.size = Pt(11)

# App Links Recommendation Box
doc.add_page_break()
rec_h = doc.add_paragraph()
rec_hrun = rec_h.add_run("Recommended Web Pages for Android Release")
rec_hrun.font.name = "Calibri"
rec_hrun.font.size = Pt(14)
rec_hrun.font.bold = True

links = [
    "sobimi.com/privacy-policy",
    "sobimi.com/terms-and-conditions",
    "sobimi.com/account-deletion",
    "sobimi.com/contact"
]
for link in links:
    lp = doc.add_paragraph(style='List Bullet')
    lrun = lp.add_run(link)
    lrun.font.name = "Calibri"

note = doc.add_paragraph()
nrun = note.add_run("Add Privacy Policy and Terms & Conditions links on your mobile registration screen before the user creates an account.")
nrun.font.italic = True

doc.save("MUKWAMEBA_Privacy_Policy.docx")
