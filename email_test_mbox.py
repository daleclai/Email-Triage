"""
make_realistic_test.py

Builds a .mbox with four emails formatted the way an actual Google Alert shows
up in an inbox (HTML snippet blocks, bolded keyword matches, a Google-redirect
link per result, and the standard "See more results" footer) -- not plain text.

Covers:
  1. RELEVANT       -- one real Texas ISD bond election, with tax impact language
  2. IRRELEVANT     -- a digest with a bond-rating snippet + a criminal "bond" snippet
  3. MULTI-ELECTION -- one article covering three different ISDs' bond elections
  4. TAX IMPACT     -- a VATRE election where the tax rate change is the whole story
"""
import mailbox
from email.message import EmailMessage

GOOGLE_ALERT_HEADER = """\
<div style="font-family:arial,sans-serif">
<div style="font-size:20px;padding-bottom:8px">Google Alert - {alert_name}</div>
"""

GOOGLE_ALERT_FOOTER = """\
<hr>
<p style="font-size:11px;color:#777">
You have received this email because you have subscribed to Google Alerts.<br>
<a href="https://www.google.com/alerts/results?s=AB2&q={alert_name_q}">See more results</a> |
<a href="https://www.google.com/alerts/edit?s=AB2">Edit this alert</a> |
<a href="https://www.google.com/alerts/manage?s=AB2">View all your alerts</a>
</p>
</div>
"""

def google_redirect(url: str) -> str:
    return f"https://www.google.com/url?rct=j&sa=t&url={url}&ct=ga&usg=AB2"

def snippet(headline: str, source: str, blurb: str, url: str) -> str:
    return f"""\
<div style="padding:10px 0;border-bottom:1px solid #eee">
<a href="{google_redirect(url)}" style="font-size:16px;color:#1155cc;text-decoration:none">{headline}</a>
<div style="font-size:12px;color:#555;padding:2px 0">{source}</div>
<div style="font-size:14px;color:#222">{blurb}</div>
</div>
"""

def build_alert_email(alert_name: str, subject: str, snippets: list) -> str:
    html = GOOGLE_ALERT_HEADER.format(alert_name=alert_name)
    html += "".join(snippets)
    html += GOOGLE_ALERT_FOOTER.format(alert_name_q=alert_name.replace(" ", "+"))
    return html


# ---------------------------------------------------------------------------
# 1. RELEVANT -- a real, single Texas ISD bond election, with tax impact
# ---------------------------------------------------------------------------
relevant_html = build_alert_email(
    "TX ISD Bonds",
    "Google Alert - TX ISD Bonds",
    [snippet(
        "Georgetown ISD board calls $220 million <b>bond</b> election for November",
        "Georgetown Advocate - 2 days ago",
        "Georgetown <b>ISD</b> trustees voted unanimously to call a <b>bond election</b> "
        "for Nov. 3, 2026. <b>Proposition</b> A would fund two new elementary campuses in "
        "Williamson County. District officials estimate the tax rate would increase by "
        "2 cents per $100 of valuation if approved by voters.",
        "https://georgetownadvocate.example.com/news/isd-bond-2026",
    )],
)

# ---------------------------------------------------------------------------
# 2. IRRELEVANT -- a digest with the two "bogus email" cases the flowchart warns about:
#    a bond-RATING story (not an election) and a criminal "bond" story
# ---------------------------------------------------------------------------
irrelevant_html = build_alert_email(
    "TX ISD Bonds",
    "Google Alert - TX ISD Bonds",
    [
        snippet(
            "Conroe ISD maintains AAA <b>bond</b> rating from S&amp;P Global",
            "Conroe Courier - 6 hours ago",
            "S&amp;P Global Ratings affirmed Conroe <b>ISD's</b> AAA <b>bond</b> rating this week, "
            "citing strong reserves. The district held a ribbon-cutting for a new elementary "
            "campus funded by the 2022 bond program.",
            "https://conroecourier.example.com/news/bond-rating-affirmed",
        ),
        snippet(
            "Humble man released on <b>bond</b> after burglary arrest",
            "Humble Observer - 1 day ago",
            "A former Humble <b>ISD</b> employee was arrested Tuesday on burglary charges and "
            "later released on a $15,000 <b>bond</b>, according to jail records.",
            "https://humbleobserver.example.com/news/arrest-released-on-bond",
        ),
    ],
)

# ---------------------------------------------------------------------------
# 3. MULTI-ELECTION -- one roundup article covering three different ISDs
# ---------------------------------------------------------------------------
multi_html = build_alert_email(
    "TX ISD Bonds",
    "Google Alert - TX ISD Bonds",
    [snippet(
        "North Texas voters to weigh in on three school <b>bond elections</b> this fall",
        "Dallas Morning Ledger - 3 hours ago",
        "Frisco <b>ISD</b> is calling a $450 million <b>bond election</b> for Nov. 3, 2026, with "
        "<b>Proposition</b> 1 funding new schools in Collin County; the tax rate would rise "
        "by 3 cents per $100 of valuation. Plano <b>ISD</b> trustees called a $300 million "
        "<b>bond election</b> for the same date covering Proposition 1 and Proposition 2 in "
        "Collin County, with no new tax rate increase expected. Lewisville <b>ISD</b> also "
        "approved a $220 million <b>bond election</b> for Nov. 3, 2026, Proposition A, in "
        "Denton County, which would raise the tax rate by 5 cents per $100 valuation.",
        "https://dallasmorningledger.example.com/news/three-isd-bonds-november",
    )],
)

# ---------------------------------------------------------------------------
# 4. TAX IMPACT -- a VATRE where the tax-rate change is the headline
# ---------------------------------------------------------------------------
tax_html = build_alert_email(
    "TX ISD Vatre",
    "Google Alert - TX ISD Vatre",
    [snippet(
        "Round Rock ISD voters to decide on <b>VATRE</b> tax rate increase",
        "Round Rock Reporter - 5 hours ago",
        "Round Rock <b>ISD</b> trustees approved a <b>voter-approval tax rate election</b> "
        "for the November 2026 ballot in Williamson County. If approved, the measure would "
        "increase the tax rate by 4 cents per $100 of valuation to fund teacher raises.",
        "https://roundrockreporter.example.com/news/vatre-ballot-measure",
    )],
)

emails = [
    ("Google Alert - TX ISD Bonds", relevant_html, "TX ISD Bonds"),
    ("Google Alert - TX ISD Bonds", irrelevant_html, "TX ISD Bonds"),
    ("Google Alert - TX ISD Bonds", multi_html, "TX ISD Bonds"),
    ("Google Alert - TX ISD Vatre", tax_html, "TX ISD Vatre"),
]

box = mailbox.mbox("test_realistic.mbox")
box.clear()
for subject, html_body, alert_name in emails:
    m = EmailMessage()
    m["From"] = "googlealerts-noreply@google.com"
    m["Subject"] = subject
    m["Date"] = "Sun, 20 Sep 2026 08:00:00 -0500"
    m.set_content("This email requires an HTML-capable mail client to view.")  # plain-text fallback
    m.add_alternative(html_body, subtype="html")
    box.add(m)
box.flush()
print(f"Wrote {len(emails)} realistic Google-Alert-style emails to test_realistic.mbox")