import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

l = []

# Email configuration
sender_email = "santhakumarponraj@gmail.com"
password = "" #roum **** **** ****

# receiver_email = "santhakumar.pskr@gmail.com"


# Create email
subject = "Application for data analyst role - Immediate Joiner"
body = """
Hi,

Hope you are doing well.

I came across your LinkedIn post regarding the Data Analyst opportunity and found it very interesting.

I am currently exploring data-related opportunities and would like to express my interest in this role. With over 4+ years of experience in Python application development and data analytics, I have hands-on experience in Python, MySQL, SQL, Excel, Power BI, Git, and data reporting solutions. I believe my technical background and analytical skills align well with the requirements of the position.

I have attached my resume for your reference. I would greatly appreciate it if you could review my profile and consider me for this opportunity.

Looking forward to hearing from you.

Thanks & Regards,
Santhakumar Ponraj
8122687377
"""

# Attach file
file_path = fr"Location"#Location of Pdf path

for receiver_email in l:

    message = MIMEMultipart()
    message["From"] = sender_email
    message["To"] = receiver_email
    message["Subject"] = subject

    # Attach email body
    message.attach(MIMEText(body, "plain"))


    # with open(file_path, "rb") as attachment:
    #     part = MIMEBase("application", "octet-stream")
    #     part.set_payload(attachment.read())

    # encoders.encode_base64(part)

    # part.add_header(
    #     "Content-Disposition",
    #     f'attachment; filename="{file_path}"'
    # )

    # message.attach(part)


    # display_name = "Santhakumar_Ponraj_Data Analyst.pdf"  # Name recipient will see
    display_name = "santhakumar resume.pdf"
    with open(file_path, "rb") as attachment:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(attachment.read())

    encoders.encode_base64(part)

    part.add_header(
        "Content-Disposition",
        f'attachment; filename="{display_name}"'
    )

    message.attach(part)

    # Send email
    with smtplib.SMTP("smtp.gmail.com", 587) as server:
        server.starttls()
        server.login(sender_email, password)
        server.send_message(message)

    print("sented")


print("ALl the Email sent successfully!")