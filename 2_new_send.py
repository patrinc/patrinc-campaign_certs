import win32com.client as win32
import os
import base64
import pandas as pd

# Load the Excel file containing the usernames and email addresses
df = pd.read_excel('certificates.xlsx')

# Create an instance of the Outlook application and retrieve the first account
outlook = win32.Dispatch('outlook.application')
account = outlook.Session.Accounts.Item(1)

# Iterate over each row of the Excel file and send an email to the associated email address
for index, row in df.iterrows():
    name = row['usernames']
    first_name = name.split()[0]
    email = row['email address']
    folder_name = f'{name}_certificate'
    slide_filename = os.path.join(folder_name, 'Slide1.PNG')

    # Create a new email message and set its properties
    mail = outlook.CreateItem(0)
    mail._oleobj_.Invoke(*(64209, 0, 8, 0, account))
    mail.To = email
    mail.Subject = 'Kudos for being CyberSecurity Aware!'

    # Encode the image file as base64 and embed it in the email body
    with open(slide_filename, "rb") as image_file:
        encoded_string = base64.b64encode(image_file.read()).decode()

    mail.HTMLBody = '<p>Dear ' + first_name + ',</p><p><br>' \
                    '<img src="data:image/png;base64,{0}">'.format(encoded_string) \

    mail.HTMLBody += '<p>Thanks,</p><p>GSRC Team</p>'

    # Send the email
    mail.Display()

    # Print the name of the user who received the email
    print("Email sent to:", name)
