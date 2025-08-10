Bulk SMS Sender via Android
<!-- Optional: Add a GIF of the app working -->

A desktop application built with Python that allows you to send bulk SMS messages from your computer using your own Android phone. This tool is perfect for small businesses, event organizers, or anyone who needs to send personalized messages to a large group without paying for expensive third-party gateway services.

💡 Features
Bulk Sending from Excel: Read phone numbers and custom messages directly from a .xlsx file.

Cost-Effective: Uses your existing Android phone and SIM card plan. No extra costs.

Simple GUI: An easy-to-use graphical interface built with Tkinter.

Customizable Delay: Set a time interval between messages to prevent spam-blocking.

Cross-Platform: Works on Windows, macOS, and Linux.

🛠️ Technology Stack
Language: Python

GUI Framework: Tkinter (standard library)

Android Interaction: Android Debug Bridge (ADB)

Excel File Reading: openpyxl library

⚙️ Setup and Installation
To get this application working, you need to set up both your computer and your Android phone.

Step 1: Computer Setup
Install Python: Ensure you have Python 3.6 or newer installed. You can download it from python.org.

Install ADB (Android Debug Bridge):

Windows:

Download the "SDK Platform-Tools for Windows" from the official Android developer website.

Unzip the folder to a simple location, like C:\platform-tools.

Add this folder to your system's PATH environment variable.

macOS:

brew install --cask android-platform-tools

Linux (Debian/Ubuntu):

sudo apt-get install android-tools-adb

Clone This Repository:

git clone https://github.com/your-username/your-repo-name.git
cd your-repo-name

Install Python Dependencies:

pip install openpyxl

Step 2: Android Phone Setup
Enable Developer Options:

Go to Settings > About phone > Software information.

Tap on the "Build number" seven times until you see "You are now a developer!"

Enable USB Debugging:

Go back to the main Settings menu and open the new "Developer options".

Turn on the "USB debugging" toggle.

Connect and Authorize:

Connect your phone to your computer with a USB cable.

Your phone's screen will show a pop-up asking "Allow USB debugging?".

Check the box that says "Always allow from this computer" and tap Allow.

🚀 How to Use the Application
Prepare Your Excel File:

Create an Excel file (e.g., messages.xlsx).

In Column A, list the phone numbers (including the country code).

In Column B, write the corresponding message for each number.

Save the file in the project directory.

Run the Application:

Make sure your phone is connected, unlocked, and authorized.

Open a terminal or command prompt in the project directory and run the script:

python sms_sender.py

Send Messages:

The application window will open.

Click "Select Excel File" and choose your prepared .xlsx file.

Adjust the "Interval" (in seconds) if needed.

Click "Start Bulk Sending".

Watch your phone as it automatically sends the messages!

🤔 Troubleshooting
"Device Not Found" Error:

This means your phone is not authorized. Disconnect the USB cable, go to Developer options > Revoke USB debugging authorizations, and then reconnect the cable. Accept the "Allow USB debugging?" prompt on your phone.

Message is Typed but Not Sent:

The tap coordinates for the "Send" button might be wrong for your device.

To find the correct coordinates:

On your phone, go to Developer options and enable "Pointer location" (under the "Input" section).

Open your messaging app and tap the "Send" button. Note the X and Y values that appear at the top of the screen.

Open sms_sender.py, find the line subprocess.run(['adb', 'shell', 'input', 'tap', '980', '1850'], ...) and replace 980 and 1850 with your coordinates.

Remember to turn off "Pointer location" when you're done.

First Few Letters of a Message are Missing:

This is a timing issue. The script has been updated to press the "Home" button after each message to ensure a fresh start. If it still occurs, try slightly increasing the time.sleep() values in the send_sms_via_adb function within the script.

🤝 Contributing
Contributions, issues, and feature requests are welcome!
