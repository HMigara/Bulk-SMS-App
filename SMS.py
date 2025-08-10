import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import subprocess
import openpyxl
import threading
import time
import os

# --- Core Functions for Sending SMS via ADB ---


def is_adb_device_connected():
    """Checks if an ADB device is connected and authorized."""
    try:
        # Use creationflags on Windows to prevent the console window from appearing for each command.
        creation_flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        result = subprocess.run(['adb', 'devices'], capture_output=True,
                                text=True, check=True, creationflags=creation_flags)
        if '\tdevice' in result.stdout:
            return True
        else:
            return False
    except (subprocess.CalledProcessError, FileNotFoundError):
        return False


def send_sms_via_adb(phone_number, message):
    """
    Sends an SMS to a given number with a given message using ADB commands.
    This function simulates user actions on the phone.
    """
    try:
        # Use creationflags on Windows to prevent the console window from appearing for each command.
        creation_flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0

        # 1. Open the messaging app with the recipient's number pre-filled.
        subprocess.run(
            ['adb', 'shell', 'am', 'start', '-a',
                'android.intent.action.SENDTO', '-d', f'sms:{phone_number}'],
            check=True, creationflags=creation_flags
        )
        # Increased wait time to ensure app is fully loaded and ready for input
        time.sleep(2.5)

        # 2. Type the message into the focused text field.
        # We must escape characters that have special meaning in the shell.
        escaped_message = message.replace(" ", "%s").replace("'", "''")
        subprocess.run(
            ['adb', 'shell', 'input', 'text', escaped_message],
            check=True, creationflags=creation_flags
        )
        time.sleep(1.5)

        # 3. Tap the screen at specific coordinates for the 'Send' button.
        # These coordinates (X=980, Y=1850) are a good guess for many Samsung phones.
        subprocess.run(['adb', 'shell', 'input', 'tap', '671',
                       '1240'], check=True, creationflags=creation_flags)

        time.sleep(6)  # Wait a moment for the message to be sent
        
        #click on on send SMS box
        subprocess.run(['adb', 'shell', 'input', 'tap', '607',
                       '775'], check=True, creationflags=creation_flags)

        # 4. **FIXED**: Press the HOME button to exit the app completely.
        # This ensures the app starts fresh for the next message, preventing lost characters.
        subprocess.run(['adb', 'shell', 'input', 'keyevent', '3'],
                       check=True, creationflags=creation_flags)  # KEYCODE_HOME

        return True, "Message sent successfully."

    except FileNotFoundError:
        return False, "Error: 'adb' not found. Is it installed and in your system's PATH?"
    except subprocess.CalledProcessError as e:
        return False, f"An ADB command failed. Is the phone connected and unlocked?\nDetails: {e}"
    except Exception as e:
        return False, f"An unexpected error occurred: {e}"

# --- Main Application Class ---


class SmsSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Bulk SMS Sender via Android")
        self.root.geometry("600x650")
        self.root.configure(bg="#f0f0f0")

        self.file_path = None
        self.is_sending = False
        self.sending_thread = None

        # --- UI Layout ---
        main_frame = tk.Frame(root, bg="#f0f0f0", padx=15, pady=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- Instructions Section ---
        instructions_frame = tk.LabelFrame(
            main_frame, text="Setup Instructions", padx=10, pady=10, bg="#f0f0f0", font=("Helvetica", 10, "bold"))
        instructions_frame.pack(fill=tk.X, pady=(0, 15))

        instructions_text = (
            "1. Enable Developer Options & USB Debugging on your Android phone.\n"
            "2. Install ADB on your computer and add it to your system PATH.\n"
            "3. Connect your phone via USB and authorize the computer for debugging."
        )
        tk.Label(instructions_frame, text=instructions_text,
                 justify=tk.LEFT, bg="#f0f0f0", wraplength=550).pack(anchor="w")

        # --- Manual Send Section ---
        manual_frame = tk.LabelFrame(main_frame, text="Send a Single Message",
                                     padx=10, pady=10, bg="#f0f0f0", font=("Helvetica", 10, "bold"))
        manual_frame.pack(fill=tk.X, pady=(0, 15))

        tk.Label(manual_frame, text="Phone Number:", bg="#f0f0f0").grid(
            row=0, column=0, sticky="w", pady=5, padx=5)
        self.manual_number_entry = tk.Entry(manual_frame, width=30)
        self.manual_number_entry.grid(
            row=0, column=1, sticky="ew", pady=5, padx=5)

        tk.Label(manual_frame, text="Message:", bg="#f0f0f0").grid(
            row=1, column=0, sticky="nw", pady=5, padx=5)
        self.manual_message_text = tk.Text(manual_frame, height=4, width=40)
        self.manual_message_text.grid(
            row=1, column=1, sticky="ew", pady=5, padx=5)
        manual_frame.columnconfigure(1, weight=1)

        self.single_send_button = tk.Button(manual_frame, text="Send Single Message",
                                            command=self.start_single_send_thread, bg="#4CAF50", fg="white", relief=tk.FLAT)
        self.single_send_button.grid(
            row=2, column=1, sticky="e", pady=10, padx=5)

        # --- Bulk Send Section ---
        bulk_frame = tk.LabelFrame(main_frame, text="Send from Excel File",
                                   padx=10, pady=10, bg="#f0f0f0", font=("Helvetica", 10, "bold"))
        bulk_frame.pack(fill=tk.X, pady=(0, 15))

        tk.Button(bulk_frame, text="Select Excel File (.xlsx)", command=self.select_file,
                  bg="#2196F3", fg="white", relief=tk.FLAT).pack(anchor="w", pady=5)
        self.file_label = tk.Label(
            bulk_frame, text="No file selected.", bg="#f0f0f0", wraplength=550, justify=tk.LEFT)
        self.file_label.pack(anchor="w", pady=(0, 10))

        interval_frame = tk.Frame(bulk_frame, bg="#f0f0f0")
        interval_frame.pack(fill=tk.X, pady=5)
        tk.Label(interval_frame, text="Interval between messages (seconds):",
                 bg="#f0f0f0").pack(side=tk.LEFT, padx=(0, 10))
        self.interval_entry = tk.Entry(interval_frame, width=5)
        self.interval_entry.insert(0, "3")
        self.interval_entry.pack(side=tk.LEFT)

        self.start_button = tk.Button(bulk_frame, text="Start Bulk Sending",
                                      command=self.start_bulk_send, bg="#FF9800", fg="white", relief=tk.FLAT)
        self.start_button.pack(side=tk.LEFT, pady=10)
        self.stop_button = tk.Button(bulk_frame, text="Stop", command=self.stop_sending,
                                     state=tk.DISABLED, bg="#f44336", fg="white", relief=tk.FLAT)
        self.stop_button.pack(side=tk.LEFT, pady=10, padx=10)

        # --- Status Log Section ---
        log_frame = tk.LabelFrame(main_frame, text="Status Log", padx=10,
                                  pady=10, bg="#f0f0f0", font=("Helvetica", 10, "bold"))
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.status_log = scrolledtext.ScrolledText(
            log_frame, state='disabled', height=10, wrap=tk.WORD, bg="#e0e0e0")
        self.status_log.pack(fill=tk.BOTH, expand=True)

    def log_status(self, message):
        """Appends a message to the status log on the UI thread."""
        self.status_log.config(state='normal')
        self.status_log.insert(tk.END, f"{message}\n")
        self.status_log.see(tk.END)  # Auto-scroll to the bottom
        self.status_log.config(state='disabled')

    def check_adb(self):
        """Checks for ADB and device connection, and logs the status."""
        self.log_status("Checking for connected device...")
        if not is_adb_device_connected():
            self.log_status("ERROR: No authorized Android device found.")
            self.log_status(
                "Please check your connection and USB debugging authorization.")
            messagebox.showerror(
                "Device Not Found", "Could not find an authorized Android device. Please ensure your phone is connected, unlocked, and USB Debugging is enabled and authorized.")
            return False
        self.log_status("Device found. Ready to send.")
        return True

    def select_file(self):
        """Opens a file dialog to select an Excel file."""
        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=(("Excel Files", "*.xlsx"), ("All files", "*.*"))
        )
        if path:
            self.file_path = path
            self.file_label.config(
                text=f"Selected: {os.path.basename(self.file_path)}")
            self.log_status(f"Loaded Excel file: {self.file_path}")

    def start_single_send_thread(self):
        """Starts the single message sending process in a new thread."""
        self.sending_thread = threading.Thread(
            target=self.send_single_message, daemon=True)
        self.sending_thread.start()

    def send_single_message(self):
        """Handles the logic for sending a single message."""
        self.single_send_button.config(state=tk.DISABLED)
        self.log_status("--- Starting Single Send ---")

        if not self.check_adb():
            self.single_send_button.config(state=tk.NORMAL)
            return

        number = self.manual_number_entry.get().strip()
        message = self.manual_message_text.get("1.0", tk.END).strip()

        if not number or not message:
            self.log_status("Error: Phone number and message cannot be empty.")
            messagebox.showerror(
                "Input Error", "Please provide both a phone number and a message.")
            self.single_send_button.config(state=tk.NORMAL)
            return

        self.log_status(f"Sending to: {number}...")
        success, status_msg = send_sms_via_adb(number, message)
        self.log_status(status_msg)

        if success:
            self.log_status("--- Single send finished. ---")
        else:
            self.log_status("--- Single send failed. ---")

        self.single_send_button.config(state=tk.NORMAL)

    def start_bulk_send(self):
        """Validates inputs and starts the bulk sending thread."""
        if not self.file_path:
            messagebox.showerror(
                "File Error", "Please select an Excel file first.")
            return

        if not self.check_adb():
            return

        self.is_sending = True
        self.start_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)
        self.single_send_button.config(state=tk.DISABLED)

        self.sending_thread = threading.Thread(
            target=self.bulk_send_process, daemon=True)
        self.sending_thread.start()

    def stop_sending(self):
        """Stops the bulk sending process."""
        if self.is_sending:
            self.is_sending = False
            self.log_status(
                "--- STOP request received. Finishing current message... ---")
            self.stop_button.config(state=tk.DISABLED)

    def bulk_send_process(self):
        """The main logic for reading the Excel file and sending messages."""
        try:
            interval_str = self.interval_entry.get()
            interval = int(interval_str)
        except ValueError:
            self.log_status("Error: Invalid interval. Please enter a number.")
            messagebox.showerror(
                "Input Error", "Interval must be a valid number.")
            self.reset_ui_state()
            return

        try:
            self.log_status("\n--- Starting Bulk Send Process ---")
            self.log_status("Reading Excel file...")
            workbook = openpyxl.load_workbook(self.file_path)
            sheet = workbook.active

            # Assumes Column A is phone number, Column B is message
            for i, row in enumerate(sheet.iter_rows(min_row=1, values_only=True), 1):
                if not self.is_sending:
                    self.log_status("Process stopped by user.")
                    break

                if not row or len(row) < 2 or not row[0] or not row[1]:
                    self.log_status(
                        f"Skipping row {i}: empty or incomplete data.")
                    continue

                phone_number = str(row[0]).strip()
                message = str(row[1]).strip()

                self.log_status(f"Sending message {i} to {phone_number}...")
                success, status_msg = send_sms_via_adb(phone_number, message)
                self.log_status(f"Row {i}: {status_msg}")

                if not success:
                    self.log_status(
                        f"Halting process due to error on row {i}.")
                    messagebox.showwarning(
                        "ADB Error", f"An error occurred while sending to {phone_number}. The bulk process has been stopped. Please check the log and your device.")
                    break

                if self.is_sending:  # Check again before sleeping
                    self.log_status(f"Waiting for {interval} seconds...")
                    time.sleep(interval)

        except FileNotFoundError:
            self.log_status(f"Error: Excel file not found at {self.file_path}")
        except Exception as e:
            self.log_status(
                f"An unexpected error occurred during bulk sending: {e}")
        finally:
            self.log_status("--- Bulk Send Process Finished ---")
            self.is_sending = False
            self.reset_ui_state()

    def reset_ui_state(self):
        """Resets the UI buttons to their default state."""
        self.start_button.config(state=tk.NORMAL)
        self.stop_button.config(state=tk.DISABLED)
        self.single_send_button.config(state=tk.NORMAL)


# --- Main execution block ---
if __name__ == "__main__":
    root = tk.Tk()
    app = SmsSenderApp(root)
    root.mainloop()
