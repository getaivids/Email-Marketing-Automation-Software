from tkinter import *
from tkinter import messagebox, filedialog
import os
import pandas as pd
from PIL import ImageTk, Image
import threading
import time
import code_email

root = Tk()


class Email:


    def __init__(self, root_window):
        self.root = root_window
        self.root.title("Email Sender")
        self.root.geometry("1000x550+200+50")
        self.root.resizable(False, False)
        self.root.config(bg="skyblue")

        # Load Credentials
        self.email_user = os.environ.get('EMAIL_USER')
        self.email_pass = os.environ.get('EMAIL_PASS')

        # Initialize UI
        self.setup_ui()

        # Check for credentials after UI setup
        if not self.email_user or not self.email_pass:
            messagebox.showerror("Credentials Not Found", "Please set EMAIL_USER and EMAIL_PASS environment variables.")
            self.send_button.config(state=DISABLED)

    def setup_ui(self):
        # Icons
        try:
            self.email_icon = ImageTk.PhotoImage(file="email01.png")
            self.setting_icon = ImageTk.PhotoImage(file="setting.png")
        except Exception as e:
            messagebox.showwarning("Image Error", f"Could not load images: {e}")
            self.email_icon = None
            self.setting_icon = None

        # Header
        title = Label(self.root, text="Bulk Email Sender", font=("Goudy Old Style", 48, "bold"), bg="blue", fg="white")
        title.place(x=0, y=0, relwidth=1)
        if self.email_icon:
            Button(self.root, image=self.email_icon, bg="blue", bd=0, height=65, width=100, activebackground="blue").place(x=1, y=4)
        if self.setting_icon:
            Button(self.root, image=self.setting_icon, bg="blue", bd=0, command=self.setting_window, height=65, width=100, activebackground="blue").place(x=890, y=4)

        info_bar = Label(self.root, text="Use an Excel file for sending bulk emails.", font=("Calibri (body)", 14), bg="yellow", fg="black")
        info_bar.place(x=0, y=80, relwidth=1)

        # Emailing Mode
        self.emailing_mode = StringVar(value="single")
        Radiobutton(self.root, text="Single", value="single", variable=self.emailing_mode, command=self.toggle_emailing_mode,
                              font=("times new roman", 30, "bold"), bg="skyblue", activebackground="skyblue").place(x=50, y=120)
        Radiobutton(self.root, text="Multiple", value="multiple", variable=self.emailing_mode, command=self.toggle_emailing_mode,
                               font=("times new roman", 30, "bold"), bg="skyblue", activebackground="skyblue").place(x=200, y=120)

        # Email Fields
        Label(self.root, text="To (Email Address)", font=("times new roman", 18, "bold"), bg="skyblue").place(x=50, y=200)
        self.to_entry = Entry(self.root, font=("times new roman", 18), bg="lightgrey")
        self.to_entry.place(x=280, y=200, width=350, height=30)

        Label(self.root, text="Subject", font=("times new roman", 18, "bold"), bg="skyblue").place(x=50, y=250)
        self.sub_entry = Entry(self.root, font=("times new roman", 18), bg="lightgrey")
        self.sub_entry.place(x=280, y=250, width=450, height=30)

        Label(self.root, text="Message", font=("times new roman", 18, "bold"), bg="skyblue").place(x=50, y=300)
        self.message_entry = Text(self.root, font=("times new roman", 18), bg="lightgrey")
        self.message_entry.place(x=280, y=300, width=700, height=190)

        # Buttons
        self.send_button = Button(self.root, text="SEND", font=("times new roman", 20, "bold"), bg="black", fg="white",
                                 command=self.send_email_threaded, activebackground="skyblue")
        self.send_button.place(x=700, y=500, width=130, height=30)

        self.clear_button = Button(self.root, text="CLEAR", font=("times new roman", 20, "bold"), bg="#ffcccb",
                                  command=self.clear_fields, activebackground="skyblue")
        self.clear_button.place(x=850, y=500, width=130, height=30)

        self.browse_button = Button(self.root, text="BROWSE", font=("times new roman", 20, "bold"), bg="lightblue",
                                   command=self.browse_file, cursor="hand2", state=DISABLED)
        self.browse_button.place(x=650, y=200, width=150, height=30)

        # Status Bar
        self.total_label = Label(self.root, font=("times new roman", 18, "bold"), bg="skyblue")
        self.total_label.place(x=50, y=500)
        self.sent_label = Label(self.root, font=("times new roman", 18, "bold"), bg="skyblue", fg="darkgreen")
        self.sent_label.place(x=350, y=500)
        self.left_label = Label(self.root, font=("times new roman", 18, "bold"), bg="skyblue", fg="orange")
        self.left_label.place(x=450, y=500)
        self.failed_label = Label(self.root, font=("times new roman", 18, "bold"), bg="skyblue", fg="red")
        self.failed_label.place(x=550, y=500)


    def browse_file(self):
        """Opens a file dialog to select an Excel file."""
        file_path = filedialog.askopenfilename(initialdir='/', title="Select Excel File for Emails",
                                               filetypes=(("Excel Files", "*.xlsx"), ("All Files", "*.*")))
        if file_path:
            try:
                data = pd.read_excel(file_path)
                if 'Email' not in data.columns:
                    messagebox.showerror("Error", "The Excel file must contain an 'Email' column.", parent=self.root)
                    return

                self.email_list = data.to_dict('records')
                self.email_list = [row for row in self.email_list if pd.notna(row.get('Email'))]

                if self.email_list:
                    self.to_entry.config(state=NORMAL)
                    self.to_entry.delete(0, END)
                    self.to_entry.insert(0, os.path.basename(file_path))
                    self.to_entry.config(state='readonly')
                    self.update_status_bar()
                else:
                    messagebox.showinfo("Info", "No valid email addresses found in the file.", parent=self.root)

            except Exception as e:
                messagebox.showerror("Error", f"Failed to read the Excel file: {e}", parent=self.root)

    def send_email_threaded(self):
        """Starts the email sending process in a new thread to avoid freezing the UI."""
        threading.Thread(target=self.send_email, daemon=True).start()

    def send_email(self):
        """Handles the logic for sending single or bulk emails."""
        self.send_button.config(state=DISABLED)

        if not self.email_user or not self.email_pass:
            messagebox.showerror("Credentials Not Found", "Please set EMAIL_USER and EMAIL_PASS environment variables.")
            self.send_button.config(state=NORMAL)
            return

        to = self.to_entry.get()
        subject = self.sub_entry.get()
        message_template = self.message_entry.get('1.0', END)

        if not to or not subject or len(message_template.strip()) == 0:
            messagebox.showerror("Error", "All fields are required.", parent=self.root)
            self.send_button.config(state=NORMAL)
            return

        if self.emailing_mode.get() == "single":
            status = code_email.Email_send_function(to, subject, message_template, self.email_user, self.email_pass)
            if status == "s":
                messagebox.showinfo("Success", "Email has been sent.", parent=self.root)
            else:
                messagebox.showerror("Failed", "Email not sent.", parent=self.root)

        elif self.emailing_mode.get() == "multiple":
            self.sent_count = 0
            self.failed_count = 0
            self.failed_emails = []

            for row in self.email_list:
                try:
                    message = message_template.format(**row)
                    status = code_email.Email_send_function(row['Email'], subject, message, self.email_user, self.email_pass)
                    if status == "s":
                        self.sent_count += 1
                    else:
                        self.failed_count += 1
                        self.failed_emails.append(row['Email'])
                except Exception as e:
                    self.failed_count += 1
                    self.failed_emails.append(row.get('Email', 'Unknown'))
                    print(f"Failed to send email to {row.get('Email', 'Unknown')}: {e}")

                self.update_status_bar()
                time.sleep(1)

            messagebox.showinfo("Success", "Email sending process completed. Please check the status.", parent=self.root)

        self.send_button.config(state=NORMAL)

    def clear_fields(self):
        """Clears all the input fields and resets the status bar."""
        self.to_entry.config(state=NORMAL)
        self.to_entry.delete(0, END)
        self.sub_entry.delete(0, END)
        self.message_entry.delete('1.0', END)
        self.emailing_mode.set("single")
        self.browse_button.config(state=DISABLED)
        self.total_label.config(text="")
        self.sent_label.config(text="")
        self.left_label.config(text="")
        self.failed_label.config(text="")

    def update_status_bar(self):
        """Updates the status bar with the latest email sending statistics."""
        total = len(self.email_list) if hasattr(self, 'email_list') else 0
        sent = self.sent_count if hasattr(self, 'sent_count') else 0
        failed = self.failed_count if hasattr(self, 'failed_count') else 0
        left = total - (sent + failed)

        self.total_label.config(text=f"Total: {total}")
        self.sent_label.config(text=f"Sent: {sent}")
        self.left_label.config(text=f"Left: {left}")
        self.failed_label.config(text=f"Failed: {failed}")
        self.root.update_idletasks()

    def toggle_emailing_mode(self):
        """Toggles between single and multiple emailing modes."""
        if self.emailing_mode.get() == "single":
            self.browse_button.config(state=DISABLED)
            self.to_entry.config(state=NORMAL)
            self.clear_fields()
        else: # multiple
            self.browse_button.config(state=NORMAL)
            self.to_entry.delete(0, END)
            self.to_entry.config(state='readonly')



        ####################################### SETTING FUNCTION ########################

    def setting_window(self):
        self.root2 = Toplevel()
        self.root2.title("Setting")
        self.root2.resizable(False, False)
        self.root2.geometry("700x450+350+90")
        self.root2.focus_force()
        self.root2.grab_set()
        self.root2.config(bg="lightgrey")
        title2 = Label(self.root2, text="Configuration", padx=10, compound=LEFT,
                       font=("Goudy Old Style", 48, "bold"), bg="black",
                       fg="white").place(x=0, y=0, relwidth=1)

        instructions = """
        To use this application, you need to set the following environment variables:

        EMAIL_USER: Your Gmail address (e.g., your_email@gmail.com)
        EMAIL_PASS: Your Gmail app password.

        You can set these variables in your operating system's settings.

        For Windows:
        set EMAIL_USER="your_email@gmail.com"
        set EMAIL_PASS="your_app_password"

        For macOS/Linux:
        export EMAIL_USER="your_email@gmail.com"
        export EMAIL_PASS="your_app_password"

        Note: You may need to restart the application for the changes to take effect.
        """

        instruction_label = Label(self.root2, text=instructions, font=("Calibri (body)", 12),
                                  bg="lightgrey", justify=LEFT, wraplength=680)
        instruction_label.place(x=10, y=80)

obj = Email(root)
root.mainloop()
