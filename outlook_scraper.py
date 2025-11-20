"""
Outlook Email Scraper

This script exports emails from Microsoft Outlook folders to either HTML or MSG format.
It connects to Outlook via COM automation and saves emails with formatted filenames.
"""

from win32com.client import Dispatch
import os
import re


def conv_special_char(string):
    """
    Convert German special characters (umlauts) to ASCII equivalents.
    
    Args:
        string: Input string containing special characters
        
    Returns:
        String with special characters replaced (ä->ae, ö->oe, ü->ue, ß->ss)
    """
    string = re.sub('ä', 'ae', string)
    string = re.sub('Ä', 'Ae', string)
    string = re.sub('ö', 'oe', string)
    string = re.sub('Ö', 'Oe', string)
    string = re.sub('ü', 'ue', string)
    string = re.sub('Ü', 'Ue', string)
    string = re.sub('ß', 'ss', string)

    return string


def AllFolders(folders):
    """
    Recursively retrieve all folder names from Outlook folder hierarchy.
    
    Args:
        folders: Outlook folders collection to traverse
        
    Returns:
        List of all folder names (including subfolders)
    
    Note: This function is defined but not currently used in the main script
    """
    my_list = []
    for folder in folders:
        my_list.append(folder.name)
        my_list += AllFolders(folder.Folders)
    return my_list


def printProgressBar (iteration, total, prefix = '', suffix = '', decimals = 1, length = 100, fill = '█', printEnd = "\r"):
    """
    Call in a loop to create terminal progress bar
    @params:
        iteration   - Required  : current iteration (Int)
        total       - Required  : total iterations (Int)
        prefix      - Optional  : prefix string (Str)
        suffix      - Optional  : suffix string (Str)
        decimals    - Optional  : positive number of decimals in percent complete (Int)
        length      - Optional  : character length of bar (Int)
        fill        - Optional  : bar fill character (Str)
        printEnd    - Optional  : end character (e.g. "\r", "\r\n") (Str)
    """
    percent = ("{0:." + str(decimals) + "f}").format(100 * (iteration / float(total)))
    filledLength = int(length * iteration // total)
    bar = fill * filledLength + '-' * (length - filledLength)
    print(f'\r{prefix} |{bar}| {percent}% {suffix}', end = printEnd)
    # Print New Line on Complete
    if iteration == total: 
        print()

# Configuration: Set output format ('msg' for Outlook MSG format, 'html' for HTML)
file_ext = 'msg'  # html or msg
output_path = 'C://work//Scripts//py//outlook_scraper//output//' + file_ext

print('### Reading from Outlook (may take a while)...')

# Initialize Outlook COM object and connect to MAPI namespace
outlook = Dispatch("Outlook.Application").GetNamespace("MAPI")

# Get current user's email address from Exchange
user = outlook.Application.Session.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress

# Access all folders in the user's mailbox
folders = outlook.Folders[user].Folders

# Iterate through all top-level folders
for folder in folders:
    # Skip system folders (Deleted Items, Drafts, Junk Email, Sync Issues)
    if folder.name not in ['Gelöschte Elemente', 'Entwürfe', 'Junk-E-Mail', 'Synchronisierungsprobleme']:
        msg_cnt = 0
        messages = folder.items
        
        # Count total number of email messages in the folder
        for message in messages:
            if message.Class == 43:  # OlObjectClass.olMail (43 = email message)
                msg_cnt = msg_cnt + 1
        
        # Only process folders with more than 1 email
        if msg_cnt > 1:
            msg_cnt_2 = 1  # Current message counter for progress tracking
            printProgressBar(0, msg_cnt, prefix = folder.name + ' (' + str(msg_cnt_2) + '/' + str(msg_cnt) + ')', suffix = 'Complete', length = 50)
            
            # Create output directory for this folder if it doesn't exist
            if not os.path.exists(output_path + '//' + folder.name):
                os.makedirs(output_path + '//' + folder.name)
            
            # Process each message in the folder
            for message in messages:
                msg_name_cnt = 1  # Counter for handling duplicate filenames
                
                # Update progress bar with current message number
                printProgressBar(0 + msg_cnt_2, msg_cnt, prefix = folder.name + ' (' + str(msg_cnt_2) + '/' + str(msg_cnt) + ')', suffix = 'Complete', length = 50)
                
                # Only process email messages (Class 43)
                if message.Class == 43:  # OlObjectClass.olMail
                    try:
                        # Format the received date for filename
                        # Example: "2023-10-15 14:30:25" -> "2023-10-15_14-30-25"
                        date = str(message.ReceivedTime)
                        date = date.split('.')[0]  # Remove microseconds
                        date = re.sub(' ', '_', date)  # Replace space with underscore
                        date = re.sub(':', '-', date)  # Replace colons with hyphens (invalid in filenames)
                        
                        # Clean up the email subject for use in filename
                        name = str(message.subject)
                        name = re.sub(' ', '_', name)  # Replace spaces with underscores
                        name = conv_special_char(name)  # Convert German umlauts
                        name = date + '_' + re.sub('[^A-Za-z0-9_]+', '', name) + '.' + file_ext  # Remove special characters
                        
                        # Handle duplicate filenames by appending a counter
                        if os.path.isfile(output_path + '//' + folder.name + '//' + name):
                            name = re.sub(('.' + file_ext), ('_' + str(msg_name_cnt) + '.' + file_ext), name)
                            msg_name_cnt = msg_name_cnt + 1
                        
                        # Save the message in the specified format
                        if file_ext == 'html':
                            message.SaveAs(output_path + '//' + folder.name + '//' + name, 5)  # olHTML = 5
                        else:
                            message.SaveAs(output_path + '//' + folder.name + '//' + name, 3)  # olMSG = 3
                    except:
                        # Print error if saving fails (e.g., invalid characters, permissions)
                        print('### Error with: ' + output_path + '//' + folder.name + '//' + name)
                    
                    msg_cnt_2 = msg_cnt_2 + 1  # Increment message counter
