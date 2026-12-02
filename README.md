# Unsubscribe Finder Gmail

By Cole Miller

## Gmail setup

1. Go to [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords).
   If this step fails, go to google accounts and turn on 2-step verification
2. Set the app name to **Unsubscribe Finder** and click **Create**.
3. Copy the code Google generates.

![Google Account app passwords page](app-passwords.png)

## Run the script

In VS Code (or a similar editor) with the `.py` script open, use the terminal:

1. Set your app password. Enter the 16-character password from the Google page above:

   ```bash
   export GMAIL_APP_PASSWORD="xxxx xxxx xxxx xxxx"
   ```
   if this step keeps erroring out, make sure you set the quotation marks properly as ""

2. Run the script with your Gmail address:

   ```bash
   python unsubscribe_finder.py --user xxxxxx-xxxxx@gmail.com
   ```
