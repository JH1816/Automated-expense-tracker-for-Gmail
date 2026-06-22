# 💰 Automated Expense Tracker for Gmail

A Google Sheets-based expense and income tracker that automatically extracts transaction data from your email receipts and payments, with a beautiful dashboard for financial insights.

## Features

### 📋 Manual Entry
- **Add transactions manually** with date, time, amount, category, and notes
- Toggle between **Expense** and **Income** transactions
- Auto-categorization based on transaction type

### 📧 Gmail Integration
- **Automatically scans Gmail** for receipts, payments, and transaction emails
- Extracts transaction details: merchant name, amount, and timestamp
- Smart email filtering to avoid promotional content
- Processes up to 20 relevant emails per scan
- Configurable scan frequency (default: every 1 hour)

### 📊 Interactive Dashboard
- **Real-time financial overview** with key metrics
- Total income, expenses, and net balance (all-time)
- Current month breakdown with savings rate
- Spending analysis by category
- 6-month trend visualization
- Color-coded transactions (green for income, red for expenses)

### 🎯 Smart Categorization
Automatically categorizes transactions including:
- Transport (Grab, Uber, MRT, bus, taxis)
- Subscriptions (Netflix, Spotify, etc.)
- Healthcare (hospitals, pharmacies, doctors)
- Food & Dining
- Groceries
- Shopping (e-commerce)
- Utilities
- Travel
- Entertainment
- And more...

---

## Installation & Setup

### Prerequisites
- Google Sheets account
- Google Account with Gmail access (for email scanning)

### Step 1: Create a Copy of the Script

1. **Create a new Google Sheet** in your Google Drive
2. Open **Extensions → Apps Script** in your Google Sheet
3. Delete any existing code and copy the entire `Code.gs` content
4. Create two HTML files:
   - File → New → HTML file → Name it `AddEntry` → Copy contents from `AddEntry.html`
   - File → New → HTML file → Name it `Dashboard` → Copy contents from `Dashboard.html`

### Step 2: Setup the Spreadsheet

1. In the Google Sheet, click **💰 Tracker → Setup Spreadsheet**
   - This creates the `Transactions` sheet with proper headers and formatting
   - Creates the `Dashboard` sheet for analytics

### Step 3: Configure Gmail Scanning (Optional)

1. Click **💰 Tracker → Setup Gmail Trigger**
   - Enables automatic hourly email scanning
   - Creates an `ExpenseTracker` label in Gmail
   - Processed emails are automatically labeled to avoid duplicates

2. **First Manual Scan**: Click **💰 Tracker → Scan Gmail Now** to import existing transactions

3. **Important**: Update the Gmail search queries in `Code.gs` (`scanGmailNow()` function) to match your bank and payment providers if needed

### Step 4: Deploy as Web App (Optional)

To access your dashboard from a web link:

1. Click **Deploy → New Deployment**
2. Select Type: **Web App**
3. Execute as: Your account
4. Who has access: **Anyone with the link** (or restrict to your organization)
5. Copy the deployment URL and share it
6. Dashboard loads via the `doGet()` function

---

## Usage

### Adding Transactions Manually

1. Click **💰 Tracker → Add Entry**
2. Select transaction type (Expense or Income)
3. Set date and time
4. Add a note (e.g., "Lunch at restaurant")
5. Enter amount
6. Select category
7. Click **Save Transaction**

### Automatic Gmail Scanning

Once Gmail triggers are configured:
- **Automatic**: Runs every 1 hour automatically
- **Manual**: Click **💰 Tracker → Scan Gmail Now** to scan immediately
- Supports multiple currencies (SGD, USD, etc.)
- Only processes unread emails from the last 7 days
- Avoids duplicate processing

### Viewing the Dashboard

- **In-app**: Click **💰 Tracker → Refresh Dashboard**
- **Web link**: Access via the deployed Web App URL
- Shows real-time financial metrics and trends

---

## File Structure

```
├── Code.gs                 # Main Google Apps Script backend
├── Dashboard.html          # Web app dashboard UI
├── AddEntry.html           # Modal dialog for adding transactions
└── README.md              # This file
```

### Code.gs Sections

- **Setup**: Spreadsheet initialization and menu creation
- **Add/Edit/Delete**: Transaction management
- **Gmail Integration**: Email scanning and parsing
- **Dashboard**: Analytics and visualization
- **Web App**: Web interface functions

---

## Configuration

### Update Gmail Search Queries

In `Code.gs`, find the `scanGmailNow()` function and update the email queries to match your banks and payment providers:

```javascript
const queries = [
  'from:your_bank@bank.com subject:"Transaction Alert" newer_than:7d',
  'subject:(receipt OR payment OR purchase) -category:promotions is:unread newer_than:7d',
  // Add more queries as needed
];
```

### Customize Categories

Edit the `CATEGORIES` constant in `Code.gs`:

```javascript
const CATEGORIES = [
  'Food', 'Transport', 'Utilities', 'Travel', 
  'Entertainment', 'Family', 'Shopping', 'Groceries',
  'Allowance', 'Gifts', 'Healthcare', 'Subscriptions',
  'Investments', 'Tuition', 'Paycheck', 'Other'
];
```

### Adjust Gmail Scan Frequency

In `setupGmailTrigger()`, change the frequency:

```javascript
.everyHours(1)  // Change 1 to desired hours
```

---

## Data Storage

- **Transactions Sheet**: Raw transaction data with 6 columns (Date, Note, Amount, Category, Type, Source)
- **Dashboard Sheet**: Auto-generated analytics and summaries (regenerated on each refresh)
- **Script Properties**: Stores processed email IDs to prevent duplicates (max 500 tracked)

---

## Limitations & Notes

1. **Email Parsing**: Complex receipt formats may not be recognized correctly
2. **Amount Extraction**: Works with SGD, USD, and standard currency formats
3. **Duplicate Prevention**: Limited to tracking last 500 processed emails
4. **Timezone**: Uses your Google Account's timezone for timestamps
5. **Manual Deletions**: Deleting rows shifts all row indices; refresh dashboard after manual sheet edits

---

## Troubleshooting

### Gmail Scanning Isn't Working

- Check if the Gmail trigger is enabled: **💰 Tracker → Setup Gmail Trigger**
- Review Apps Script execution logs: **Extensions → Apps Script → Execution log**
- Verify email queries match your actual email subjects/senders

### Dashboard Shows No Data

- Ensure at least one transaction has been added
- Click **💰 Tracker → Refresh Dashboard** to regenerate
- Check if transactions are in the correct `Transactions` sheet

### Amounts Not Being Extracted

- Email may not contain recognizable amount patterns
- Check the email body for currency symbols (SGD, USD, $, etc.)
- Update `parseEmailTransaction()` with custom regex patterns if needed

---

## Security Considerations

- **Google Sheet Access**: Control via Google Drive sharing settings
- **Gmail Permissions**: The script only reads emails (no modification)
- **Processed Email IDs**: Stored locally in Script Properties (not shared)
- **Web App Deployment**: Set access restrictions according to your privacy needs

---

## Future Enhancements

- [ ] Export to CSV/PDF reports
- [ ] Budget alerts and limits
- [ ] Recurring transaction templates
- [ ] OCR receipt scanning
- [ ] Multi-currency support with conversion rates
- [ ] Mobile app integration
- [ ] Custom spending insights and recommendations

---

## License

This project is provided as-is for personal use. Modify and distribute as needed.

---

## Support

For issues or questions, review the code comments or the troubleshooting section above. Logs are available in the Apps Script dashboard under "Execution log".
