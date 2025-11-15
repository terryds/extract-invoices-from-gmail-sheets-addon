// --- Constants ---
const OPENAI_API_URL = 'https://api.openai.com/v1/chat/completions';
const GPT_MODEL = 'gpt-4o-mini';
const USER_PROP_KEY = 'GMAILINVOICETRACKER_OPENAI_API_KEY';

// --- Main Function (runs when the script is opened) ---
/**
 * Opens a sidebar in the spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('Gmail Invoice Parser')
      .addItem('Open Gmail Invoice Parser', 'showSidebar')
      .addToUi();
  // Or use DocumentApp or GmailApp depending on where you want the UI
  // GmailApp.getUi().createAddonMenu().addItem('Open Tracker', 'showSidebar').addToUi();
}

/**
 * Shows the sidebar interface.
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
      .setTitle('Extract Invoices from Gmail');
  // Use SpreadsheetApp, DocumentApp, or GmailApp depending on the host application
  SpreadsheetApp.getUi().showSidebar(html);
  // GmailApp.getUi().showSidebar(html);
}

// --- Server-side Functions ---

/**
 * Processes Gmail invoices within a specified date range.
 * Called from the client-side script.
 *
 * @param {string} startDateString The start date in 'YYYY-MM-DD' format.
 * @param {string} endDateString The end date in 'YYYY-MM-DD' format.
 * @param {string} apiKey The OpenAI API key supplied by the user.
 * @return {object} An object containing { invoiceDataArray: Array<object>, statusMessage: string }.
 */
function processInvoices(startDateString, endDateString, apiKey) {
  const userProperties = PropertiesService.getUserProperties();
  let trimmedApiKey = (apiKey || '').trim();
  if (!trimmedApiKey) {
    trimmedApiKey = userProperties.getProperty(USER_PROP_KEY) || '';
  }
  if (!trimmedApiKey) {
    const statusMessage = 'Error: Please provide a valid OpenAI API key.';
    Logger.log(statusMessage);
    return { invoiceDataArray: [], statusMessage };
  }

  let threadsFound = 0;
  let messagesSearched = 0;
  let messagesProcessed = 0;
  let invoicesExtracted = 0;
  let statusMessage = '';

  try {
    const startDate = new Date(startDateString);
    const endDate = new Date(endDateString);
    // Add one day to the end date to include the entire day
    endDate.setDate(endDate.getDate() + 1);

    const query = `subject:(invoice OR receipt) after:${startDate.toISOString().slice(0, 10)} before:${endDate.toISOString().slice(0, 10)}`;
    // Logger.log(`Searching Gmail with query: ${query}`);

    const threads = GmailApp.search(query);
    threadsFound = threads.length;
    let allInvoiceData = [];

    // Logger.log(`Found ${threadsFound} threads.`);

    threads.forEach(thread => {
      const messages = thread.getMessages();
      messagesSearched += messages.length; // Increment total messages searched

      messages.forEach(message => {
        // Check if the message is within the exact date range (Gmail search can be approximate)
        const messageDate = message.getDate();
        if (messageDate >= startDate && messageDate < endDate) {
          // Logger.log(`Processing message: Subject - ${message.getSubject()}, Date - ${messageDate}`);
          const body = message.getPlainBody(); // Use plain body for potentially easier parsing
          if (body) {
            messagesProcessed++; // Increment count of messages actually processed
            const extractedData = extractInvoiceDetailsFromAI(body, trimmedApiKey);
            if (extractedData && extractedData.amount && extractedData.currency) {
               // Add message date if AI doesn't reliably extract it
               if (!extractedData.date) {
                 extractedData.date = Utilities.formatDate(messageDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
               }
               // Add subject as potential description
               if (!extractedData.description) {
                 extractedData.description = message.getSubject();
               }
               allInvoiceData.push(extractedData);
               invoicesExtracted++; // Increment count of successfully extracted invoices
               // Logger.log(`Extracted data: ${JSON.stringify(extractedData)}`);
            } else {
              // Logger.log(`Could not extract sufficient data from message: ${message.getSubject()}`);
            }
          } else {
            // Logger.log(`Message body is empty: ${message.getSubject()}`);
          }
        } else {
          // Logger.log(`Message date ${messageDate} outside range ${startDate} - ${endDate}`);
        }
      });
    });

    if (allInvoiceData.length > 0) {
        statusMessage = `Processed ${threadsFound} threads (${messagesSearched} messages). ` +
                        `Attempted extraction on ${messagesProcessed} messages. ` +
                        `Successfully extracted ${invoicesExtracted} invoices.`;
    } else {
        statusMessage = `Processed ${threadsFound} threads (${messagesSearched} messages). ` +
                        `Attempted extraction on ${messagesProcessed} messages. ` +
                        `No valid invoice data extracted.`;
    }

    // Logger.log(statusMessage);
    return { invoiceDataArray: allInvoiceData, statusMessage: statusMessage };

  } catch (error) {
    Logger.log(`Error in processInvoices: ${error.toString()}\n${error.stack}`);
    // Provide a user-friendly error message back to the client
    statusMessage = `Error: ${error.message}. Check logs for details.`;
    return { invoiceDataArray: [], statusMessage: statusMessage };
  }
}

/**
 * Calls OpenAI API to extract structured data from email body text.
 *
 * @param {string} emailBody The plain text body of the email.
 * @param {string} apiKey The OpenAI API key supplied by the user.
 * @return {object | null} An object containing extracted data (e.g., { date, amount, currency, description, vendor }) or null if extraction fails.
 */
function extractInvoiceDetailsFromAI(emailBody, apiKey) {
  if (!apiKey) {
    Logger.log('OpenAI API key missing.');
    throw new Error('OpenAI API key is required to process invoices.');
  }

  // Truncate long bodies to avoid exceeding token limits
  const MAX_BODY_LENGTH = 8000; // Adjust as needed based on typical invoice size and token limits
  const truncatedBody = emailBody.length > MAX_BODY_LENGTH ? emailBody.substring(0, MAX_BODY_LENGTH) + '...' : emailBody;

  const prompt = `Extract the following details from this invoice text. Respond ONLY with a JSON object containing these keys: 'date' (YYYY-MM-DD format, if found), 'amount' (numeric value), 'currency' (the 3-letter ISO 4217 currency code, e.g., USD, EUR, GBP, IDR - convert symbols/abbreviations like $, £, €, Rp if possible), 'description' (brief description of the item/service), 'vendor' (name of the vendor/sender). If a value isn't found, omit the key or set it to null.\n\nInvoice Text:\n---\n${truncatedBody}\n---\nJSON Output:`;

  const payload = {
    model: GPT_MODEL,
    messages: [
      { role: 'system', content: 'You are an assistant that extracts structured data from invoices and responds only in JSON format.' },
      { role: 'user', content: prompt }
    ],
    temperature: 0.2, // Lower temperature for more deterministic output
    max_tokens: 150, // Adjust token limit as needed
    response_format: { type: "json_object" } // Request JSON output format if model supports it
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true // Prevent script from stopping on HTTP errors, allowing us to log them
  };

  try {
    Logger.log(`Sending request to OpenAI for body snippet: ${truncatedBody.substring(0, 100)}...`);
    const response = UrlFetchApp.fetch(OPENAI_API_URL, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();

    Logger.log(`OpenAI Response Code: ${responseCode}`);

    if (responseCode === 200) {
      const jsonResponse = JSON.parse(responseBody);
      if (jsonResponse.choices && jsonResponse.choices.length > 0) {
        const messageContent = jsonResponse.choices[0].message.content;
        Logger.log(`OpenAI Raw Response Content: ${messageContent}`);
        try {
          // The actual JSON is nested within the 'content'
          const extractedJson = JSON.parse(messageContent);
          // Basic validation
          if (extractedJson && typeof extractedJson.amount === 'number' && typeof extractedJson.currency === 'string') {
             return extractedJson;
          } else {
            Logger.log(`Extracted JSON missing required fields (amount, currency): ${messageContent}`);
            return null;
          }
        } catch (e) {
          Logger.log(`Failed to parse JSON from OpenAI response content: ${messageContent}. Error: ${e}`);
          return null;
        }
      } else {
         Logger.log(`OpenAI response structure unexpected or choices empty: ${responseBody}`);
         return null;
      }
    } else {
      Logger.log(`OpenAI API Error: ${responseCode} - ${responseBody}`);
      // Consider throwing a more specific error or returning a structured error object
      return null;
    }
  } catch (error) {
    Logger.log(`Error calling OpenAI API: ${error.toString()}
${error.stack}`);
    return null;
  }
}

/**
 * Converts an array of invoice data objects into a CSV string.
 *
 * @param {Array<object>} data An array of objects, where each object represents an invoice.
 * @return {string} A CSV formatted string.
 */
function convertToCsv(data) {
  if (!data || data.length === 0) {
    return '';
  }

  // Dynamically determine headers from the first object, ensuring consistent order
  const headers = ['date', 'vendor', 'description', 'amount', 'currency']; // Define desired order
  const headerRow = headers.map(h => `"${h}"`).join(',');

  const rows = data.map(row => {
    return headers.map(header => {
      const value = row[header] !== undefined && row[header] !== null ? row[header] : '';
      // Escape double quotes within values by doubling them
      const escapedValue = value.toString().replace(/"/g, '""');
      return `"${escapedValue}"`; // Enclose all fields in double quotes
    }).join(',');
  });

  return `${headerRow}\n${rows.join('\n')}`;
}

// --- New Functions for Sidebar Interaction ---

/**
 * Generates a CSV string from an array of invoice data objects.
 * Called from the client-side script for the download button.
 *
 * @param {Array<object>} invoiceDataArray An array of invoice objects.
 * @return {string} A CSV formatted string.
 */
function generateCsvString(invoiceDataArray) {
  try {
    if (!invoiceDataArray || invoiceDataArray.length === 0) {
      return ''; // Or return an error message appropriate for the client
    }
    return convertToCsv(invoiceDataArray);
  } catch (error) {
    Logger.log(`Error generating CSV string: ${error.toString()}`);
    // Return an error string that the client-side can check for
    return `Error: Could not generate CSV. ${error.message}`;
  }
}

/**
 * Appends invoice data to the active Google Sheet.
 * Called from the client-side script.
 *
 * @param {Array<object>} invoiceDataArray An array of invoice objects.
 * @return {string} A status message indicating success or failure.
 */
function appendDataToSheet(invoiceDataArray) {
  if (!invoiceDataArray || invoiceDataArray.length === 0) {
    return 'No data provided to insert.';
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getActiveSheet(); // Or specify a sheet name: ss.getSheetByName('Invoices') || ss.insertSheet('Invoices');
    const headers = ['date', 'vendor', 'description', 'amount', 'currency']; // Must match the order in convertToCsv and desired sheet order

    // Prepare data rows in the correct order
    const dataToAppend = invoiceDataArray.map(row => {
      return headers.map(header => {
        return row[header] !== undefined && row[header] !== null ? row[header] : '';
      });
    });

    let startRow = sheet.getLastRow() + 1;

    // Add header row if the sheet is empty or only has headers
    if (sheet.getLastRow() < 1) { // Check if sheet is completely empty
      sheet.appendRow(headers.map(h => h.charAt(0).toUpperCase() + h.slice(1))); // Capitalize headers
      startRow = 2; // Data starts on the second row
    } else if (sheet.getLastRow() === 1) {
       // Check if the first row looks like our header row (basic check)
       const existingHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
       const isHeaderPresent = headers.every((h, i) => 
           existingHeaders[i].toString().toLowerCase() === h.toLowerCase()
       );
       if (!isHeaderPresent) {
          // If first row exists but isn't our header, prepend header
          // This is less common, usually we append. Consider inserting row 1 if needed.
          // For simplicity, let's just append header if sheet was empty or didn't have *our* header in row 1.
          // A more robust check might be needed depending on expected sheet state.
           sheet.insertRowBefore(1).getRange(1, 1, 1, headers.length).setValues([headers.map(h => h.charAt(0).toUpperCase() + h.slice(1))]);
           startRow = sheet.getLastRow() + 1; // Recalculate start row after potential insert
       } else {
         // Header row already exists
         startRow = sheet.getLastRow() + 1;
       }
    } // else: sheet has data, startRow is correctly set to lastRow + 1

    if (dataToAppend.length > 0) {
      // Append all data at once
      sheet.getRange(startRow, 1, dataToAppend.length, headers.length).setValues(dataToAppend);
      return `Successfully inserted ${dataToAppend.length} rows into sheet '${sheet.getName()}'.`;
    } else {
      return 'No data rows to insert.';
    }

  } catch (error) {
    Logger.log(`Error appending data to sheet: ${error.toString()}
${error.stack}`);
    return `Error inserting data: ${error.message}. Check logs for details.`;
  }
}

/**
 * Saves the provided API key into the user's properties for future sessions.
 *
 * @param {string} apiKey The OpenAI API key to store.
 * @return {string} A confirmation message.
 */
function saveUserApiKey(apiKey) {
  const trimmedApiKey = (apiKey || '').trim();
  if (!trimmedApiKey) {
    throw new Error('Cannot save an empty OpenAI API key.');
  }
  PropertiesService.getUserProperties().setProperty(USER_PROP_KEY, trimmedApiKey);
  return 'OpenAI API key saved for your account.';
}

/**
 * Retrieves the stored API key for the current user.
 *
 * @return {string} The saved OpenAI API key or an empty string.
 */
function getUserApiKey() {
  return PropertiesService.getUserProperties().getProperty(USER_PROP_KEY) || '';
}
