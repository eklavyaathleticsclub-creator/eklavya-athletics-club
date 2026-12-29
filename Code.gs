// ==========================================
// DATABASE CONFIGURATION
// ==========================================

const SHEET_ID =
    "1NJ_0kfa2J_RWuDZas-0UBxn0B0WNgctD0ttFlLTcEgU";

const OWNER_EMAIL =
    "eklavyaathleticsclub@gmail.com";


// ==========================================
// GET OR CREATE SHEET
// ==========================================

function sheet_(name, headers) {

    const spreadsheet =
        SpreadsheetApp.openById(SHEET_ID);

    let sheet =
        spreadsheet.getSheetByName(name);

    if (!sheet) {

        sheet = spreadsheet.insertSheet(name);

        sheet.appendRow(headers);

        sheet.setFrozenRows(1);

    }

    return sheet;

}


// ==========================================
// CLEAN INPUT
// ==========================================

function clean_(value) {

    const text = String(value || "")
        .trim()
        .slice(0, 600);

    // Prevent spreadsheet formula injection

    if (/^[=+\-@]/.test(text)) {
        return "'" + text;
    }

    return text;

}


// ==========================================
// JSON RESPONSE
// ==========================================

function json_(data) {

    return ContentService
        .createTextOutput(
            JSON.stringify(data)
        )
        .setMimeType(
            ContentService.MimeType.JSON
        );

}


// ==========================================
// CREATE DATABASE TABLES
// Run this function once manually
// ==========================================

function setupDatabase() {

    sheet_("Enquiries", [
        "Date",
        "Name",
        "Phone",
        "Age",
        "Message"
    ]);

    sheet_("Reviews", [
        "Date",
        "Name",
        "Rating",
        "Review",
        "Approved"
    ]);

    SpreadsheetApp.flush();

    Logger.log("Database created successfully.");

}


// ==========================================
// RECEIVE WEBSITE FORM DATA
// ==========================================

function doPost(event) {

    try {

        let data = {};

        // Read JSON sent by the website

        if (
            event.postData &&
            event.postData.contents
        ) {

            data = JSON.parse(
                event.postData.contents
            );

        } else {

            data = event.parameter || {};

        }


        // Ignore spam submissions

        if (data.website) {

            return json_({
                ok: false,
                message: "Spam rejected."
            });

        }


        // Validate submission type

        if (
            !["review", "enquiry"]
                .includes(data.type)
        ) {

            return json_({
                ok: false,
                message: "Invalid form type."
            });

        }


        // Validate name and message

        if (
            !data.name ||
            !data.message ||
            data.name.length > 60 ||
            data.message.length > 600
        ) {

            return json_({
                ok: false,
                message: "Invalid name or message."
            });

        }


        // Validate rating

        const rating = Number(data.rating);

        if (
            data.type === "review" &&
            (
                !Number.isInteger(rating) ||
                rating < 1 ||
                rating > 5
            )
        ) {

            return json_({
                ok: false,
                message: "Invalid rating."
            });

        }


        // Validate phone number

        if (
            data.type === "enquiry" &&
            !/^\+?[0-9][0-9 ]{9,14}$/
                .test(data.phone || "")
        ) {

            return json_({
                ok: false,
                message: "Invalid phone number."
            });

        }


        // Prepare database row

        let row;

        let sheetName;

        let headers;


        if (data.type === "review") {

            sheetName = "Reviews";

            headers = [
                "Date",
                "Name",
                "Rating",
                "Review",
                "Approved"
            ];

            row = [

                new Date(),

                clean_(data.name),

                rating,

                clean_(data.message),

                "no"

            ];

        } else {

            sheetName = "Enquiries";

            headers = [
                "Date",
                "Name",
                "Phone",
                "Age",
                "Message"
            ];

            row = [

                new Date(),

                clean_(data.name),

                clean_(data.phone),

                clean_(data.age),

                clean_(data.message)

            ];

        }


        // Save data safely

        const lock =
            LockService.getScriptLock();

        if (!lock.tryLock(10000)) {

            return json_({
                ok: false,
                message: "Server is busy. Try again."
            });

        }

        try {

            sheet_(sheetName, headers)
                .appendRow(row);

            SpreadsheetApp.flush();

        } finally {

            lock.releaseLock();

        }


        // Send email notification

        if (OWNER_EMAIL) {

            try {

                MailApp.sendEmail(

                    OWNER_EMAIL,

                    "New Club " + data.type,

                    row.slice(1).join("\n")

                );

            } catch (emailError) {

                console.error(emailError);

            }

        }


        return json_({

            ok: true,

            message:
                "Submitted successfully."

        });


    } catch (error) {

        console.error(error);

        return json_({

            ok: false,

            message:
                "Server could not process submission."

        });

    }

}


// ==========================================
// DISPLAY APPROVED REVIEWS
// ==========================================

function doGet() {

    try {

        const sheet = sheet_("Reviews", [

            "Date",
            "Name",
            "Rating",
            "Review",
            "Approved"

        ]);

        const reviews = sheet
            .getDataRange()
            .getValues()
            .slice(1)
            .filter(row =>
                String(row[4])
                    .trim()
                    .toLowerCase() === "yes"
            )
            .slice(-50)
            .map(row => ({

                name: row[1],

                rating: row[2],

                message: row[3]

            }));

        return json_(reviews);

    } catch (error) {

        console.error(error);

        return json_([]);

    }

}