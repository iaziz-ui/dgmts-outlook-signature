
import {
    createNestablePublicClientApplication
} from "@azure/msal-browser";

Office.onReady(function () {
    console.log("DGMTS V4: Office.js initialized");
});

/* =========================================
   DGMTS CORPORATE SIGNATURE V4
   Dynamic Microsoft 365 Employee Profile
   ========================================= */

const msalConfig = {
    auth: {
        clientId: "0b0dd6ea-a18d-43dc-8d31-bd0d445aae92",
        authority: "https://login.microsoftonline.com/781adeee-9174-4f1d-8ed3-58d538a6cc5a",
        supportsNestedAppAuth: true
    }
};

const CONFIG = {
    blue: "#245E9C",

    companyName:
        "Dulles Geotechnical and Material Testing Services Inc.",

    website:
        "https://www.dullesgeotechnical.com",

    websiteText:
        "www.dullesgeotechnical.com",

    logoUrl:
        "https://iaziz-ui.github.io/dgmts-outlook-signature/dgmts-geo5-logo-v3.png",

    logoWidth: 160,

    profileTimeout: 15000,

    offices: [
        {
            city: "Chantilly",
            state: "VA",
            address:
                "14155 Sullyfield Circle, Suite H, Chantilly, VA 20151"
        },
        {
            city: "Washington",
            state: "DC",
            address:
                "100 M Street SE, Suite 600, Washington, DC 20003"
        },
        {
            city: "Upper Marlboro",
            state: "MD",
            address:
                "1001 Prince George’s Blvd, Suite 800, Upper Marlboro, MD 20774"
        },
        {
            city: "Hampton",
            state: "VA",
            address:
                "2024 Exploration Way, Hampton, VA 23666"
        }
    ],

    confidentiality:
        "Confidential: For intended recipient only, " +
        "if received in error delete and notify the sender"
};

let msalInstancePromise;

/* =========================================
   GENERAL FUNCTIONS
   ========================================= */

function clean(value) {
    return String(value ?? "").trim();
}

function escapeHtml(value) {
    return clean(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

function logMessage(message) {
    console.log("DGMTS V4: " + message);
}

function withTimeout(promise, milliseconds) {

    let timer;

    return Promise.race([
        promise,

        new Promise(function (_, reject) {

            timer = setTimeout(function () {

                reject(
                    new Error("Profile retrieval timeout")
                );

            }, milliseconds);

        })

    ]).finally(function () {

        clearTimeout(timer);

    });
}

/* =========================================
   MICROSOFT GRAPH AUTHENTICATION
   ========================================= */

async function getMsalInstance() {

    if (!msalInstancePromise) {

        msalInstancePromise =
            createNestablePublicClientApplication(
                msalConfig
            ).catch(function (error) {

                msalInstancePromise = undefined;

                throw error;

            });
    }

    return msalInstancePromise;
}

/* =========================================
   EMPLOYEE PROFILE RETRIEVAL
   ========================================= */

async function getEmployeeProfile() {

    logMessage("Starting employee profile retrieval");

    const loginHint = clean(
        Office.context.mailbox.userProfile.emailAddress
    );

    if (!loginHint) {
        throw new Error("Mailbox email unavailable");
    }

    const msalInstance = await getMsalInstance();

    logMessage("Requesting Microsoft Graph token");

    const tokenRequest = {
        scopes: ["User.Read"],
        loginHint: loginHint
    };

    const account =
        msalInstance.getAccountByUsername(loginHint);

    if (account) {
        tokenRequest.account = account;
    }

    const token =
        await msalInstance.acquireTokenSilent(
            tokenRequest
        );

    if (!token || !token.accessToken) {
        throw new Error("Access token unavailable");
    }

    logMessage("Authentication successful");

    const fields = [
        "displayName",
        "jobTitle",
        "businessPhones",
        "mobilePhone",
        "mail",
        "userPrincipalName",
        "officeLocation",
        "streetAddress",
        "city",
        "state",
        "postalCode",
        "onPremisesExtensionAttributes"
    ].join(",");

    const response = await fetch(

        "https://graph.microsoft.com/v1.0/me?$select=" +
        fields,

        {
            method: "GET",

            headers: {
                Authorization:
                    "Bearer " + token.accessToken,

                Accept:
                    "application/json"
            }
        }
    );

    if (!response.ok) {

        throw new Error(
            "Microsoft Graph HTTP error: " +
            response.status
        );
    }

    const profile = await response.json();

    /* Verify that the profile belongs
       to the current Outlook mailbox. */

    const expectedEmail =
        loginHint.toLowerCase();

    const identities = [
        profile.mail,
        profile.userPrincipalName
    ]
        .filter(Boolean)
        .map(function (value) {

            return clean(value).toLowerCase();

        });

    if (!identities.includes(expectedEmail)) {
        throw new Error("Mailbox identity mismatch");
    }

    if (!clean(profile.displayName)) {
        throw new Error("Employee name unavailable");
    }

    logMessage("Employee profile retrieved successfully");

    return profile;
}

/* =========================================
   PROFESSIONAL QUALIFICATIONS
   ========================================= */

function getQualifications(profile) {

    const attributes =
        profile.onPremisesExtensionAttributes || {};

    return clean(
        attributes.extensionAttribute1
    ).replace(/^[,\s]+/, "");
}

/* =========================================
   TELEPHONE NUMBER FORMATTING
   ========================================= */

function telephoneLink(number) {

    const original = clean(number);

    const digits =
        original.replace(/\D/g, "");

    if (digits.length === 10) {
        return "+1" + digits;
    }

    if (
        digits.length === 11 &&
        digits.startsWith("1")
    ) {
        return "+" + digits;
    }

    if (
        original.startsWith("+") &&
        digits.length >= 7 &&
        digits.length <= 15
    ) {
        return "+" + digits;
    }

    return "";
}

function phoneRow(label, number) {

    const value = clean(number);

    if (!value) {
        return "";
    }

    const link = telephoneLink(value);

    const numberHtml = link

        ? '<a href="tel:' +
          escapeHtml(link) +
          '" style="color:' +
          CONFIG.blue +
          ';text-decoration:none;font-weight:bold;">' +
          escapeHtml(value) +
          '</a>'

        : escapeHtml(value);

    return [

        '<tr>',

        '<td style="padding:0 5px 0 0;',
        'font-size:10pt;line-height:12pt;',
        'font-weight:bold;">',

        escapeHtml(label),

        ':</td>',

        '<td style="padding:0;',
        'font-size:10pt;line-height:12pt;',
        'font-weight:bold;color:',

        CONFIG.blue,

        ';">',

        numberHtml,

        '</td>',

        '</tr>'

    ].join("");
}

/* =========================================
   OFFICE ADDRESS ORDER
   ========================================= */

function getOfficeAddresses(profile) {

    const city =
        clean(profile.city).toLowerCase();

    const state =
        clean(profile.state).toLowerCase();

    const offices =
        CONFIG.offices.slice();

    const matchingOffice =
        offices.findIndex(function (office) {

            return (
                office.city.toLowerCase() === city &&
                office.state.toLowerCase() === state
            );

        });

    if (matchingOffice > 0) {

        const selected =
            offices.splice(matchingOffice, 1)[0];

        offices.unshift(selected);
    }

    return offices.map(function (office) {

        return escapeHtml(office.address);

    }).join("<br>");
}

/* =========================================
   CORPORATE SIGNATURE DESIGN
   ========================================= */

function buildSignature(profile) {

    const employeeName =
        escapeHtml(profile.displayName);

    const qualifications =
        escapeHtml(getQualifications(profile));

    const jobTitle =
        escapeHtml(profile.jobTitle);

    const officePhone =
        (profile.businessPhones || [])[0] || "";

    const mobilePhone =
        profile.mobilePhone || "";

    const officeAddresses =
        getOfficeAddresses(profile);

    const phoneRows =
        phoneRow("Office", officePhone) +
        phoneRow("Cell", mobilePhone);

    return [

        '<table cellpadding="0" cellspacing="0" border="0"',

        ' style="font-family:Arial,sans-serif;',
        'color:#000000;border-collapse:collapse;',
        'margin:2px 0 0 0;padding:0;">',

        '<tr>',

        /* Logo */

        '<td width="160" valign="middle"',

        ' style="width:160px;',
        'padding:0 10px 0 0;',
        'border-right:3px solid ',

        CONFIG.blue,

        ';">',

        '<img src="',

        escapeHtml(CONFIG.logoUrl),

        '" width="',

        CONFIG.logoWidth,

        '" style="display:block;border:0;',
        'width:160px;height:auto;"',

        ' alt="DGMTS - GEO5 Authorized Partner">',

        '</td>',

        /* Employee information */

        '<td valign="top"',

        ' style="padding:0 0 0 10px;">',

        '<div style="font-size:12pt;',
        'font-weight:bold;line-height:14pt;',
        'margin:0;padding:0;">',

        employeeName,

        qualifications

            ? '<span style="font-size:10pt;' +
              'font-weight:normal;">, ' +
              qualifications +
              '</span>'

            : "",

        '</div>',

        /* Designation */

        jobTitle

            ? '<div style="font-size:11pt;' +
              'font-weight:bold;color:' +
              CONFIG.blue +
              ';line-height:13pt;' +
              'margin:0;padding:0;">' +
              jobTitle +
              '</div>'

            : "",

        /* Telephone numbers */

        phoneRows

            ? '<table cellpadding="0" cellspacing="0"' +
              ' border="0" style="border-collapse:collapse;' +
              'font-family:Arial,sans-serif;' +
              'margin:0;padding:0;">' +
              phoneRows +
              '</table>'

            : "",

        /* Company name */

        '<div style="font-size:10pt;',
        'font-weight:bold;color:',

        CONFIG.blue,

        ';line-height:12pt;margin:0;padding:0;">',

        escapeHtml(CONFIG.companyName),

        '</div>',

        /* Website */

        '<div style="font-size:10pt;',
        'line-height:12pt;margin:0;padding:0;">',

        '<a href="',

        escapeHtml(CONFIG.website),

        '" style="color:',

        CONFIG.blue,

        ';text-decoration:underline;">',

        escapeHtml(CONFIG.websiteText),

        '</a>',

        '</div>',

        /* All four office addresses */

        '<div style="font-size:9pt;',
        'line-height:11pt;margin:0;padding:0;">',

        officeAddresses,

        '</div>',

        /* Confidentiality statement */

        '<div style="font-size:8pt;',
        'line-height:10pt;',
        'margin:2px 0 0 0;padding:0;">',

        escapeHtml(CONFIG.confidentiality),

        '</div>',

        '</td>',

        '</tr>',

        '</table>'

    ].join("");
}

/* =========================================
   INSERT SIGNATURE INTO OUTLOOK
   ========================================= */

function insertSignature(signature) {

    return new Promise(function (resolve, reject) {

        const item =
            Office.context.mailbox.item;

        if (
            !item ||
            !item.body ||
            typeof item.body.setSignatureAsync !== "function"
        ) {

            reject(
                new Error(
                    "Signature insertion is not supported"
                )
            );

            return;
        }

        item.body.setSignatureAsync(

            signature,

            {
                coercionType:
                    Office.CoercionType.Html
            },

            function (result) {

                if (
                    result.status ===
                    Office.AsyncResultStatus.Succeeded
                ) {

                    resolve();

                } else {

                    reject(
                        result.error ||
                        new Error("Signature insertion failed")
                    );

                }
            }
        );
    });
}

/* =========================================
   OUTLOOK COMPOSE EVENT
   ========================================= */

async function onNewMessageCompose(event) {

    try {

        logMessage("Compose event triggered");

        const profile = await withTimeout(

            getEmployeeProfile(),

            CONFIG.profileTimeout
        );

        const signature =
            buildSignature(profile);

        await insertSignature(signature);

        logMessage(
            "Dynamic signature inserted successfully"
        );

    } catch (error) {

        console.error(

            "DGMTS V4: Signature failed",

            error?.name || "Unknown error",
            error?.errorCode || error?.code || "",
            error?.message || "",
            error?.stack || ""
        );

        /* Do not insert another employee's
           information or a hard-coded signature
           when authentication fails. */

    } finally {

        event.completed();

    }
}

/* =========================================
   REGISTER OUTLOOK EVENT HANDLER
   ========================================= */

Office.actions.associate(

    "onNewMessageCompose",

    onNewMessageCompose
);
