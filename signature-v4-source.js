import {
    createNestablePublicClientApplication
} from "@azure/msal-browser";

const msalConfig = {
    auth: {
        clientId: "0b0dd6ea-a18d-43dc-8d31-bd0d445aae92",
        authority: "https://login.microsoftonline.com/781adeee-9174-4f1d-8ed3-58d538a6cc5a",
        supportsNestedAppAuth: true
    }
};

const DGMTS_BLUE = "#245E9C";

let msalInstance;

function escapeHtml(value) {
    return String(value || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

function logMessage(message) {
    console.log("DGMTS V4: " + message);
}

async function getEmployeeProfile() {

    logMessage("Starting employee profile retrieval");

    const loginHint =
        Office.context.mailbox.userProfile.emailAddress;

    if (!loginHint) {
        throw new Error("Mailbox email unavailable");
    }

    if (!msalInstance) {

        logMessage("Initializing authentication");

        msalInstance =
            await createNestablePublicClientApplication(
                msalConfig
            );
    }

    logMessage("Requesting Microsoft Graph token");

    const tokenRequest = {
        scopes: ["User.Read"],
        loginHint: loginHint
    };

    const token =
        await msalInstance.acquireTokenSilent(
            tokenRequest
        );

    if (!token || !token.accessToken) {
        throw new Error("Access token unavailable");
    }

    logMessage("Authentication successful");

    const response = await fetch(
        "https://graph.microsoft.com/v1.0/me" +
        "?$select=displayName,jobTitle,businessPhones," +
        "mobilePhone,mail,userPrincipalName",
        {
            method: "GET",
            headers: {
                Authorization: "Bearer " + token.accessToken,
                Accept: "application/json"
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

    const expectedEmail =
        loginHint.trim().toLowerCase();

    const identities = [
        profile.mail,
        profile.userPrincipalName
    ]
        .filter(Boolean)
        .map(value =>
            String(value).trim().toLowerCase()
        );

    if (!identities.includes(expectedEmail)) {
        throw new Error("Mailbox identity mismatch");
    }

    if (!profile.displayName) {
        throw new Error("Employee name unavailable");
    }

    logMessage("Employee profile retrieved successfully");

    return profile;
}

function phoneRow(label, number) {

    if (!number || !String(number).trim()) {
        return "";
    }

    return [
        '<tr>',
        '<td style="padding:0 5px 0 0;',
        'font-weight:bold;">',
        escapeHtml(label),
        ':</td>',
        '<td style="padding:0;color:',
        DGMTS_BLUE,
        ';font-weight:bold;">',
        escapeHtml(number),
        '</td>',
        '</tr>'
    ].join("");
}

function buildSignature(profile) {

    const employeeName =
        escapeHtml(profile.displayName);

    const jobTitle =
        escapeHtml(profile.jobTitle);

    const officePhone =
        (profile.businessPhones || [])[0] || "";

    const mobilePhone =
        profile.mobilePhone || "";

    return [

        '<table cellpadding="0" cellspacing="0" border="0"',
        ' style="font-family:Arial,sans-serif;',
        'color:#000000;border-collapse:collapse;',
        'margin-top:4px;">',

        '<tr>',

        '<td width="165" valign="middle"',
        ' style="padding:0 6px 0 0;',
        'border-right:3px solid ',
        DGMTS_BLUE,
        ';">',

        '<img src="https://iaziz-ui.github.io/',
        'dgmts-outlook-signature/dgmts-geo5-logo-v2.png"',
        ' width="165"',
        ' style="display:block;border:0;',
        'width:165px;height:auto;"',
        ' alt="DGMTS - GEO5 Authorized Partner">',

        '</td>',

        '<td valign="top" style="padding:0 0 0 7px;">',

        '<div style="font-size:12pt;',
        'font-weight:bold;line-height:13pt;',
        'margin:0;padding:0;">',
        employeeName,
        '</div>',

        jobTitle
            ? '<div style="font-size:11pt;' +
              'font-weight:bold;color:' +
              DGMTS_BLUE +
              ';line-height:12pt;margin:0;padding:0;">' +
              jobTitle +
              '</div>'
            : '',

        '<table cellpadding="0" cellspacing="0" border="0"',
        ' style="font-family:Arial,sans-serif;',
        'font-size:9pt;line-height:10pt;',
        'margin:0;padding:0;">',

        phoneRow("Office", officePhone),
        phoneRow("Cell", mobilePhone),

        '</table>',

        '<div style="font-size:9pt;',
        'font-weight:bold;color:',
        DGMTS_BLUE,
        ';line-height:11pt;margin:0;">',
        'Dulles Geotechnical and Material Testing Services Inc.',
        '</div>',

        '<div style="font-size:9pt;line-height:10pt;">',

        '<a href="https://www.dullesgeotechnical.com"',
        ' style="color:',
        DGMTS_BLUE,
        ';text-decoration:underline;">',
        'www.dullesgeotechnical.com',
        '</a>',

        '</div>',

        '<div style="font-size:8pt;line-height:10pt;">',

        '14155 Sullyfield Circle, Suite H, Chantilly, VA 20151<br>',
        '100 M Street SE, Suite 600, Washington, DC 20003<br>',
        '1001 Prince George’s Blvd, Suite 800, Upper Marlboro, MD 20774<br>',
        '2024 Exploration Way, Hampton, VA 23666',

        '</div>',

        '<div style="font-size:6.5pt;',
        'line-height:8pt;margin-top:2px;">',

        'Confidential: For intended recipient only, ',
        'if received in error delete and notify the sender',

        '</div>',

        '</td>',
        '</tr>',
        '</table>'

    ].join("");
}

function insertSignature(signature) {

    return new Promise(function (resolve, reject) {

        Office.context.mailbox.item.body.setSignatureAsync(
            signature,
            {
                coercionType: Office.CoercionType.Html
            },
            function (result) {

                if (
                    result.status ===
                    Office.AsyncResultStatus.Succeeded
                ) {
                    resolve();
                } else {
                    reject(result.error);
                }

            }
        );

    });
}

async function onNewMessageCompose(event) {

    try {

        logMessage("Compose event triggered");

        const profile =
            await getEmployeeProfile();

        const signature =
            buildSignature(profile);

        await insertSignature(signature);

        logMessage("Dynamic signature inserted successfully");

    } catch (error) {

        console.error(
            "DGMTS V4: Signature failed",
            error.errorCode ||
            error.code ||
            error.name ||
            "Unknown error",
            error.message || ""
        );

    } finally {

        event.completed();

    }
}

Office.actions.associate(
    "onNewMessageCompose",
    onNewMessageCompose
);
