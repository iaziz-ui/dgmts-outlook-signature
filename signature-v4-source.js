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

let msalInstance;

Office.onReady(function () {
    console.log("DGMTS V4: Office initialized");
});

function escapeHtml(value) {
    return String(value || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

async function getEmployeeProfile() {

    if (!msalInstance) {
        msalInstance =
            await createNestablePublicClientApplication(
                msalConfig
            );
    }

    const loginHint =
        Office.context.mailbox.userProfile.emailAddress;

    const account =
        msalInstance.getAccountByUsername(loginHint);

    const request = {
        scopes: ["User.Read"],
        loginHint: loginHint
    };

    if (account) {
        request.account = account;
    }

    const token = account
        ? await msalInstance.acquireTokenSilent(request)
        : await msalInstance.ssoSilent(request);

    const response = await fetch(
        "https://graph.microsoft.com/v1.0/me" +
        "?$select=displayName,jobTitle,businessPhones," +
        "mobilePhone,mail,userPrincipalName",
        {
            headers: {
                Authorization: "Bearer " + token.accessToken
            }
        }
    );

    if (!response.ok) {
        throw new Error(
            "Microsoft Graph request failed: " +
            response.status
        );
    }

    const profile = await response.json();

    const expectedEmail = loginHint.toLowerCase();

    const identities = [
        profile.mail,
        profile.userPrincipalName
    ].filter(Boolean).map(
        value => value.toLowerCase()
    );

    if (!identities.includes(expectedEmail)) {
        throw new Error("Mailbox identity mismatch");
    }

    if (!profile.displayName) {
        throw new Error("Employee name unavailable");
    }

    return profile;
}

function phoneRow(label, number) {

    if (!number || !String(number).trim()) {
        return "";
    }

    return [
        '<tr>',
        '<td style="padding-right:5px;">',
        escapeHtml(label),
        ':</td>',
        '<td style="color:#205B9F;">',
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
        ' style="font-family:Arial,sans-serif;color:#000000;',
        'border-collapse:collapse;margin-top:8px;">',

        '<tr>',

        '<td width="220" valign="middle"',
        ' style="padding:0 8px 0 0;',
        'border-right:4px solid #245E9C;">',

        '<img src="https://iaziz-ui.github.io/',
        'dgmts-outlook-signature/dgmts-geo5-logo-v2.png"',
        ' width="220"',
        ' style="display:block;border:0;',
        'width:220px;height:auto;"',
        ' alt="DGMTS - GEO5 Authorized Partner">',

        '</td>',

        '<td valign="top" style="padding:0 0 0 8px;">',

        '<div style="font-size:15pt;font-weight:bold;',
        'line-height:16pt;">',
        employeeName,
        '</div>',

        jobTitle
            ? '<div style="font-size:15pt;' +
              'font-weight:bold;color:#FF0000;' +
              'line-height:16pt;">' +
              jobTitle + '</div>'
            : '',

        '<table cellpadding="0" cellspacing="0" border="0"',
        ' style="font-family:Arial,sans-serif;',
        'font-size:10pt;font-weight:bold;">',

        phoneRow("Office", officePhone),
        phoneRow("Cell", mobilePhone),

        '</table>',

        '<div style="font-size:11pt;font-weight:bold;',
        'line-height:13pt;">',
        'Dulles Geotechnical and Material Testing Services Inc.',
        '</div>',

        '<div style="font-size:11pt;line-height:13pt;">',
        '<a href="https://www.dullesgeotechnical.com"',
        ' style="color:#36758B;text-decoration:underline;">',
        'www.dullesgeotechnical.com',
        '</a>',
        '</div>',

        '<div style="font-size:10pt;line-height:12pt;">',
        '14155 Sullyfield Circle, Suite H, Chantilly, VA 20151<br>',
        '100 M Street SE, Suite 600, Washington, DC 20003<br>',
        '1001 Prince George’s Blvd, Suite 800, Upper Marlboro, MD 20774<br>',
        '2024 Exploration Way, Hampton, VA 23666',
        '</div>',

        '<div style="font-size:7pt;line-height:9pt;',
        'margin-top:3px;">',
        'Confidential: For intended recipient only, ',
        'if received in error delete and notify the sender',
        '</div>',

        '</td>',
        '</tr>',
        '</table>'

    ].join("");
}

async function onNewMessageCompose(event) {

    let completed = false;

    function finish() {
        if (!completed) {
            completed = true;
            event.completed();
        }
    }

    try {

        console.log("DGMTS V4: Compose event triggered");

        const profile = await getEmployeeProfile();

        const signature = buildSignature(profile);

        await new Promise(function (resolve, reject) {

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

        console.log("DGMTS V4: Signature inserted");

    } catch (error) {

        console.error(
            "DGMTS V4: Signature failed",
            error.code || error.name || "Unknown error"
        );

    } finally {

        finish();

    }
}

Office.actions.associate(
    "onNewMessageCompose",
    onNewMessageCompose
);
