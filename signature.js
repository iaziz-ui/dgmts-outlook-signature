/* Pilot only: no directory access or credentials stored. */
function escapeHtml(s) { return String(s || "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;", "'":"&#39;"})[c]); }
function signature(p) {
 return `<table cellpadding="0" cellspacing="0" border="0" style="font-family:Arial,sans-serif;color:#000;border-collapse:collapse;margin-top:8px"><tr><td width="220" valign="middle" style="padding:0 8px 0 0;border-right:4px solid #245E9C"><img src="https://iaziz-ui.github.io/dgmts-outlook-signature/dgmts-geo5-logo-v2.png" width="220" style="display:block;border:0;width:220px;height:auto" alt="DGMTS - GEO5 Authorized Partner"></td><td valign="top" style="padding:0 0 0 8px"><div style="font-size:15pt;font-weight:bold;line-height:16pt">${escapeHtml(p.name)}</div><div style="font-size:11pt;font-weight:bold;line-height:13pt">Dulles Geotechnical and Material Testing Services Inc.</div><div style="font-size:11pt;line-height:13pt"><a href="https://www.dullesgeotechnical.com" style="color:#36758B;text-decoration:underline">www.dullesgeotechnical.com</a></div><div style="font-size:10pt;line-height:12pt">14155 Sullyfield Circle, Suite H, Chantilly, VA 20151<br>100 M Street SE, Suite 600, Washington, DC 20003<br>1001 Prince George&rsquo;s Blvd, Suite 800, Upper Marlboro, MD 20774<br>2024 Exploration Way, Hampton, VA 23666</div><div style="font-size:7pt;line-height:9pt;margin-top:3px">Confidential: For intended recipient only, if received in error delete and notify the sender</div></td></tr></table>`;
}
function onNewMessageCompose(event) {
 let finished=false; const done=()=>{if(!finished){finished=true;event.completed();}};
 try {
 const mailbox=Office.context.mailbox;
 if (!mailbox.item.body.setSignatureAsync) {done();return;}
 const pilot={name:mailbox.userProfile.displayName};
 mailbox.item.body.setSignatureAsync(signature(pilot),{coercionType:Office.CoercionType.Html},result=>{if(result.status!==Office.AsyncResultStatus.Succeeded) console.error(result.error.message);done();});
 } catch(e){console.error(e);done();}
}
Office.actions.associate('onNewMessageCompose',onNewMessageCompose);
