function onNewMessageCompose(event) {
  try {
    Office.context.mailbox.item.body.setSignatureAsync(
      'DGMTS SIGNATURE TEST - Automatic activation successful',
      { coercionType: Office.CoercionType.Html },
      function (result) {
        if (result.status !== Office.AsyncResultStatus.Succeeded) console.error(result.error);
        event.completed();
      }
    );
  } catch (error) {
    console.error(error);
    event.completed();
  }
}
Office.actions.associate('onNewMessageCompose', onNewMessageCompose);
