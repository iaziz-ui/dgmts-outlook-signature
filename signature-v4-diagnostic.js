function onNewMessageCompose(event) {
    try {
        Office.context.mailbox.item.body.setSignatureAsync(
            "<p><b>DGMTS V4 - Diagnostic Test Successful</b></p>",
            {
                coercionType: Office.CoercionType.Html
            },
            function (result) {
                console.log(
                    "DGMTS Diagnostic:",
                    result.status
                );

                event.completed();
            }
        );
    } catch (error) {
        console.error("DGMTS Diagnostic:", error);
        event.completed();
    }
}

Office.actions.associate(
    "onNewMessageCompose",
    onNewMessageCompose
);
