Office.onReady(function () {
    console.log("DGMTS Diagnostic: Office.js initialized");
});

function onNewMessageCompose(event) {
    console.log("DGMTS Diagnostic: Compose event triggered");

    try {
        Office.context.mailbox.item.body.setSignatureAsync(
            "<p><b>DGMTS V4 - Diagnostic Test Successful</b></p>",
            {
                coercionType: Office.CoercionType.Html
            },
            function (result) {
                console.log(
                    "DGMTS Diagnostic: Signature status",
                    result.status
                );

                if (result.error) {
                    console.error(
                        "DGMTS Diagnostic: Insertion error",
                        result.error
                    );
                }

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

console.log("DGMTS Diagnostic: Event handler registered");
