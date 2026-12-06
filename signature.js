
Office.onReady(function () {
    console.log("DGMTS: Office.js initialized");
});

function onNewMessageCompose(event) {
    console.log("DGMTS: Compose event triggered");

    try {
        Office.context.mailbox.item.body.setSignatureAsync(
            "DGMTS SIGNATURE TEST - Automatic activation successful",
            {
                coercionType: Office.CoercionType.Html
            },
            function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    console.log("DGMTS: Signature inserted successfully");
                } else {
                    console.error("DGMTS: Signature error", result.error);
                }

                event.completed();
            }
        );
    } catch (error) {
        console.error("DGMTS: Execution error", error);
        event.completed();
    }
}

Office.actions.associate(
    "onNewMessageCompose",
    onNewMessageCompose
);
