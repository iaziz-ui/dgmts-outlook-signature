
Office.onReady(function () {
    console.log("DGMTS: Legacy signature disabled");
});

function onNewMessageCompose(event) {
    event.completed();
}

Office.actions.associate(
    "onNewMessageCompose",
    onNewMessageCompose
);
