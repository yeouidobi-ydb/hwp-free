// Run through osascript. All labels are supplied by mac_convert, never by a document.
ObjC.import("AppKit");

function run(argv) {
    const config = JSON.parse(argv[0]);
    const app = $.NSApplication.sharedApplication;
    app.setActivationPolicy($.NSApplicationActivationPolicyAccessory);
    const alert = $.NSAlert.alloc.init;
    alert.messageText = config.title;
    alert.informativeText = config.note;
    const height = 30 * config.labels.length;
    const panel = $.NSView.alloc.initWithFrame($.NSMakeRect(0, 0, 430, height));
    const checks = config.labels.map(function(label, i) {
        const button = $.NSButton.alloc.initWithFrame($.NSMakeRect(0, height - (i + 1) * 30, 430, 26));
        button.setButtonType($.NSSwitchButton);
        button.title = label;
        button.state = 0;
        panel.addSubview(button);
        return button;
    });
    alert.accessoryView = panel;
    alert.addButtonWithTitle("변환");
    alert.addButtonWithTitle("취소");
    app.activateIgnoringOtherApps(true);
    if (Number(alert.runModal) !== Number($.NSAlertFirstButtonReturn)) return "null";
    return JSON.stringify(checks.map(function(button) { return Number(button.state) === 1; }));
}
