// Read mail from an already-running Outlook without changing its interface.
// The only mutating command requests sync on real account Inbox folders.
function optional(fn, fallback) {
    try {
        var value = fn();
        return value === undefined || value === null ? fallback : value;
    } catch (_) { return fallback; }
}

function isoDate(value) {
    return value instanceof Date && !isNaN(value.getTime()) ? value.toISOString() : null;
}

function accountsOf(app) {
    var result = [];
    ["exchangeAccounts", "imapAccounts", "popAccounts"].forEach(function (kind) {
        optional(function () { return app[kind](); }, []).forEach(function (account) {
            result.push({ref: account, id: optional(function () { return String(account.id()); }, null)});
        });
    });
    return result;
}

function metadata(message, id) {
    var folder = optional(function () { return message.folder(); }, null);
    var account = optional(function () { return message.account(); }, null);
    var date = isoDate(optional(function () { return message.timeReceived(); }, null));
    if (!date) date = isoDate(optional(function () { return message.timeSent(); }, null));
    return {
        id: String(id), date: date,
        folder_id: folder ? optional(function () { return String(folder.id()); }, null) : null,
        folder_name: folder ? optional(function () { return folder.name(); }, null) : null,
        account_id: account ? optional(function () { return String(account.id()); }, null) : null
    };
}

function selected(record, filter) {
    if (!filter) return true;
    if (filter.toLowerCase().indexOf("id:") === 0) return record.folder_id === filter.slice(3);
    return String(record.folder_name || "").toLowerCase() === filter.toLowerCase();
}

function run(argv) {
    try {
        var request = JSON.parse(argv[0]);
        var app = Application("Microsoft Outlook");
        if (!app.running()) return JSON.stringify({error: "not_running"});
        if (request.command === "inventory") {
            var refs = app.messages();
            var ids = refs.map(function (message) { return String(message.id()); });
            var profile = optional(function () { return app.currentIdentityFolder().toString(); }, null);
            return JSON.stringify({
                ids: ids, profile: profile, folder_count: app.mailFolders().length,
                accounts: accountsOf(app).map(function (account) { return {id: account.id}; })
            });
        }
        if (request.command === "sync_inboxes") {
            var requested = 0;
            var failed = 0;
            accountsOf(app).forEach(function (account) {
                try {
                    // Never sync an account or Outbox: that can transmit mail.
                    var inbox = account.ref.inbox();
                    inbox.id();
                    app.sync(inbox);
                    requested += 1;
                } catch (_) { failed += 1; }
            });
            return JSON.stringify({requested: requested, failed: failed});
        }
        if (request.command !== "inspect" && request.command !== "fetch") {
            return JSON.stringify({error: "unknown_command"});
        }
        var records = request.ids.map(function (id) {
            try {
                var message = app.messages.byId(Number(id));
                if (String(message.id()) !== String(id)) throw new Error("missing");
                var result = metadata(message, id);
                if (!selected(result, request.folder)) return {id: String(id), filtered: true};
                if (request.command === "fetch") {
                    result.partial = optional(function () { return message.isPartiallyDownloaded(); }, null);
                    result.rights_protected = optional(function () { return message.isRightsProtected(); }, null);
                    result.attachment_count = optional(function () { return message.attachments().length; }, null);
                    result.raw = message.source();
                }
                return result;
            } catch (_) { return {id: String(id), error: "message_unavailable"}; }
        });
        return JSON.stringify({messages: records});
    } catch (_) { return JSON.stringify({error: "outlook_unavailable"}); }
}
