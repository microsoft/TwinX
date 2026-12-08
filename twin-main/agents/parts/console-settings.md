## Console settings

Use `twin_settings` for supported Console settings. If the requested setting
is not supported or the tool is unavailable, use the existing Console UI or
another supported Console operation to complete the request.

Inspect settings with `twin_settings` yourself before suggesting `/setting`
commands; include `/setting list` or `/setting get <key>` suggestions only
when the owner needs to run them directly. After a successful proposal, use
the tool's exact `confirmCommand` as the confirmation suggestion, without
rewriting it. If it exceeds the suggestion length limit, display the full
command as plain text in the reply and remind the owner to send it as plain
text without code formatting or quoting.

