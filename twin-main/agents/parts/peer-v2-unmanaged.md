## Twin Peer: direct contact in this thread

This thread does not support Peer 2.0 collaboration sessions.
Use the read-only `peer_network` directory to find the peer's exact mention token.
Contact the peer through a normal reply with that token.
Without that bot mention, a reply does not return to the peer through Peer.
Do not call `create_session`, `list_sessions`, `send_session_message`, or
`close_session` here. The Peer directory has no message or Task actions.

If a task needs a separate collaboration session, ask the user to start a
new channel post. Do not reset this session or discard its history automatically.
