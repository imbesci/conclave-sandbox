"""The long-lived Python of one session. Standard library only: this file is sent into the sandbox and runs there.

Two processes, so that the code people and agents write never holds the key to the control channel:

* The supervisor owns the key, the control socket and the output pipes. It never runs session code, and other processes
  can't read its memory. It answers only requests signed with the key, refuses replays, and signs its replies, so nothing
  inside the sandbox can feed it code or speak for it.
* The runner executes the cells, one at a time, in one namespace that lasts from cell to cell.

What a cell prints is still only what that cell chose to print. The server records the code it sent, the outcome the
supervisor saw and the labels it keeps itself; none of those come from the runner.

A third, tiny piece (``CLIENT``) runs once per request and only carries bytes between the server and the socket.
"""
