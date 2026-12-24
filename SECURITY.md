# Security

Report a problem privately through **Security → Report a vulnerability** on this repository. Please don't open a public issue for it, and never attach real statements.

What the app relies on:

- The page is served on 127.0.0.1 only, and answers only requests that carry a random key kept in the data folder. Requests with an unknown host name or from another site are refused.
- It loads nothing from the internet, and its content policy forbids it to.
- The data folder is **not encrypted**. Anyone who can read your files can read it.
- The CAS password is used in memory to open the PDF. The PDF is written to the data folder for the moment it takes to read it, still locked, and then deleted.
