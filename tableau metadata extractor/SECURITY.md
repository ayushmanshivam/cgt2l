# Security and credential handling

The application supports Tableau Personal Access Token authentication. A PAT is a credential and must be treated like a password.

- Never paste a PAT into source code or commit it to Git.
- Never include PAT secrets in screenshots or support tickets.
- Use the UI or an environment-specific secret store for credentials.
- Rotate credentials immediately if they have been committed or shared.
- Restrict Tableau PAT permissions to the minimum required scope.
- Keep downloaded `.twb`, `.twbx`, `.tds`, `.tdsx`, and generated Excel files on approved storage.
- Do not attach extracted Tableau metadata to unapproved email or external collaboration tools.
- Remove `.venv`, build output, logs, and `Extracted` directories before source-sharing unless explicitly required.
- The release configuration files intentionally contain placeholders rather than credentials.
