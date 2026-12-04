# Releasing

Four files carry the version; `tests/test_mcpb_bundle.py` fails until they agree:
`pyproject.toml`, `packaging/mcpb/manifest.json`, `packaging/mcpb/pyproject.toml`
(also its `msoffice-mcp==` pin) and `server.json`.

1. Bump the version in all four, then `uv lock`.
2. Build the bundle and hash it:

   ```sh
   npx -y @anthropic-ai/mcpb pack packaging/mcpb dist/msoffice-mcp.mcpb
   sha256sum dist/msoffice-mcp.mcpb   # or: certutil -hashfile dist\msoffice-mcp.mcpb SHA256
   ```

   Put the hash in `server.json` (`fileSha256` of the mcpb package), commit, push.
3. Publish to PyPI: `uv build`, then `uv publish dist/msoffice_mcp-<version>*`.
4. Create the GitHub release `v<version>` and attach `dist/msoffice-mcp.mcpb`
   under exactly that name (the URL in `server.json` points at it).
5. Publish to the MCP Registry: `mcp-publisher login github` (once), then
   `mcp-publisher publish`. The registry checks the `mcp-name:` line at the end
   of the README, which reaches PyPI with the release.

Steps 3–5 must follow 2: the registry entry names the exact PyPI version and
the bundle's hash, and the bundle installs that PyPI version.
