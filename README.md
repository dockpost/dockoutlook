# Dockoutlook

The Outlook.com provider of [Dockpost](https://github.com/dockpost/dockpost), the open-source,
add-on based mail client: mail, calendars with reminders and guests, Microsoft To Do tasks
and contacts of personal Microsoft accounts, through Microsoft Graph.

New mail shows within seconds: Graph announces it only to servers, so the add-on listens at Outlook's IMAP
server and then reads over Graph
([ADR 29](https://github.com/dockpost/dockpost/blob/main/docs/decisions/0029-outlook-accounts-hear-of-mail-over-imap-and-read-it-over-graph.md)).
Accounts added before version 0.12.0 have this after signing in again; until then Dockpost looks every minute.

Accounts added before version 0.11.0 show their contacts after signing in again. Outlook keeps three
postal addresses, one mobile number, and mail addresses without a kind such as "work".

It is add-on `dockpost.graph`, a WebAssembly component (`wasm32-wasip2`) that implements
Dockpost's provider interface, `dockpost:provider`. Dockpost signs in with its own app
registration for personal Microsoft accounts, named in `addon.toml`; see
[`docs/outlook.md`](https://github.com/dockpost/dockpost/blob/main/docs/outlook.md) there.
It moved here from the Dockpost repository with its history.

## Install

Dockpost offers it in its first-run setup, and under Add-ons → Available add-ons.

## Development

```sh
cargo fmt --check && cargo clippy --locked --all-targets -- -D warnings && cargo test --locked
cargo deny --locked check
scripts/dist.sh   # builds the component into dist/, next to addon.toml
```

`wit/provider.wit` is a copy of the contract in Dockpost's
[`wit/`](https://github.com/dockpost/dockpost/tree/main/wit); take a new version of it from
there when Dockpost changes it.

A released Dockpost installs a `dockpost.*` add-on only when it is signed with the project
key, so a package built here does not install there. Dockpost's development builds and
tests take it instead, from a checkout of Dockpost next to this one:

```sh
DOCKPOST_LOCAL_ADDONS=../dockoutlook/dist npm run tauri dev   # in ../dockpost
```

CI runs Dockpost's core tests, which cover Graph against a fake server, with the component
built here the same way, from Dockpost's `main` (job `Dockpost core tests`).

## Releasing

1. Set `version` in `addon.toml` and commit it.
2. Tag the commit `v` plus that version and push the tag.
3. `.github/workflows/release.yml` tests and builds the component, signs the package with
   Dockpost's project key (the Actions secret `ADDON_SIGNING_KEY`) and publishes it as a
   release. Its summary shows the version's entry: add it under `dockpost.graph` in
   Dockpost's `registry/v2/index.json` in a pull request.

## Licence

[MPL-2.0](LICENSE).
