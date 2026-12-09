# vinext-starter

A clean full-stack starter running on
[vinext](https://github.com/cloudflare/vinext), with optional Cloudflare D1 and
Drizzle support.

## Prerequisites

- Node.js `>=22.13.0`
- Linux with `flock`, `curl`, and GNU `timeout`

## Sites Lifecycle

The Sites lifecycle CLI runs the locked dependency install before returning this checkout. Edit the source under `app/`, then checkpoint when a coherent milestone is ready to inspect or share. The remote Sites builder runs `npm run build` against the pushed commit. Do not repeat install or build as a normal pre-checkpoint step.

This starter does not use `wrangler.jsonc`.

`install:ci` is intentionally a single, non-retrying `npm ci`. It refuses a concurrent install for the same project, consumes a matching image-seeded npm cache with `--prefer-offline` while retaining registry fallback for a missing cache object, otherwise downloads and verifies the complete vinext tarball recorded in `package-lock.json`, limits npm to one socket, and terminates a stalled install. `build` applies a short timeout and then validates the Sites artifact. These helpers target Linux and use GNU `timeout`; they are not native macOS scripts.

Scripts that need writable project-scoped home, npm, XDG, and temporary paths use `scripts/sites-env.sh`. The `dev` and `start` scripts honor the caller's runtime environment and keep Wrangler logs inside the checkout. The generated `.sites-runtime/` directory is disposable and ignored by Git.

## Included Shape

- edit site code under `app/`
- `app/chatgpt-auth.ts` provides optional dispatch-owned ChatGPT sign-in helpers
- `.openai/hosting.json` declares optional Sites D1 and R2 bindings
- `vite.config.ts` simulates declared bindings for local development
- `db/index.ts` reads the D1 binding from the Cloudflare Worker environment
- `db/schema.ts` starts intentionally empty
- `examples/d1/` contains an optional D1 example surface
- `drizzle.config.ts` supports local migration generation when needed

## Workspace Auth Headers

OpenAI workspace sites can read the current user's email from
`oai-authenticated-user-email`.

SIWC-authenticated workspace sites may also receive
`oai-authenticated-user-full-name` when the user's SIWC profile has a non-empty
`name` claim. The full-name value is percent-encoded UTF-8 and is accompanied by
`oai-authenticated-user-full-name-encoding: percent-encoded-utf-8`.

Treat the full name as optional and fall back to email when it is absent:

```tsx
import { headers } from "next/headers";

export default async function Home() {
  const requestHeaders = await headers();
  const email = requestHeaders.get("oai-authenticated-user-email");
  const encodedFullName = requestHeaders.get("oai-authenticated-user-full-name");
  const fullName =
    encodedFullName &&
    requestHeaders.get("oai-authenticated-user-full-name-encoding") ===
      "percent-encoded-utf-8"
      ? decodeURIComponent(encodedFullName)
      : null;

  const displayName = fullName ?? email;
  // ...
}
```

## Optional Dispatch-Owned ChatGPT Sign-In

Import the ready-to-use helpers from `app/chatgpt-auth.ts` when the site needs
optional or required ChatGPT sign-in:

- Use `getChatGPTUser()` for optional signed-in UI.
- Use `requireChatGPTUser(returnTo)` for server-rendered pages that should send
  anonymous visitors through Sign in with ChatGPT.
- Use `chatGPTSignInPath(returnTo)` and `chatGPTSignOutPath(returnTo)` for
  browser links or actions.
- Pass a same-origin relative `returnTo` path for the destination after sign-in
  or sign-out. The helper validates and safely encodes it.
- Mark protected pages with `export const dynamic = "force-dynamic"` because
  they depend on per-request identity headers.

Dispatch owns `/signin-with-chatgpt`, `/signout-with-chatgpt`, `/callback`, the
OAuth cookies, and identity header injection. Do not implement app routes for
those reserved paths. Routes that do not import and call the helper remain
anonymous-compatible.

SIWC establishes identity only; it does not prove workspace membership. Use the
Sites hosting platform's access policy controls for workspace-wide restrictions,
or enforce explicit server-side membership or allowlist checks.

Use SIWC for account pages, user-specific dashboards, saved records, and write
actions tied to the current ChatGPT user. Leave public content anonymous.

## Diagnostic Commands

- `npm run install:ci`: perform the one bounded lockfile install
- `npm run dev`: start the Vite/Vinext development server
- `npm run build`: build and validate the deployable Sites artifact
- `npm run start`: start the built Vinext application
- `npm test`: build, validate, and verify the rendered development-preview metadata
- `npm run validate:artifact`: recheck an existing artifact's manifest and ESM `default.fetch` export
- `npm run db:generate`: generate Drizzle migrations after schema changes

Use build and validation commands for targeted diagnosis after a remote failure, not as part of the normal checkpoint path.

The timeout defaults can be overridden for a controlled canary with `SITES_INSTALL_TIMEOUT`, `SITES_INSTALL_KILL_AFTER`, `SITES_BUILD_TIMEOUT`, and `SITES_BUILD_KILL_AFTER`. A timeout fails the command; the helpers never retry an unchanged install or build.

## Learn More

- [vinext Documentation](https://github.com/cloudflare/vinext)
- [Drizzle D1 Guide](https://orm.drizzle.team/docs/get-started/d1-new)

## GitHub Pages + Supabase version (main)

Live at https://dujdaobunyarit.github.io/bonchon-qsc/ (branch `gh-pages`).

`site/` builds the dashboard as a static site for GitHub Pages; sign-in, saved
data and the Excel/PowerPoint templates come from Supabase (project
`bonchon-manager-game`, everything prefixed `qsc_`).

- `site/qsc-platform.supabase.ts` replaces `app/qsc-platform.ts` in this build
  (same exports; `app/page.tsx` is shared by every version).
- `supabase/schema.sql`: tables, functions, storage layout, and how to add or
  reset users. `supabase/functions/qsc-files`: edge function that signs file
  URLs for signed-in users (deployed with verify_jwt off; it checks the token).
- The templates are company data: they are not in git. They live in the
  private bucket `qsc-files/templates/`; an admin user can replace them with
  `saveTemplate()` from `site/qsc-platform.supabase.ts`. Keep a local copy in
  `public/` for the tests and the other builds.
- Build: `bash scripts/build-site.sh` → `dist-site/`.
  Publish: `bash scripts/deploy-pages.sh` (builds, then force-pushes
  `dist-site/` to the `gh-pages` branch).

## Claude artifact version

The same dashboard also runs as a Claude artifact (data kept in Claude, separate from Supabase):
https://claude.ai/artifact/5MTjHAVJjFYPfiBTsdwUtw (slug `233fe6ff-81c7-4ecb-80ee-b6b3d0e5c300`).

- `app/qsc-platform.ts` holds everything that depends on where the site is hosted
  (saved datasets, downloads, login, template files). The artifact build swaps it
  for `artifact/qsc-platform.claude.ts`, which uses Claude's `db`, `assets` and
  `downloads` capabilities. `app/page.tsx` is shared by both versions.
- Build: `bash scripts/build-artifact.sh` → `dist-artifact/` (page, JS/CSS bundle,
  favicon, and the three templates as `.b64.txt`, since artifacts do not serve
  .xlsx/.pptx).
- Publish: republish every file in `dist-artifact/` to the slug above
  (the JS/CSS file names change with each build; remove the old ones).
- Declared capabilities: `db` (everyone reads, Editors write), `user`, `assets`
  (Editors upload), `downloads`.
- Saved data: `datasets/<type>` in db points at the merged workbook, stored as a
  base64 text asset; each upload's original is listed under `uploads/`.
