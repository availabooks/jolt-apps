# Handoff: Loading CSV files from a public GitHub repo into a web page

## Goal

Build a static web page that loads CSV data stored in a **public GitHub repo**. The repo is **not** served by GitHub Pages. The page should:

1. Discover every `.csv` file in the repo on its own (no hard-coded list).
2. Fetch those files through the **jsDelivr CDN**.
3. Always use the newest data (no stale cache after a push).

Still unknown: the actual `OWNER` / `REPO` / branch, and what the page does with the data (table, charts, etc.). Ask the user about these first.

## What was established

### Fetching raw files works cross-origin
- `https://raw.githubusercontent.com/OWNER/REPO/REF/path.csv` returns `Access-Control-Allow-Origin: *`, so `fetch()` works from any domain with no auth.
- Don't use `github.com/.../blob/...` URLs. They return HTML and don't allow cross-origin requests.
- Raw files are cached for about 5 minutes and aren't meant for heavy traffic, so jsDelivr is the preferred source.

### jsDelivr
- CDN URL: `https://cdn.jsdelivr.net/gh/OWNER/REPO@REF/path/to/file.csv`
- `REF` can be a branch, a tag, or a **commit SHA**. jsDelivr serves any commit SHA, even one it hasn't seen before.
- jsDelivr caches a branch name like `@main` for up to about 12 hours. This applies to file contents, file listings, and branch-to-commit resolution.

### Listing files (two options)
**jsDelivr data API** (no GitHub rate limit, CORS enabled):
```
GET https://data.jsdelivr.com/v1/packages/gh/OWNER/REPO@REF?structure=flat
→ { files: [{ name: "/data/x.csv", hash, size }, ...] }
```
**GitHub tree API** (always current, but 60 requests/hour per IP without auth):
```
GET https://api.github.com/repos/OWNER/REPO/git/trees/REF?recursive=1
→ { tree: [{ path, type: "blob" | "tree", ... }], truncated }
```

### Resolving a branch to its latest commit
- jsDelivr: `GET https://data.jsdelivr.com/v1/packages/gh/OWNER/REPO/resolved?specifier=main` → `{ version: "<sha>" }`. You only pass the branch name, but the answer is subject to jsDelivr's cache of up to about 12 hours, so it may be stale.
- GitHub (always current, counts toward the 60/hour limit): `GET https://api.github.com/repos/OWNER/REPO/commits/main` → `{ sha, ... }`
- Optional: purge jsDelivr's cache on push (for example from a GitHub Action) with `https://purge.jsdelivr.net/gh/OWNER/REPO@main/path/to/file.csv`.

## Recommended approach

On page load:
1. Get the newest commit SHA from the **GitHub commits API** (1 rate-limited call per visit).
2. List files with the **jsDelivr data API** at `@<sha>` and keep the `.csv` names.
3. Fetch each CSV from `cdn.jsdelivr.net/gh/OWNER/REPO@<sha>/...` and parse it (for example with Papa Parse or `d3.csvParse`).

Fallbacks: if the GitHub call fails (rate limit or network), use jsDelivr's `resolved` endpoint, or use `@main` directly and accept possibly stale data.

Sketch:
```js
const OWNER = "owner", REPO = "repo", BRANCH = "main";

async function latestSha() {
  try {
    const r = await fetch(`https://api.github.com/repos/${OWNER}/${REPO}/commits/${BRANCH}`);
    if (r.ok) return (await r.json()).sha;
  } catch {}
  const r = await fetch(`https://data.jsdelivr.com/v1/packages/gh/${OWNER}/${REPO}/resolved?specifier=${BRANCH}`);
  return (await r.json()).version;
}

const sha = await latestSha();
const { files } = await fetch(
  `https://data.jsdelivr.com/v1/packages/gh/${OWNER}/${REPO}@${sha}?structure=flat`
).then(r => r.json());

const csvUrls = files
  .filter(f => f.name.toLowerCase().endsWith(".csv"))
  .map(f => `https://cdn.jsdelivr.net/gh/${OWNER}/${REPO}@${sha}${f.name}`);

const data = await Promise.all(csvUrls.map(u => fetch(u).then(r => r.text())));
```

## Not verified yet (check these first)

The jsDelivr endpoint paths and response shapes above were written from memory and **haven't been tested**. Before building on them:
- [ ] `data.jsdelivr.com/v1/packages/gh/OWNER/REPO@REF?structure=flat`: confirm the URL works and returns a `files` array with leading-slash `name`s.
- [ ] `data.jsdelivr.com/v1/packages/gh/OWNER/REPO/resolved?specifier=main`: confirm it returns `{ version: <commit sha> }` for a `gh` package.
- [ ] Confirm jsDelivr serves a commit SHA it hasn't cached yet.
- [ ] Check jsDelivr's size limits for packages and files if the repo or any CSV is large.
- [ ] For a big repo, check whether the GitHub tree API returns `truncated: true`.

The GitHub API endpoints (`commits/{ref}`, `git/trees/{ref}?recursive=1`) and CORS on `raw.githubusercontent.com` are standard, documented behavior.

## Constraints
- Public repos only. Reading a private repo would need a token, and a token in public JavaScript is exposed to everyone.
- The GitHub API allows 60 requests per hour per visitor's IP without auth, so keep it to about one call per page load.
