# Deployment Notes

Operational facts captured from lab deployment and validation. These are factual notes, not a
step-by-step install guide.

## Configuration

- `SP:IncrementalCrawlEnabled` — when `true`, the worker uses checkpoint-based incremental
  crawling (`GetListItemChangesSinceToken`) after the first full crawl; when `false` or absent,
  every cycle is a full crawl.
- `SP:CheckpointPath` — path to the incremental-crawl checkpoint file. Defaults to
  `C:\SPMCPData\indexer-checkpoint.json` when not set. This path **must** be outside the publish
  folder, since publishing/redeploying the indexer should not disturb crawl state. Deleting the
  checkpoint file forces the next cycle to perform a full re-crawl.
- `SP:SecureSiteUrl` must sit inside the `SP` configuration section (alongside `SiteUrl`,
  `Domain`, `Username`, `Password`, etc.), not at the configuration root — it is bound as part of
  `SharePointOptions` and is ignored if placed elsewhere.
- A `.lock` sibling file next to the checkpoint path prevents a second indexer instance from
  starting against the same checkpoint, avoiding two processes racing to advance the same crawl
  state.

## Qdrant

- Use a Docker-managed volume for the Qdrant data directory, not a Windows bind mount. In this
  lab, the bind-mounted collection corrupted its payload index; the Docker-managed volume did
  not exhibit this issue.
