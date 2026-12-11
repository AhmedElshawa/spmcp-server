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
- No `docker-compose` file or other Qdrant container configuration is included in this
  repository's `docker/` folder today; provision Qdrant separately.

## Processes

- `SPMCP.Server` is deployed under IIS in the lab.
- `SPMCP.Indexer` runs as its own separate process/service. It is not a request-driven service —
  `IndexerWorker.ExecuteAsync` loops on its own, re-running a crawl cycle every hour
  (`Task.Delay(TimeSpan.FromHours(1), ...)`); there is no external scheduler or cron job driving
  it in the lab.
- The two processes do not call each other; they communicate only through the shared SharePoint
  site and Qdrant collection. See [ARCHITECTURE.md](ARCHITECTURE.md) for the full picture.

## Model files

- `model.onnx`, `vocab.txt`, and the onnxruntime native binaries are excluded from source control
  (see `.gitignore`) and must be deployed alongside both `SPMCP.Server` and `SPMCP.Indexer`
  separately. Both processes must use the **same** model file — see [MODEL.md](MODEL.md) for how
  this was verified in the lab (matching SHA-256 hash) and the exact tokenizer settings the code
  expects.
- After any change to the embedding/tokenization code (or if you change the model file), a full
  re-index is required so that every vector in Qdrant was produced by the same code path — mixing
  pre- and post-change vectors in one collection will degrade retrieval quality silently. See
  [MODEL.md](MODEL.md) for a concrete example of this (the `[CLS]`/`[SEP]` tokenizer fix).

## See also

- [ARCHITECTURE.md](ARCHITECTURE.md) — component responsibilities.
- [INCREMENTAL_CRAWLING.md](INCREMENTAL_CRAWLING.md) — how `SP:IncrementalCrawlEnabled` and
  `SP:CheckpointPath` interact.
- [TROUBLESHOOTING.md](TROUBLESHOOTING.md) — common operational issues and their root causes.
