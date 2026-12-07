# Embedding Model

The embedding model used by both `SPMCP.Server` and `SPMCP.Indexer` is
**bert-base-multilingual-cased (mBERT) exported to ONNX**.

- `vocab.txt` has 119,547 tokens, with `[PAD]` at line 1 and `[unused1]`–`[unused4]`
  at lines 2–5, and 4,841 Arabic-script tokens.
- `model.onnx` SHA256: `1724C10BA3B33B58AFB6CE73BBF3E0528921BD4D4E1BF5A569B6D73F234E72BF`
- The same `model.onnx` file is deployed with the server under IIS (identical hash).
- Vector dimension: **768** (Cosine distance). The Qdrant collection `sharepoint_docs`
  is 768-dim, Cosine, with 181 points at time of writing — this is the authoritative
  pairing for `SPMCP.Server` and `SPMCP.Indexer`.

Indexing is run manually by starting `SPMCP.Indexer`; it performs a full crawl each
run. There is no scheduled job in the lab, even though the worker code contains an
hourly loop.

Alternative tried and abandoned: all-MiniLM-L6-v2 ONNX (384-dim, 30,522 vocab,
English-only); faster and smaller but incompatible with the multilingual corpus
target. Not included in this repository.

Validated 2026-12-06 on the re-indexed 87-point collection (cased mBERT tokenizer, [CLS]/[SEP]): English→English, Arabic→English, Arabic→Arabic and typo-tolerant Arabic queries. Per-user secure links validated with two Entra-Connect-synced users: owner-bound, single-use, cross-user 403, and SharePoint permission deny on a trimmed file (also observed for an unprivileged tenant admin). Note: Copilot Studio's orchestrator may translate tool arguments; the sp_retrieve 'question' parameter description must instruct verbatim pass-through and topPassages should be 10.

embed_version 2 (title-prefixed chunk text) introduced 2026-12-06; a full re-index is required.

## Model/vocab files excluded from this repository

`model.onnx`, `vocab.txt`, and onnxruntime native binaries are excluded from the
repository tree (see `.gitignore`) and must be fetched separately by a setup script.
Their original locations at the time of this import were:

- `SPMCP.Server`: `9_shadowDocument - semantic - hybrid-AR\9_shadowDocument - semantic - hybrid-AR\SPMCP\model.onnx`
  and `...\SPMCP\vocab.txt` (lab source folder; same binary also deployed under IIS
  on the lab server)
- `SPMCP.Indexer`: `C:\1\2\2\SPMCP.Indexer\model.onnx` and `C:\1\2\2\SPMCP.Indexer\vocab.txt`

## Tokenizer correctness fix (2026-12-06) — full re-index required

Both `src/SPMCP.Indexer/BertEngine.cs` and the `BertEngine` class in
`src/SPMCP.Server/Program.cs` previously called `BertTokenizer.Create(vocabPath)`
with default options, and never added the `[CLS]` / `[SEP]` special tokens to
the encoded sequence before running it through the ONNX model. This has been
fixed in both places identically:

- The tokenizer is now created with `new BertOptions { LowerCaseBeforeTokenization = false }`
  so casing is preserved, matching mBERT-cased (lowercasing would make
  distinctly-cased tokens, e.g. `"Omega"` vs. `"omega"`, tokenize identically,
  which is wrong for a cased model).
- `GenerateEmbedding` now explicitly builds `[CLS] <content ids, truncated to
  510> [SEP]` (ids taken dynamically via `tokenizer.ClassificationTokenId` /
  `tokenizer.SeparatorTokenId` — confirmed `101`/`102` against this vocab —
  not hardcoded), instead of mean-pooling the content tokens alone.

**A full re-index is required after this change.** Every vector already
upserted into Qdrant was produced without `[CLS]`/`[SEP]` in the pooled
sequence, so it occupies a different point in embedding space than a vector
produced by the corrected code for the same text. Re-run `SPMCP.Indexer`
against the target Qdrant collection to replace the old vectors; do not serve
production search results from a collection that mixes pre-fix and post-fix
vectors.
