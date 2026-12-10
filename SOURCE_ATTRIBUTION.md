# Source attribution and provenance

This package is a modified derivative of the user-provided **version C** in `Q6-4(2).zip`. The source archive supplied to this conversation is not modified; this document describes the source lineage of the working copy.

## Source lineage

1. The version C root in the supplied archive does not contain a direct `GITHUB_URL.txt`. Its `README.md` and all nine original Python scripts are byte-identical to the sibling `v1` package in the same archive. That sibling package's `GITHUB_URL.txt` identifies:
   - <https://github.com/hehekevin/boerproduct/tree/main/week5/slides-%E5%AD%A6%E6%9C%AF%E5%B9%BB%E7%81%AF%E7%89%87/ppt-c7b80f0d_%E8%AE%BA%E6%96%87%E8%BD%ACPPT/v1>
2. The supplied archive also contains a separate version A for another Challenge ID. Its `GITHUB_URL.txt` identifies:
   - <https://github.com/hehekevin/boerproduct/tree/main/week4/slides-%E5%AD%A6%E6%9C%AF%E5%B9%BB%E7%81%AF%E7%89%87/ppt-6ad93034_%E8%AE%BA%E6%96%87%E8%BD%AC%E5%AD%A6%E6%9C%AFPPT>
3. The PDF extraction and preview-rendering alternatives in version A were reviewed as related source material. The implementations in this package were rewritten and hardened for version C's interfaces; they should not be represented as wholly unrelated original work.

## Changes and exclusions

- Core version C files were modified substantially; see `CHANGELOG.md` and `SOURCE_MANIFEST.json` for the original source-file hashes.
- The old `worklog.md` was not carried into the submission bundle because it contains stale claims about prior runs and metrics. It was replaced by a change log describing only modifications and tests performed in this working session.
- The old `trace.jsonl` was not carried into the submission bundle because it contains manually written chat-style entries, not a complete native platform trace with verifiable tool calls and artifact outputs. Its SHA256 is retained in `SOURCE_MANIFEST.json`. The original file remains inside the user's untouched source ZIP. A real platform trace must be captured from the actual evaluation session; it must not be fabricated.
- No `GITHUB_URL.txt` is included in the submission root. That field should be added only when the user has a public repository for this modified work. The source links above remain recorded here for attribution.

## License status

No `LICENSE` file or explicit license grant was present in the supplied version C, sibling v1, or version A directories. A public GitHub URL alone does not establish permission to redistribute or submit derivative code. Confirm the upstream license or obtain permission before public redistribution. This package does not claim ownership of the upstream portions.
