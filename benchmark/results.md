# The Sleeping Mind live formatting benchmark

Two new ephemeral Codex CLI sessions worked independently on identical Markdown files, with the same default model configuration, shared workstation, web search off, memory reads off and no subagents. Each used a different assigned workflow. The runs overlapped. Neither agent received the previous replay adapter. Both originals remained unchanged.

| CLI metric | Research Paper Formatter 0.1 | Personal skill |
| --- | ---: | ---: |
| Input including cached context | 127,501 | 177,036 |
| Cached portion | 118,014 | 154,529 |
| Uncached input | 9,487 | 22,507 |
| Output including reasoning | 1,156 | 2,359 |
| Input plus output | 128,657 | 179,395 |
| Uncached input plus output | 10,643 | 24,866 |
| Launch to exit in seconds | 64.77 | 109.65 |
| PDF pages | 14 | 15 |

Research Paper Formatter used 28.3% fewer total tokens and 40.9% less elapsed time. Excluding cached inputs gives a 57.2% reduction in token counts. Neither measure is a price comparison. CLI usage includes repeated context. The counters do not capture separate services such as approval review. The clock includes startup, command failures, approvals, formatting, verification and shutdown. Both agents encountered an initial Windows sandbox process error and recovered. One trial per method cannot establish typical savings.

Both editable and PDF outputs preserved the 58 prose paragraphs, 24 references and 28 numbered subsections after whitespace normalization. Each PDF had 24 DOI links, 11 correct top-level contents entries and bottom-right page numbers on every page. Both used A4, one-inch margins and 12 pt Times New Roman with 1.5 line spacing. Research Paper Formatter used one fewer page. The skill gave the text more space and left a short concluding page before the references. No scientific evaluation was performed.
