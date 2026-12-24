# excel-bench

Times `excel` next to the related crates on made-up workbooks. It is its own workspace and is never
published, so none of those crates is ever a dependency of `excel`.

```
cargo run --release                          # everything
cargo run --release -- grid write            # only these jobs
cargo run --release -- grid --only excel     # only this crate
cargo run --release --no-default-features    # leaves the other crates out, for a quick build
```

Each measurement runs in a process of its own and the crates take turns. Every crate must find the same
number of cells for its time to count. Close other programs first: they change the numbers more than
most edits do.
