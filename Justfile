default:
    @just --list

verify:
    @bun run format:check
    @bun run lint
    @bun test
    @bun run build

pack: verify
    @npm pack --dry-run
