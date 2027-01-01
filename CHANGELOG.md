# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.1.15] - 2027-01-02

### Changed

- Update the pre-commit-vba hook to v0.4.20.  
  pre-commit-vba フックを v0.4.20 に更新.

## [0.1.14] - 2026-12-28

### Changed

- Update the pre-commit-vba hook to v0.4.18.  
  pre-commit-vba フックを v0.4.18 に更新.

## [0.1.13] - 2026-12-27

### Changed

- Update the pre-commit-vba hook to v0.4.17.  
  pre-commit-vba フックを v0.4.17 に更新.
- Update the `prek` auto-update workflow actions to v3.1.2 and v3.1.3.  
  `prek` 自動更新ワークフローのアクションを v3.1.2 と v3.1.3 に更新.

## [0.1.12] - 2026-12-21

### Changed

- Update the pre-commit-vba hook to v0.4.16.  
  pre-commit-vba フックを v0.4.16 に更新.

## [0.1.11] - 2026-12-15

### Changed

- Update the pre-commit-vba hook to v0.4.15.  
  pre-commit-vba フックを v0.4.15 に更新.
- Update the cspell-cli hook to v10.7.0.  
  cspell-cli フックを v10.7.0 に更新.
- Update the `create-pull-request` auto-update workflow actions to v8.1.3 and v8.1.4.  
  `create-pull-request` 自動更新ワークフローのアクションを v8.1.3 と v8.1.4 に更新.

## [0.1.10] - 2026-12-06

### Added

- Install dependabot.  
  dependabotを導入.

### Changed

- Update the pre-commit-vba hook to v0.4.13.  
  pre-commit-vba フックを v0.4.13 に更新.
- Update the cspell-cli hook to v10.5.0.  
  cspell-cli フックを v10.5.0 に更新.
- Update the `prek` auto-update workflow actions to v3.1.1 and v3.1.2.  
  `prek` 自動更新ワークフローのアクションを v3.1.1 と v3.1.2 に更新.

## [0.1.9] - 2026-11-22

### Changed

- Update the pre-commit-vba hook to v0.4.11.  
  pre-commit-vba フックを v0.4.11 に更新.
- Update the cspell-cli hook to v10.4.1.  
  cspell-cli フックを v10.4.1 に更新.
- Update the `prek` auto-update workflow actions to v3.0.1 and v3.1.1.  
  `prek` 自動更新ワークフローのアクションを v3.0.1 と v3.1.1 に更新.
- Update the `create-pull-request` auto-update workflow actions to v8.1.1 and v8.1.3.  
  `create-pull-request` 自動更新ワークフローのアクションを v8.1.1 と v8.1.3 に更新.

## [0.1.8] - 2026-10-25

### Changed

- Update the pre-commit-vba hook to v0.4.9.  
    pre-commit-vba フックを v0.4.9 に更新.
- Update the cspell-cli hook to v10.4.0.  
    cspell-cli フックを v10.4.0 に更新.

## [0.1.7] - 2026-10-20

### Changed

- Update the pre-commit-vba hook to v0.4.8.  
    pre-commit-vba フックを v0.4.8 に更新.

## [0.1.6] - 2026-10-13

### Changed

- Set the default `prek` stages to `pre-commit` and `manual`.  
  `prek` のデフォルトステージを `pre-commit` と `manual` に設定.
- Update the pre-commit-vba hook to v0.4.7.  
    pre-commit-vba フックを v0.4.7 に更新.

## [0.1.5] - 2026-10-09

### Changed

- Migrate hook configuration to `prek.toml` and remove the `uv`-based setup.  
  フック設定を `prek.toml` に移行し、`uv` ベースの設定を削除.
- Update the automated `prek` configuration workflow to install and update `prek` directly.  
  自動 `prek` 設定更新ワークフローを `prek` の直接インストール・更新に変更.

## [0.1.4] - 2026-09-27

### Changed

- Update the pre-commit-vba hook to v0.4.4.  
    pre-commit-vba フックを v0.4.4 に更新.

## [0.1.3] - 2026-09-25

### Added

- Add `zizmor` and `pinact` for GitHub Actions security checks and version pinning.  
  GitHub Actions のセキュリティチェックとバージョン固定のために `zizmor` と `pinact` を追加.

### Changed

- Update the pre-commit-vba hook to v0.4.3.  
    pre-commit-vba フックを v0.4.3 に更新.
- Replace `pre-commit` with `prek` and use its built-in hooks.  
  `pre-commit` を `prek` に置き換え、組み込みフックを使用.
- Update the automated hook update workflow to use `prek` and pinned GitHub Actions versions.  
  自動フック更新ワークフローを `prek` とバージョン固定済みの GitHub Actions に更新.

## [0.1.2] - 2026-09-13

### Changed

- Update the pre-commit-vba hook to v0.4.1.  
    pre-commit-vba フックを v0.4.1 に更新.
- Update development dependency lock versions.  
    開発依存関係のロックバージョンを更新.

## [0.1.1] - 2026-06-22

### Changed

- Refactor BranchVersionResolver by extracting `resolveVersionText` and helper subs for setting values and raising errors.  
    BranchVersionResolver で `resolveVersionText` と、値設定・エラー送出の補助サブルーチンを切り出すようにリファクタリング.
- Align RegisterProduct naming between form modules.  
    フォーム関連モジュール間の RegisterProduct 命名を統一.

### Fixed

- Add explicit type to label parameter in register form validation helper.  
    登録フォームのバリデーションヘルパーで label パラメータの型を明示.
- Add Rubberduck ignore annotation for unused test mock procedure warning.  
    テスト用モックの未使用警告に対して Rubberduck の ignore 注釈を追加.

## [0.1.0] - 2026-06-21

### Added

- Release as first version.  
    最初のバージョンとしてリリース.

[Unreleased]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.15...HEAD
[0.1.15]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.14...v0.1.15
[0.1.14]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.13...v0.1.14
[0.1.13]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.12...v0.1.13
[0.1.12]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.11...v0.1.12
[0.1.11]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.10...v0.1.11
[0.1.10]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.9...v0.1.10
[0.1.9]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.8...v0.1.9
[0.1.8]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.7...v0.1.8
[0.1.7]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.6...v0.1.7
[0.1.6]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.5...v0.1.6
[0.1.5]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.4...v0.1.5
[0.1.4]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.3...v0.1.4
[0.1.3]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.2...v0.1.3
[0.1.2]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/noda-hiroyuki-kit/pre-commit-vba-example/releases/tag/v0.1.0
