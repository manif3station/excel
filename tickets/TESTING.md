# TESTING

## DD-379

Docker functional proof:

```bash
docker compose -f ~/projects/skills/docker-compose.testing.yml run --rm perl-test \
  bash -lc 'cd /workspace/skills/excel && cpanm --quiet --notest --installdeps . >/tmp/excel-cpanm.log 2>&1 && prove -lvr t'
```

Result:

- pass
- `Files=5, Tests=20`

Docker coverage proof:

```bash
docker compose -f ~/projects/skills/docker-compose.testing.yml run --rm perl-test \
  bash -lc 'cd /workspace/skills/excel && rm -rf cover_db /workspace/cover_db/* && cpanm --quiet --notest --installdeps . >/tmp/excel-cpanm.log 2>&1 && HARNESS_PERL_SWITCHES=-MDevel::Cover prove -lvr t && cover -report text'
```

Result:

- pass
- `lib/Excel/CLI.pm` statement `100.0%`
- `lib/Excel/CLI.pm` subroutine `100.0%`

Installed-path proof:

```bash
tmp_home=$(mktemp -d) && \
HOME="$tmp_home" dashboard skills install ~/projects/skills/skills/excel && \
HOME="$tmp_home" dashboard excel.init --local --windows-user proof-user && \
cat "$tmp_home/.excel/config.json" && \
rm -rf "$tmp_home"
```

Observed results:

- `dashboard skills install ~/projects/skills/skills/excel`
  - `excel  /home/mv/projects/skills/skills/excel  -  0.02  installed`
- `dashboard excel.init --local --windows-user proof-user`
  - returned JSON with `ok: 1`, `mode: local`, `windows_user: proof-user`
- the written `~/.excel/config.json` contained:
  - `mode: local`
  - `windows_user: proof-user`
  - `task_prefix: DashboardExcelSkill`
  - `log_root: C:\Users\Public`

Release cleanup:

- removed `cover_db` after the coverage run

Platform note:

- live Excel automation still requires a Windows host with Microsoft Excel and
  an interactive desktop session
- this release gate proved packaging, config management, CLI dispatch, SSH
  username discovery behavior, and PowerShell bridge generation from the shared
  Docker test environment
