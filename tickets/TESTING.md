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

## DD-381

Docker functional proof:

```bash
docker compose -f ~/projects/skills/docker-compose.testing.yml run --rm perl-test \
  bash -lc 'cd /workspace/skills/excel && cpanm --quiet --notest --installdeps . >/tmp/excel-cpanm.log 2>&1 && prove -lvr t'
```

Result:

- pass
- `Files=5, Tests=22`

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
HOME="$tmp_home" dashboard excel.init --local --windows-user proof-user > "$tmp_home/summary.txt" && \
HOME="$tmp_home" dashboard excel.init --local --windows-user proof-user -o json > "$tmp_home/json.txt" && \
cat "$tmp_home/summary.txt" && \
cat "$tmp_home/json.txt" && \
rm -rf "$tmp_home"
```

Observed results:

- `dashboard skills install ~/projects/skills/skills/excel`
  - `excel  /home/mv/projects/skills/skills/excel  -  0.04  installed`
- default `dashboard excel.init --local --windows-user proof-user`
  - printed an `Excel Init` summary table with `Config Path`, `Mode`,
    `Windows User`, `SSH Server`, `Task Prefix`, and `Log Root`
- `dashboard excel.init --local --windows-user proof-user -o json`
  - returned the full JSON payload including the nested `config` hash and
    `config_path`

Platform note:

- the new workbook, range, find, and CSV commands require a Windows host with
  Microsoft Excel and an interactive desktop session for live end-to-end proof
- this release gate covered their CLI parsing, payload generation, summary
  rendering, and bridge scripting behavior through Docker tests

Platform note:

- live Excel automation still requires a Windows host with Microsoft Excel and
  an interactive desktop session
- this release gate proved packaging, config management, CLI dispatch, SSH
  username discovery behavior, and PowerShell bridge generation from the shared
  Docker test environment

## DD-380

Docker functional proof:

```bash
docker compose -f ~/projects/skills/docker-compose.testing.yml run --rm perl-test \
  bash -lc 'cd /workspace/skills/excel && cpanm --quiet --notest --installdeps . >/tmp/excel-cpanm.log 2>&1 && prove -lvr t'
```

Result:

- pass
- `Files=5, Tests=22`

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
HOME="$tmp_home" dashboard excel.init --local --windows-user proof-user > "$tmp_home/summary.txt" && \
HOME="$tmp_home" dashboard excel.init --local --windows-user proof-user -o json > "$tmp_home/json.txt" && \
cat "$tmp_home/summary.txt" && \
cat "$tmp_home/json.txt" && \
rm -rf "$tmp_home"
```

Observed results:

- `dashboard skills install ~/projects/skills/skills/excel`
  - `excel  /home/mv/projects/skills/skills/excel  -  0.03  installed`
- default `dashboard excel.init --local --windows-user proof-user`
  - printed an `Excel Init` summary table with `Config Path`, `Mode`,
    `Windows User`, `SSH Server`, `Task Prefix`, and `Log Root`
- `dashboard excel.init --local --windows-user proof-user -o json`
  - returned the full JSON payload including the nested `config` hash and
    `config_path`

Release cleanup:

- removed `cover_db` after the coverage run
