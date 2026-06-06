use strict;
use warnings;

use File::Path qw(make_path);
use File::Temp qw(tempdir);
use Test::More;

use lib 'lib';

use Excel::CLI ();

sub write_executable {
    my ( $path, $content ) = @_;
    open my $fh, '>', $path or die "Unable to write $path: $!";
    print {$fh} $content;
    close $fh;
    chmod 0755, $path or die "Unable to chmod $path: $!";
}

subtest 'status returns parsed host state and reports json decode failures' => sub {
    my $config = {
        mode         => 'ssh',
        ssh_server   => 'windows-host',
        windows_user => 'operator',
    };

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub {
            return {
                ok     => 1,
                stderr => q{},
                stdout => '{"ok":true,"explorer":{"ProcessName":"explorer"},"excel":[]}',
            };
        };
        my $status = Excel::CLI::_status($config);
        is( $status->{ok}, 1, 'status ok' );
        is( $status->{host}, 'windows-host', 'target host reported' );
        is( $status->{mode}, 'ssh', 'mode reported' );
        is( $status->{user}, 'operator', 'user reported' );
        is( $status->{explorer}->{ProcessName}, 'explorer', 'explorer payload retained' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub {
            return {
                ok     => 1,
                stderr => 'stderr text',
                stdout => 'not json',
            };
        };
        my $status = Excel::CLI::_status($config);
        is( $status->{ok}, 0, 'decode failure returns not ok' );
        like( $status->{error}, qr/Unable to decode Excel status payload/,
            'decode failure message' );
        is( $status->{stdout}, 'not json', 'raw stdout retained' );
    }

    {
        my $run_failure = { error => 'bridge failed', ok => 0 };
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub { return $run_failure };
        my $status = Excel::CLI::_status($config);
        is( $status, $run_failure, 'status returns run failure as-is' );
    }
};

subtest 'command wrappers validate argv and build interactive payloads' => sub {
    my $config = { mode => 'ssh', ssh_server => 'windows-host', windows_user => 'operator' };

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $got_config, $config, 'config passed to set-cell' );
            is( $payload->{action}, 'set-cell', 'set-cell action name' );
            is( $payload->{workbook}, 'Book1', 'workbook forwarded' );
            is( $payload->{sheet}, 'Sheet2', 'sheet forwarded' );
            is_deeply(
                $payload->{cells},
                [
                    { address => 'A1', value => 'Hello' },
                    { address => 'A2', value => 'World' },
                ],
                'cell assignments forwarded'
            );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_set_cell( $config, [ '--workbook', 'Book1', '--sheet', 'Sheet2', 'A1=Hello', 'A2', 'World' ] );
        is( $result->{ok}, 1, 'set-cell returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_set_cell( $config, [] ); 1 };
        ok( !$ok, 'set-cell usage dies without assignments' );
        like( $@, qr/Usage: dashboard excel\.set-cell/, 'set-cell usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $got_config, $config, 'config passed to get-cell' );
            is( $payload->{action}, 'get-cell', 'get-cell action name' );
            is( $payload->{workbook}, 'Book1', 'get-cell workbook forwarded' );
            is( $payload->{sheet}, 'Sheet1', 'sheet forwarded' );
            is_deeply( $payload->{addresses}, [ 'A1', 'B2' ], 'addresses forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_get_cell( $config, [ '--workbook', 'Book1', '--sheet', 'Sheet1', 'A1', 'B2' ] );
        is( $result->{ok}, 1, 'get-cell returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_get_cell( $config, [] ); 1 };
        ok( !$ok, 'get-cell usage dies without addresses' );
        like( $@, qr/Usage: dashboard excel\.get-cell/, 'get-cell usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $got_config, $config, 'config passed to save-as' );
            is_deeply( $payload, { action => 'save-as', path => 'C:\\Temp\\book.xlsx', workbook => 'Book1' },
                'save-as payload forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_save_as( $config, [ '--workbook', 'Book1', 'C:\\Temp\\book.xlsx' ] );
        is( $result->{ok}, 1, 'save-as returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_save_as( $config, [] ); 1 };
        ok( !$ok, 'save-as usage dies without one path' );
        like( $@, qr/Usage: dashboard excel\.save-as/, 'save-as usage message' );
    }

    {
        my $ok = eval { Excel::CLI::_save_as( $config, [ 'a', 'b' ] ); 1 };
        ok( !$ok, 'save-as usage dies with too many paths' );
        like( $@, qr/Usage: dashboard excel\.save-as/, 'save-as too many args usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $got_config, $config, 'config passed to close-workbook' );
            is_deeply( $payload, { action => 'close-workbook', workbook => 'Book1' }, 'close-workbook payload forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_close_workbook( $config, ['--workbook', 'Book1'] );
        is( $result->{ok}, 1, 'close-workbook returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_close_workbook( $config, ['extra'] ); 1 };
        ok( !$ok, 'close-workbook usage dies with args' );
        like( $@, qr/Usage: dashboard excel\.close-workbook/, 'close-workbook usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $payload->{action}, 'list-workbooks', 'list-workbooks action name' );
            is_deeply( $payload, { action => 'list-workbooks' }, 'list-workbooks payload forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_list_workbooks( $config, [] );
        is( $result->{ok}, 1, 'list-workbooks returns interactive result' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply( $payload, { action => 'activate-workbook', workbook => 'Book1' },
                'activate-workbook payload forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_activate_workbook( $config, ['Book1'] );
        is( $result->{ok}, 1, 'activate-workbook returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_activate_workbook( $config, [] ); 1 };
        ok( !$ok, 'activate-workbook usage dies without workbook name' );
        like( $@, qr/Usage: dashboard excel\.activate-workbook/, 'activate-workbook usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply( $payload, { action => 'list-sheets', workbook => 'Book1' },
                'list-sheets payload forwarded' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_list_sheets( $config, [ '--workbook', 'Book1' ] );
        is( $result->{ok}, 1, 'list-sheets returns interactive result' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply(
                $payload,
                {
                    action   => 'range-get',
                    workbook => 'Book1',
                    sheet    => 'Sheet1',
                    range    => 'A1:C2',
                },
                'range-get payload forwarded'
            );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_range_get( $config, [ '--workbook', 'Book1', '--sheet', 'Sheet1', 'A1:C2' ] );
        is( $result->{ok}, 1, 'range-get returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_range_get( $config, [] ); 1 };
        ok( !$ok, 'range-get usage dies without range' );
        like( $@, qr/Usage: dashboard excel\.range-get/, 'range-get usage message' );
    }

    {
        my $temp = tempdir( CLEANUP => 1 );
        my $csv  = "$temp/data.csv";
        open my $fh, '>', $csv or die $!;
        print {$fh} "A,B\nC,D\n";
        close $fh;
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $payload->{action}, 'range-set', 'range-set action name' );
            is( $payload->{range}, 'A1:B2', 'range-set range forwarded' );
            is_deeply( $payload->{rows}, [ [ 'A', 'B' ], [ 'C', 'D' ] ], 'range-set csv rows parsed' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_range_set( $config, [ '--input', $csv, 'A1:B2' ] );
        is( $result->{ok}, 1, 'range-set returns interactive result from csv' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply( $payload->{rows}, [ [ '1', '2' ], [ '3', '4' ] ], 'range-set inline rows parsed' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_range_set( $config, [ '--values', '1,2;3,4', 'A1:B2' ] );
        is( $result->{ok}, 1, 'range-set returns interactive result from inline values' );
    }

    {
        my $ok = eval { Excel::CLI::_range_set( $config, ['A1:B2'] ); 1 };
        ok( !$ok, 'range-set usage dies without input values' );
        like( $@, qr/Usage: dashboard excel\.range-set/, 'range-set usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply(
                $payload,
                {
                    action   => 'find',
                    workbook => 'Book1',
                    sheet    => 'Sheet1',
                    query    => 'Budget',
                },
                'find payload forwarded'
            );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_find_text( $config, [ '--workbook', 'Book1', '--sheet', 'Sheet1', 'Budget' ] );
        is( $result->{ok}, 1, 'find returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_find_text( $config, [] ); 1 };
        ok( !$ok, 'find usage dies without query' );
        like( $@, qr/Usage: dashboard excel\.find/, 'find usage message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is_deeply(
                $payload,
                {
                    action      => 'export-csv',
                    workbook    => 'Book1',
                    sheet       => 'Sheet1',
                    range       => 'A1:B4',
                    export_path => 'C:\\Temp\\book.csv',
                },
                'export-csv payload forwarded'
            );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_export_csv(
            $config,
            [ '--workbook', 'Book1', '--sheet', 'Sheet1', '--range', 'A1:B4', 'C:\\Temp\\book.csv' ]
        );
        is( $result->{ok}, 1, 'export-csv returns interactive result' );
    }

    {
        my $ok = eval { Excel::CLI::_export_csv( $config, [] ); 1 };
        ok( !$ok, 'export-csv usage dies without windows path' );
        like( $@, qr/Usage: dashboard excel\.export-csv/, 'export-csv usage message' );
    }

    {
        my $temp = tempdir( CLEANUP => 1 );
        my $csv  = "$temp/import.csv";
        open my $fh, '>', $csv or die $!;
        print {$fh} "North,10\nSouth,20\n";
        close $fh;
        no warnings 'redefine';
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $got_config, $payload ) = @_;
            is( $payload->{action}, 'import-csv', 'import-csv action name' );
            is( $payload->{start_cell}, 'B2', 'import-csv start cell forwarded' );
            is( $payload->{local_file}, $csv, 'import-csv local file forwarded' );
            is_deeply( $payload->{rows}, [ [ 'North', '10' ], [ 'South', '20' ] ], 'import-csv rows parsed' );
            return { ok => 1 };
        };
        my $result = Excel::CLI::_import_csv( $config, [ '--start-cell', 'B2', $csv ] );
        is( $result->{ok}, 1, 'import-csv returns interactive result' );
    }
};

subtest 'interactive task helpers build scripts and decode task results' => sub {
    my $config = {
        log_root     => 'C:\\Users\\Public',
        mode         => 'ssh',
        ssh_server   => 'windows-host',
        task_prefix  => 'DashboardExcelSkill',
        windows_user => 'operator',
    };

    my $inner = Excel::CLI::_interactive_inner_script( 'eyJvayI6dHJ1ZX0=', 'C:\\Users\\Public\\job.log' );
    like( $inner, qr/\$logPath = 'C:\\Users\\Public\\job\.log'/, 'inner script includes log path' );
    like( $inner, qr/\[Convert\]::FromBase64String\('eyJvayI6dHJ1ZX0='\)/,
        'inner script includes payload' );
    like( $inner, qr/Unsupported action:/, 'inner script includes action failure path' );
    like( $inner, qr/function Resolve-Workbook/, 'inner script includes workbook resolver' );
    like( $inner, qr/function Write-CsvRows/, 'inner script includes csv writer' );

    my $outer = Excel::CLI::_interactive_outer_script(
        inner     => $inner,
        log_path  => 'C:\\Users\\Public\\job.log',
        task_name => 'DashboardExcelSkill-open-123',
        user      => 'operator',
    );
    like( $outer, qr/Register-ScheduledTask/, 'outer script registers task' );
    like( $outer, qr/\$taskName = 'DashboardExcelSkill-open-123'/, 'outer script includes task name' );
    like( $outer, qr/New-ScheduledTaskPrincipal -UserId 'operator'/, 'outer script includes user' );

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub {
            return {
                ok     => 1,
                stderr => q{},
                stdout => "noise\nRESULT {\"ok\":true,\"action\":\"open\"}\n",
            };
        };
        my $result = Excel::CLI::_interactive_excel_action( $config, { action => 'open' } );
        ok( $result->{ok}, 'interactive result marked ok' );
        is( $result->{action}, 'open', 'interactive action preserved' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub {
            return { ok => 1, stderr => 'stderr text', stdout => "noise only\n" };
        };
        my $result = Excel::CLI::_interactive_excel_action( $config, { action => 'open' } );
        is( $result->{ok}, 0, 'missing RESULT returns failure' );
        like( $result->{error}, qr/did not return a RESULT line/, 'missing RESULT message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub {
            return { ok => 1, stderr => 'stderr text', stdout => "RESULT not-json\n" };
        };
        my $result = Excel::CLI::_interactive_excel_action( $config, { action => 'open' } );
        is( $result->{ok}, 0, 'bad RESULT json returns failure' );
        like( $result->{error}, qr/Unable to decode remote Excel RESULT payload/,
            'bad RESULT message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_run_powershell = sub { return { error => 'pwsh failed', ok => 0 } };
        my $result = Excel::CLI::_interactive_excel_action( $config, { action => 'open' } );
        is_deeply( $result, { error => 'pwsh failed', ok => 0 }, 'run failure returned as-is' );
    }
};

subtest 'powershell execution helpers route through local binaries and ssh' => sub {
    my $bin  = tempdir( CLEANUP => 1 );
    my $logs = tempdir( CLEANUP => 1 );

    write_executable(
        "$bin/powershell",
        <<"BASH"
#!/usr/bin/env bash
printf '%s\n' "\$@" > "$logs/powershell-args.txt"
if [ "\${POWERSHELL_MODE:-ok}" = "fail" ]; then
  echo "pwsh stdout"
  echo "pwsh stderr" >&2
  exit 9
fi
echo "\${POWERSHELL_STDOUT:-local ok}"
if [ -n "\${POWERSHELL_STDERR:-}" ]; then
  echo "\$POWERSHELL_STDERR" >&2
fi
BASH
    );

    write_executable(
        "$bin/ssh",
        <<"BASH"
#!/usr/bin/env bash
printf '%s\n' "\$@" > "$logs/ssh-args.txt"
if [ "\$1" = "-G" ]; then
  if [ "\${SSH_G_MODE:-ok}" = "fail" ]; then
    exit 1
  fi
  echo "host \$2"
  if [ "\${SSH_G_NO_USER:-0}" = "1" ]; then
    exit 0
  fi
  echo "user \${SSH_G_USER:-operator}"
  exit 0
fi
if [ "\${SSH_MODE:-ok}" = "fail" ]; then
  echo "ssh stdout"
  echo "ssh stderr" >&2
  exit 7
fi
echo "\${SSH_STDOUT:-remote ok}"
if [ -n "\${SSH_STDERR:-}" ]; then
  echo "\$SSH_STDERR" >&2
fi
BASH
    );

    local $ENV{PATH} = "$bin:$ENV{PATH}";

    {
        local $ENV{POWERSHELL_MODE}   = 'ok';
        local $ENV{POWERSHELL_STDOUT} = 'local stdout';
        local $ENV{POWERSHELL_STDERR} = 'local stderr';
        my $result = Excel::CLI::_run_local_powershell('Write-Output "hello"');
        is( $result->{ok}, 1, 'local powershell success' );
        is( $result->{stdout}, "local stdout\n", 'local stdout captured' );
        is( $result->{stderr}, "local stderr\n", 'local stderr captured' );
        my $args = do {
            open my $fh, '<', "$logs/powershell-args.txt" or die $!;
            local $/;
            <$fh>;
        };
        like( $args, qr/-EncodedCommand/, 'local powershell used encoded command' );
    }

    {
        local $ENV{POWERSHELL_MODE} = 'fail';
        my $result = Excel::CLI::_run_local_powershell('Write-Output "hello"');
        is( $result->{ok}, 0, 'local powershell failure reported' );
        is( $result->{exit_code}, 9, 'local powershell exit code captured' );
        like( $result->{error}, qr/Local PowerShell command failed/, 'local failure message' );
    }

    {
        local $ENV{SSH_MODE}   = 'ok';
        local $ENV{SSH_STDOUT} = 'remote stdout';
        local $ENV{SSH_STDERR} = 'remote stderr';
        my $result = Excel::CLI::_run_remote_powershell( 'windows-host', 'Write-Output "remote"' );
        is( $result->{ok}, 1, 'remote powershell success' );
        is( $result->{stdout}, "remote stdout\n", 'remote stdout captured' );
        is( $result->{stderr}, "remote stderr\n", 'remote stderr captured' );
        my $args = do {
            open my $fh, '<', "$logs/ssh-args.txt" or die $!;
            local $/;
            <$fh>;
        };
        like( $args, qr/^-n\nwindows-host\npowershell -NoProfile -NonInteractive -EncodedCommand /m,
            'remote powershell delegated through ssh' );
    }

    {
        local $ENV{SSH_MODE} = 'fail';
        my $result = Excel::CLI::_run_remote_powershell( 'windows-host', 'Write-Output "remote"' );
        is( $result->{ok}, 0, 'remote powershell failure reported' );
        is( $result->{exit_code}, 7, 'remote powershell exit code captured' );
        like( $result->{error}, qr/Remote PowerShell command failed/, 'remote failure message' );
    }

    {
        my $user = Excel::CLI::_default_windows_user_for_ssh_server('windows-host');
        is( $user, 'operator', 'ssh -G username extracted' );
    }

    {
        local $ENV{SSH_G_MODE} = 'fail';
        my $user = Excel::CLI::_default_windows_user_for_ssh_server('windows-host');
        is( $user, q{}, 'ssh -G failure returns empty username' );
    }

    {
        local $ENV{SSH_G_NO_USER} = 1;
        my $user = Excel::CLI::_default_windows_user_for_ssh_server('windows-host');
        is( $user, q{}, 'ssh -G with no user line returns empty username' );
    }

    {
        no warnings 'redefine';
        my $local_calls  = 0;
        my $remote_calls = 0;
        local *Excel::CLI::_run_local_powershell = sub { $local_calls++; return { ok => 1 } };
        local *Excel::CLI::_run_remote_powershell = sub { $remote_calls++; return { ok => 1 } };
        Excel::CLI::_run_powershell( { mode => 'local' }, 'Write-Output "local"' );
        Excel::CLI::_run_powershell( { mode => 'ssh', ssh_server => 'windows-host' }, 'Write-Output "remote"' );
        is( $local_calls, 1, 'local run path used once' );
        is( $remote_calls, 1, 'remote run path used once' );
    }
};

done_testing;
