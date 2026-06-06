use strict;
use warnings;

use File::Path qw(make_path);
use File::Temp qw(tempdir);
use Test::More;

use lib 'lib';

use Excel::CLI ();

sub capture_print_result {
    my ( $result, %args ) = @_;
    my ( $stdout, $stderr ) = ( q{}, q{} );
    my $exit;
    {
        open my $out, '>', \$stdout or die $!;
        open my $err, '>', \$stderr or die $!;
        local *STDOUT = $out;
        local *STDERR = $err;
        $exit = Excel::CLI::_print_result( $result, %args );
    }
    return ( $exit, $stdout, $stderr );
}

subtest 'print_result emits summary by default and json on request' => sub {
    my ( $ok_exit, $ok_stdout, $ok_stderr ) =
      capture_print_result( { action => 'demo', ok => 1 } );
    is( $ok_exit, 0, 'success exit code' );
    like( $ok_stdout, qr/Excel Result/, 'default success prints summary title' );
    is( $ok_stderr, q{}, 'no stderr on success' );

    my ( $bad_exit, $bad_stdout, $bad_stderr ) =
      capture_print_result( { error => 'broken', ok => 0 } );
    is( $bad_exit, 1, 'failure exit code' );
    is( $bad_stdout, q{}, 'no stdout on failure' );
    like( $bad_stderr, qr/Excel Error/, 'default failure prints summary title' );
    like( $bad_stderr, qr/broken/, 'default failure prints error text' );

    my ( $json_exit, $json_stdout, $json_stderr ) =
      capture_print_result( { action => 'demo', ok => 1 }, format => 'json' );
    is( $json_exit, 0, 'json success exit code' );
    like( $json_stdout, qr/"ok"\s*:\s*1/, 'json success printed to stdout' );
    is( $json_stderr, q{}, 'json success has no stderr' );
};

subtest 'runtime config helpers use HOME and persist canonical json' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    is( Excel::CLI::_runtime_config_dir(), "$home/.excel", 'runtime config dir' );
    is( Excel::CLI::_runtime_config_path(), "$home/.excel/config.json",
        'runtime config path' );

    Excel::CLI::_write_runtime_config(
        {
            mode         => 'local',
            windows_user => 'alice',
            ssh_servers  => ['windows-host'],
        }
    );

    my $config = Excel::CLI::_read_runtime_config_file();
    is( $config->{mode}, 'local', 'mode persisted' );
    is( $config->{windows_user}, 'alice', 'windows user persisted' );
    is_deeply( $config->{ssh_servers}, ['windows-host'], 'ssh server list persisted' );
};

subtest 'load_runtime_config reports missing and incomplete config clearly' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    my $missing = Excel::CLI::_load_runtime_config();
    is( $missing->{ok}, 0, 'missing config is not ok' );
    like( $missing->{error}, qr/not configured yet/, 'missing config error' );
    like( $missing->{reminder}, qr/excel\.init/, 'missing config reminder' );

    Excel::CLI::_write_runtime_config( { ssh_servers => ['windows-host'] } );
    my $incomplete = Excel::CLI::_load_runtime_config();
    is( $incomplete->{ok}, 0, 'incomplete config is not ok' );
    like( $incomplete->{error}, qr/config is incomplete/, 'incomplete error' );

    Excel::CLI::_write_runtime_config(
        {
            mode         => 'local',
            windows_user => 'alice',
        }
    );
    my $complete = Excel::CLI::_load_runtime_config();
    is( $complete->{ok}, 1, 'complete config loads successfully' );
    is( $complete->{mode}, 'local', 'complete config preserves mode' );
    is( $complete->{windows_user}, 'alice', 'complete config preserves windows user' );
    is( $complete->{config_path}, "$home/.excel/config.json", 'complete config reports path' );
};

subtest 'init local mode supports explicit and interactive setup' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    my $explicit = Excel::CLI::_init_config(
        [ '--local', '--windows-user', 'alice', '--log-root', 'C:\\Logs', '--task-prefix', 'ExcelSkill' ]
    );

    is( $explicit->{ok}, 1, 'explicit local init ok' );
    is( $explicit->{config}->{mode}, 'local', 'local mode stored' );
    is( $explicit->{config}->{windows_user}, 'alice', 'explicit user stored' );
    is( $explicit->{config}->{log_root}, 'C:\\Logs', 'explicit log root stored' );
    is( $explicit->{config}->{task_prefix}, 'ExcelSkill', 'explicit task prefix stored' );

    my @prompts;
    {
        no warnings 'redefine';
        local *Excel::CLI::_prompt = sub {
            my ($message) = @_;
            push @prompts, $message;
            return 'local';
        };
        local *Excel::CLI::_default_local_windows_user = sub {'bob'};
        my $interactive = Excel::CLI::_init_config( [] );
        is( $interactive->{config}->{mode}, 'local', 'interactive local mode stored' );
        is( $interactive->{config}->{windows_user}, 'bob', 'default local user applied' );
    }

    is_deeply( \@prompts, ['Excel mode [remote/local]: '], 'interactive local prompt shown once' );
};

subtest 'init remote mode supports explicit, interactive, and remove flows' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    {
        no warnings 'redefine';
        local *Excel::CLI::_default_windows_user_for_ssh_server = sub {'operator'};
        local *Excel::CLI::_default_local_windows_user          = sub {'fallback'};

        my $remote = Excel::CLI::_init_config( ['--ssh-server', 'windows-host'] );
        is( $remote->{ok}, 1, 'remote init ok' );
        is( $remote->{config}->{mode}, 'ssh', 'ssh mode stored' );
        is( $remote->{config}->{ssh_server}, 'windows-host', 'ssh server stored' );
        is( $remote->{config}->{windows_user}, 'operator', 'ssh-derived username stored' );
        is_deeply( $remote->{config}->{ssh_servers}, ['windows-host'], 'server remembered once' );

        my $remote_again = Excel::CLI::_init_config( ['--ssh-server', 'windows-host'] );
        is_deeply( $remote_again->{config}->{ssh_servers}, ['windows-host'],
            'repeated server is not duplicated' );
    }

    {
        my @answers = ( 'remote', 'studio.pc' );
        no warnings 'redefine';
        local *Excel::CLI::_prompt = sub { shift @answers };
        local *Excel::CLI::_default_windows_user_for_ssh_server = sub {q{}};
        local *Excel::CLI::_default_local_windows_user          = sub {'fallback'};
        my $interactive = Excel::CLI::_init_config( [] );
        is( $interactive->{config}->{mode}, 'ssh', 'interactive remote mode stored' );
        is( $interactive->{config}->{ssh_server}, 'studio.pc', 'interactive server stored' );
        is( $interactive->{config}->{windows_user}, 'fallback', 'fallback username applied' );
    }

    Excel::CLI::_write_runtime_config(
        {
            log_root     => 'C:\\Users\\Public',
            mode         => 'ssh',
            ssh_server   => 'windows-host',
            ssh_servers  => [ 'windows-host', 'second-host' ],
            task_prefix  => 'DashboardExcelSkill',
            windows_user => 'operator',
        }
    );
    my $removed = Excel::CLI::_init_config( ['--remove-ssh-server', 'windows-host'] );
    is( $removed->{ok}, 1, 'remove server ok' );
    is( $removed->{removed_server}, 'windows-host', 'removed server returned' );
    is_deeply( $removed->{remaining_ssh_servers}, ['second-host'], 'remaining servers returned' );

    {
        my @answers = ( 'remote', q{} );
        no warnings 'redefine';
        local *Excel::CLI::_prompt = sub { shift @answers };
        local *Excel::CLI::_default_windows_user_for_ssh_server = sub {q{}};
        local *Excel::CLI::_default_local_windows_user          = sub {'fallback'};
        my $error = eval { Excel::CLI::_init_config( [] ); 1 };
        ok( !$error, 'missing prompted ssh server dies' );
        like( $@, qr/Usage: dashboard excel\.init --local \| --ssh-server NAME/,
            'interactive missing server surfaces usage' );
    }
};

subtest 'prompt and default local windows user helpers behave predictably' => sub {
    my $answer;
    {
        open my $in, '<', \"alpha\n" or die $!;
        local *STDIN = $in;
        $answer = Excel::CLI::_prompt('Prompt: ');
    }
    is( $answer, 'alpha', 'prompt trims newline' );

    local $ENV{USERNAME} = 'win-user';
    local $ENV{USER}     = 'unix-user';
    is( Excel::CLI::_default_local_windows_user(), 'win-user',
        'USERNAME preferred over USER' );

    local $ENV{USERNAME} = q{};
    is( Excel::CLI::_default_local_windows_user(), 'unix-user',
        'USER used when USERNAME absent' );

    local $ENV{USER} = q{};
    is( Excel::CLI::_default_local_windows_user(), 'user',
        'hard fallback user returned' );
};

subtest 'misc helper functions normalize addresses and quote safely' => sub {
    my @cells = Excel::CLI::_parse_assignments( 'A1=Hello', 'A2', 'World' );
    is_deeply(
        \@cells,
        [
            { address => 'A1', value => 'Hello' },
            { address => 'A2', value => 'World' },
        ],
        'assignments parsed from equals and pair syntax'
    );

    my $missing = eval { Excel::CLI::_parse_assignments('A3'); 1 };
    ok( !$missing, 'missing value dies' );
    like( $@, qr/Missing value for cell A3/, 'missing assignment value error' );

    is( Excel::CLI::_target_host( { mode => 'local' } ), 'localhost', 'local target host' );
    is( Excel::CLI::_target_host( { mode => 'ssh', ssh_server => 'windows-host' } ),
        'windows-host', 'ssh target host' );

    is( Excel::CLI::_extract_result_line("noise\nRESULT {\"ok\":true}\n"),
        '{"ok":true}', 'result line extracted' );
    ok( !defined Excel::CLI::_extract_result_line("noise\n"), 'missing result line returns undef' );

    is( Excel::CLI::_ps_single_quote("can't"), q{'can''t'}, 'powershell quote escapes single quotes' );
    like( Excel::CLI::_ps_here_string("alpha\nbeta"), qr/\@'\nalpha\nbeta\n'@/,
        'powershell here string wraps content' );
    is( Excel::CLI::_shell_single_quote("can't"), q{'can'"'"'t'},
        'shell quote escapes single quotes' );
};

subtest 'output helpers render tables and parse output options' => sub {
    my @argv = ( 'A1=Hello', '-o', 'json', 'A2=World' );
    my $format = Excel::CLI::_extract_output_format( \@argv );
    is( $format, 'json', 'json output format selected' );
    is_deeply( \@argv, [ 'A1=Hello', 'A2=World' ], 'output option removed from argv' );

    my $summary = Excel::CLI::_summarize_result(
        {
            ok     => 1,
            action => 'set-cell',
            active_workbook => 'Book1',
            active_sheet    => 'Sheet1',
            cells           => [
                { address => 'A1', value => 'Hello' },
                { address => 'A2', value => 'World' },
            ],
        }
    );
    like( $summary, qr/Excel Cells Written/, 'set-cell summary title' );
    like( $summary, qr/\|\s*Cell\s*\|\s*Value\s*\|/, 'set-cell summary renders grid' );
    like( $summary, qr/Hello/, 'set-cell summary includes cell value' );

    my $status = Excel::CLI::_summarize_result(
        {
            ok       => 1,
            action   => 'status',
            host     => 'windows-host',
            mode     => 'ssh',
            user     => 'operator',
            explorer => { Id => 42, UserName => 'operator' },
            excel    => [],
        }
    );
    like( $status, qr/Excel Status/, 'status summary title' );
    like( $status, qr/windows-host/, 'status summary includes host' );

    my $status_with_excel = Excel::CLI::_summarize_result(
        {
            ok       => 1,
            action   => 'status',
            host     => 'windows-host',
            mode     => 'ssh',
            user     => 'operator',
            explorer => { Id => 42, UserName => 'operator' },
            excel    => [
                {
                    Id              => 88,
                    UserName        => 'operator',
                    SessionId       => 1,
                    MainWindowTitle => 'Budget.xlsx',
                },
            ],
        }
    );
    like( $status_with_excel, qr/Budget\.xlsx/, 'status summary renders excel process table' );

    my $init = Excel::CLI::_summarize_result(
        {
            ok          => 1,
            action      => 'init',
            config_path => '/tmp/.excel/config.json',
            config      => {
                mode         => 'ssh',
                windows_user => 'operator',
                ssh_server   => 'windows-host',
                task_prefix  => 'ExcelSkill',
                log_root     => 'C:\\Logs',
            },
        }
    );
    like( $init, qr/Excel Init/, 'init summary title' );
    like( $init, qr/windows-host/, 'init summary includes ssh server' );

    my $removed = Excel::CLI::_summarize_result(
        {
            ok                    => 1,
            action                => 'init',
            config_path           => '/tmp/.excel/config.json',
            removed_server        => 'windows-host',
            remaining_ssh_servers => [],
        }
    );
    like( $removed, qr/Removed Server/, 'remove-server summary includes removed server row' );
    like( $removed, qr/\(none\)/, 'remove-server summary shows no remaining servers' );

    my $open = Excel::CLI::_summarize_result(
        {
            ok        => 1,
            action    => 'open',
            host      => 'windows-host',
            visible   => 1,
            workbooks => 2,
        }
    );
    like( $open, qr/Open Workbooks/, 'open summary includes workbook count' );

    my $new = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'new',
            workbook_count  => 1,
            active_workbook => 'Book1',
            active_sheet    => 'Sheet1',
        }
    );
    like( $new, qr/Active Sheet/, 'new summary includes active sheet' );

    my $get = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'get-cell',
            active_workbook => 'Book1',
            active_sheet    => 'Sheet1',
            cells           => [
                { address => 'A1', value => '42' },
            ],
        }
    );
    like( $get, qr/Excel Cells Read/, 'get-cell summary title' );
    like( $get, qr/\bRead\b/, 'get-cell summary verb' );

    my $save = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'save-as',
            active_workbook => 'Book1',
            saved_path      => 'C:\\Temp\\Book1.xlsx',
            format          => 51,
        }
    );
    like( $save, qr/C:\\Temp\\Book1\.xlsx/, 'save summary includes target path' );

    my $close = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'close-workbook',
            closed_workbook => 'Book1',
            workbook_count  => 0,
            excel_visible   => 0,
        }
    );
    like( $close, qr/Excel Visible/, 'close summary includes visibility row' );
    like( $close, qr/\bno\b/, 'close summary renders false visibility' );

    my $workbooks = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'list-workbooks',
            active_workbook => 'Budget.xlsx',
            active_sheet    => 'Summary',
            workbooks       => [
                { name => 'Budget.xlsx', path => 'C:\\Docs\\Budget.xlsx', active_sheet => 'Summary' },
                { name => 'Notes.xlsx',  path => 'C:\\Docs\\Notes.xlsx',  active_sheet => 'Sheet1' },
            ],
        }
    );
    like( $workbooks, qr/Excel Workbooks/, 'list-workbooks summary title' );
    like( $workbooks, qr/Notes\.xlsx/, 'list-workbooks summary includes workbook row' );

    my $activate = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'activate-workbook',
            active_workbook => 'Budget.xlsx',
            active_sheet    => 'Summary',
        }
    );
    like( $activate, qr/Excel Activate Workbook/, 'activate-workbook summary title' );

    my $sheets = Excel::CLI::_summarize_result(
        {
            ok           => 1,
            action       => 'list-sheets',
            workbook     => 'Budget.xlsx',
            active_sheet => 'Summary',
            sheets       => [
                { index => 1, name => 'Summary' },
                { index => 2, name => 'Data' },
            ],
        }
    );
    like( $sheets, qr/Excel Sheets/, 'list-sheets summary title' );
    like( $sheets, qr/\bData\b/, 'list-sheets summary includes sheet row' );

    my $range_read = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'range-get',
            active_workbook => 'Budget.xlsx',
            active_sheet    => 'Summary',
            range           => 'A1:B2',
            row_count       => 2,
            column_count    => 2,
            rows            => [
                { index => 1, values => [ 'North', '10' ] },
                { index => 2, values => [ 'South', '20' ] },
            ],
        }
    );
    like( $range_read, qr/Excel Range Read/, 'range-get summary title' );
    like( $range_read, qr/North \| 10/, 'range-get summary includes row values' );

    my $range_write = Excel::CLI::_summarize_result(
        {
            ok              => 1,
            action          => 'range-set',
            active_workbook => 'Budget.xlsx',
            active_sheet    => 'Summary',
            range           => 'A1:B2',
            row_count       => 2,
            column_count    => 2,
            rows            => [
                { index => 1, values => [ 'North', '10' ] },
            ],
        }
    );
    like( $range_write, qr/Excel Range Written/, 'range-set summary title' );

    my $import = Excel::CLI::_summarize_result(
        {
            ok           => 1,
            action       => 'import-csv',
            workbook     => 'Budget.xlsx',
            sheet        => 'Summary',
            range        => 'B2:C3',
            row_count    => 2,
            column_count => 2,
            rows         => [
                { index => 1, values => [ 'North', '10' ] },
            ],
        }
    );
    like( $import, qr/Excel CSV Imported/, 'import-csv summary title' );

    my $find = Excel::CLI::_summarize_result(
        {
            ok       => 1,
            action   => 'find',
            workbook => 'Budget.xlsx',
            sheet    => 'Summary',
            query    => 'North',
            matches  => [
                { address => 'A1', value => 'North' },
            ],
        }
    );
    like( $find, qr/Excel Find/, 'find summary title' );
    like( $find, qr/A1/, 'find summary includes match row' );

    my $export = Excel::CLI::_summarize_result(
        {
            ok          => 1,
            action      => 'export-csv',
            workbook    => 'Budget.xlsx',
            sheet       => 'Summary',
            range       => 'A1:B3',
            export_path => 'C:\\Temp\\budget.csv',
        }
    );
    like( $export, qr/Excel CSV Export/, 'export-csv summary title' );
    like( $export, qr/C:\\Temp\\budget\.csv/, 'export-csv summary path' );

    my $generic = Excel::CLI::_summarize_result( { ok => 1 } );
    like( $generic, qr/Excel Result/, 'generic summary title' );

    my $error = Excel::CLI::_summarize_error(
        {
            ok          => 0,
            error       => 'Excel is not configured yet',
            reminder    => 'Run dashboard excel.init --local',
            config_path => '/tmp/.excel/config.json',
        }
    );
    like( $error, qr/Excel Error/, 'error summary title' );
    like( $error, qr/Run dashboard excel\.init --local/, 'error summary includes reminder' );

    my $detailed_error = Excel::CLI::_summarize_error(
        {
            ok     => 0,
            task   => 'ExcelTask-1',
            stdout => 'stdout text',
            stderr => 'stderr text',
        }
    );
    like( $detailed_error, qr/Unknown error/, 'error summary uses unknown error fallback' );
    like( $detailed_error, qr/ExcelTask-1/, 'error summary includes task id' );
    like( $detailed_error, qr/stdout text/, 'error summary includes stdout' );
    like( $detailed_error, qr/stderr text/, 'error summary includes stderr' );

    is( Excel::CLI::_bool_text(1), 'yes', 'bool_text yes' );
    is( Excel::CLI::_bool_text(0), 'no', 'bool_text no' );
    is( Excel::CLI::_bool_text(undef), 'no', 'bool_text undef is no' );
    is( Excel::CLI::_value_or_na(undef), '(n/a)', 'undef normalized' );
    is( Excel::CLI::_value_or_na(q{}), '(n/a)', 'empty string normalized' );
    is( Excel::CLI::_value_or_na('alpha'), 'alpha', 'normal value preserved' );

    my $json = Excel::CLI::_encode_json( { ok => 1, action => 'demo' } );
    like( $json, qr/"action"\s*:\s*"demo"/, 'encode_json returns canonical payload' );

    my $grid = Excel::CLI::_render_grid(
        [ 'A', 'B' ],
        [
            [ 'alpha', undef ],
            [ 'beta',  'value' ],
        ]
    );
    like( $grid, qr/\|\s*A\s*\|\s*B\s*\|/, 'render_grid prints headers' );
    like( $grid, qr/beta/, 'render_grid prints row values' );

    my $named = Excel::CLI::_render_named_table( 'Named', [ [ 'One', '1' ] ] );
    like( $named, qr/^Named/m, 'render_named_table prints title' );

    my @target_argv = ( '--workbook', 'Book1', '--sheet', 'Sheet1', 'A1' );
    my $target = Excel::CLI::_parse_targeting_options( \@target_argv );
    is_deeply( $target, { workbook => 'Book1', sheet => 'Sheet1' }, 'targeting options extracted' );
    is_deeply( \@target_argv, ['A1'], 'targeting options removed from argv' );

    my $temp = tempdir( CLEANUP => 1 );
    my $csv  = "$temp/data.csv";
    open my $csv_fh, '>', $csv or die $!;
    print {$csv_fh} "A,B\nC,D\n";
    close $csv_fh;
    is_deeply( Excel::CLI::_read_local_csv_rows($csv), [ [ 'A', 'B' ], [ 'C', 'D' ] ],
        'local csv rows parsed' );
    is_deeply( Excel::CLI::_parse_inline_rows('1,2;3,4'), [ [ '1', '2' ], [ '3', '4' ] ],
        'inline row spec parsed' );

    {
        my @bad = ('-o');
        my $ok = eval { Excel::CLI::_extract_output_format( \@bad ); 1 };
        ok( !$ok, 'missing -o value dies' );
        like( $@, qr/Usage: -o json/, 'missing -o value usage' );
    }

    {
        my @bad = ( '-o', 'yaml' );
        my $ok = eval { Excel::CLI::_extract_output_format( \@bad ); 1 };
        ok( !$ok, 'unsupported format dies' );
        like( $@, qr/Unsupported output format: yaml/, 'unsupported format error' );
    }
};

subtest 'main dispatch validates inputs and routes actions' => sub {
    {
        my $ok = eval { Excel::CLI::main(); 1 };
        ok( !$ok, 'missing action dies' );
        like( $@, qr/Missing action/, 'missing action message' );
    }

    {
        my $ok = eval { Excel::CLI::main( action => 'init', argv => 'bad' ); 1 };
        ok( !$ok, 'non-array argv dies' );
        like( $@, qr/argv must be an array reference/, 'argv type message' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_init_config = sub {
            my ($argv) = @_;
            is_deeply( $argv, ['--local'], 'init argv passed through' );
            return { ok => 1 };
        };
        local *Excel::CLI::_print_result = sub {
            my ( $result, %args ) = @_;
            is( $result->{ok}, 1, 'init result sent to print_result' );
            is( $args{format}, 'summary', 'default format sent to print_result' );
            return 7;
        };
        is( Excel::CLI::main( action => 'init', argv => ['--local'] ), 7,
            'init dispatch returns print_result exit code' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_init_config = sub {
            my ($argv) = @_;
            is_deeply( $argv, [], 'init defaults argv to empty array' );
            return { ok => 1 };
        };
        local *Excel::CLI::_print_result = sub {
            my ( $result, %args ) = @_;
            is( $args{format}, 'summary', 'default format remains summary without argv' );
            return 8;
        };
        is( Excel::CLI::main( action => 'init' ), 8, 'init without argv uses empty arrayref' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_init_config = sub {
            my ($argv) = @_;
            is_deeply( $argv, ['--local'], 'json mode stripped from init argv' );
            return { ok => 1 };
        };
        local *Excel::CLI::_print_result = sub {
            my ( $result, %args ) = @_;
            is( $args{format}, 'json', 'json format sent to print_result' );
            return 9;
        };
        is( Excel::CLI::main( action => 'init', argv => [ '--local', '-o', 'json' ] ), 9,
            'init json format dispatch returns print_result exit code' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_load_runtime_config = sub { return { error => 'need init', ok => 0 } };
        local *Excel::CLI::_print_result = sub {
            my ( $result, %args ) = @_;
            is( $result->{error}, 'need init', 'config error forwarded to print_result' );
            is( $args{format}, 'summary', 'config error uses default format' );
            return 4;
        };
        is( Excel::CLI::main( action => 'status', argv => [] ), 4,
            'config error short-circuits action dispatch' );
    }

    my %handlers = (
        'activate-workbook' => '_activate_workbook',
        'export-csv'        => '_export_csv',
        find               => '_find_text',
        status           => '_status',
        'import-csv'      => '_import_csv',
        'list-sheets'     => '_list_sheets',
        'list-workbooks'  => '_list_workbooks',
        open             => '_interactive_excel_action',
        new              => '_interactive_excel_action',
        'range-get'       => '_range_get',
        'range-set'       => '_range_set',
        'set-cell'       => '_set_cell',
        'get-cell'       => '_get_cell',
        'save-as'        => '_save_as',
        'close-workbook' => '_close_workbook',
    );

    for my $action ( sort keys %handlers ) {
        no warnings 'redefine';
        my @seen;
        local *Excel::CLI::_load_runtime_config = sub { return { config => 1, ok => 1 } };
        local *Excel::CLI::_status = sub {
            push @seen, 'status';
            return { ok => 1, which => 'status' };
        };
        local *Excel::CLI::_activate_workbook = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'activate-workbook';
            is_deeply( $argv, ['arg'], 'activate-workbook argv forwarded' );
            return { ok => 1, which => 'activate-workbook' };
        };
        local *Excel::CLI::_list_workbooks = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'list-workbooks';
            is_deeply( $argv, ['arg'], 'list-workbooks argv forwarded' );
            return { ok => 1, which => 'list-workbooks' };
        };
        local *Excel::CLI::_list_sheets = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'list-sheets';
            is_deeply( $argv, ['arg'], 'list-sheets argv forwarded' );
            return { ok => 1, which => 'list-sheets' };
        };
        local *Excel::CLI::_range_get = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'range-get';
            is_deeply( $argv, ['arg'], 'range-get argv forwarded' );
            return { ok => 1, which => 'range-get' };
        };
        local *Excel::CLI::_range_set = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'range-set';
            is_deeply( $argv, ['arg'], 'range-set argv forwarded' );
            return { ok => 1, which => 'range-set' };
        };
        local *Excel::CLI::_find_text = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'find';
            is_deeply( $argv, ['arg'], 'find argv forwarded' );
            return { ok => 1, which => 'find' };
        };
        local *Excel::CLI::_export_csv = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'export-csv';
            is_deeply( $argv, ['arg'], 'export-csv argv forwarded' );
            return { ok => 1, which => 'export-csv' };
        };
        local *Excel::CLI::_import_csv = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'import-csv';
            is_deeply( $argv, ['arg'], 'import-csv argv forwarded' );
            return { ok => 1, which => 'import-csv' };
        };
        local *Excel::CLI::_interactive_excel_action = sub {
            my ( $config, $payload ) = @_;
            push @seen, $payload->{action};
            return { ok => 1, which => $payload->{action} };
        };
        local *Excel::CLI::_set_cell = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'set-cell';
            is_deeply( $argv, ['arg'], 'set-cell argv forwarded' );
            return { ok => 1, which => 'set-cell' };
        };
        local *Excel::CLI::_get_cell = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'get-cell';
            is_deeply( $argv, ['arg'], 'get-cell argv forwarded' );
            return { ok => 1, which => 'get-cell' };
        };
        local *Excel::CLI::_save_as = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'save-as';
            is_deeply( $argv, ['arg'], 'save-as argv forwarded' );
            return { ok => 1, which => 'save-as' };
        };
        local *Excel::CLI::_close_workbook = sub {
            my ( $config, $argv ) = @_;
            push @seen, 'close-workbook';
            is_deeply( $argv, ['arg'], 'close-workbook argv forwarded' );
            return { ok => 1, which => 'close-workbook' };
        };
        local *Excel::CLI::_print_result = sub {
            my ( $result, %args ) = @_;
            is( $args{format}, 'summary', 'default format forwarded for action dispatch' );
            return $result->{which};
        };

        my $return = Excel::CLI::main( action => $action, argv => ['arg'] );
        if ( $action eq 'status' ) {
            is_deeply( \@seen, ['status'], 'status handler invoked' );
            is( $return, 'status', 'status return bubbled back' );
        }
        elsif ( $action eq 'open' || $action eq 'new' ) {
            is_deeply( \@seen, [$action], "$action routed through interactive action" );
            is( $return, $action, "$action return bubbled back" );
        }
        else {
            is_deeply( \@seen, [$action], "$action handler invoked" );
            is( $return, $action, "$action return bubbled back" );
        }
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_load_runtime_config = sub { return { ok => 1 } };
        my $ok = eval { Excel::CLI::main( action => 'unknown', argv => [] ); 1 };
        ok( !$ok, 'unknown action dies' );
        like( $@, qr/Unknown excel action: unknown/, 'unknown action message' );
    }

    {
        my $ok = eval { Excel::CLI::main( action => 'status', argv => ['-o'] ); 1 };
        ok( !$ok, 'bad global output option dies before dispatch' );
        like( $@, qr/Usage: -o json/, 'bad global output option message' );
    }
};

done_testing;
