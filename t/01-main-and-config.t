use strict;
use warnings;

use File::Temp qw(tempdir);
use Test::More;

use lib 'lib';

use Excel::CLI ();

sub capture_print_result {
    my ($result) = @_;
    my ( $stdout, $stderr ) = ( q{}, q{} );
    my $exit;
    {
        open my $out, '>', \$stdout or die $!;
        open my $err, '>', \$stderr or die $!;
        local *STDOUT = $out;
        local *STDERR = $err;
        $exit = Excel::CLI::_print_result($result);
    }
    return ( $exit, $stdout, $stderr );
}

subtest 'print_result emits canonical json to the right stream' => sub {
    my ( $ok_exit, $ok_stdout, $ok_stderr ) =
      capture_print_result( { action => 'demo', ok => 1 } );
    is( $ok_exit, 0, 'success exit code' );
    like( $ok_stdout, qr/"ok"\s*:\s*1/, 'success printed to stdout' );
    is( $ok_stderr, q{}, 'no stderr on success' );

    my ( $bad_exit, $bad_stdout, $bad_stderr ) =
      capture_print_result( { error => 'broken', ok => 0 } );
    is( $bad_exit, 1, 'failure exit code' );
    is( $bad_stdout, q{}, 'no stdout on failure' );
    like( $bad_stderr, qr/"error"\s*:\s*"broken"/, 'failure printed to stderr' );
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
            my ($result) = @_;
            is( $result->{ok}, 1, 'init result sent to print_result' );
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
        local *Excel::CLI::_print_result = sub { return 8 };
        is( Excel::CLI::main( action => 'init' ), 8, 'init without argv uses empty arrayref' );
    }

    {
        no warnings 'redefine';
        local *Excel::CLI::_load_runtime_config = sub { return { error => 'need init', ok => 0 } };
        local *Excel::CLI::_print_result = sub {
            my ($result) = @_;
            is( $result->{error}, 'need init', 'config error forwarded to print_result' );
            return 4;
        };
        is( Excel::CLI::main( action => 'status', argv => [] ), 4,
            'config error short-circuits action dispatch' );
    }

    my %handlers = (
        status           => '_status',
        open             => '_interactive_excel_action',
        new              => '_interactive_excel_action',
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
            my ($result) = @_;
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
};

done_testing;
