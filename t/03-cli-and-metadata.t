use strict;
use warnings;

use File::Temp qw(tempdir);
use Capture::Tiny qw(capture);
use JSON::XS qw(decode_json);
use Test::More;

my @cli = qw(
  activate-workbook
  close-workbook
  export-csv
  find
  get-cell
  import-csv
  init
  list-sheets
  list-workbooks
  new
  open
  range-get
  range-set
  save-as
  set-cell
  status
);

subtest 'cli wrappers compile' => sub {
    for my $script (@cli) {
        my $path = "cli/$script";
        ok( -f $path, "$path exists" );
        my $rc = system( $^X, '-c', $path );
        is( $rc >> 8, 0, "$path syntax ok" );
    }
};

subtest 'config metadata declares the skill name' => sub {
    open my $fh, '<', 'config/config.json' or die $!;
    local $/;
    my $raw = <$fh>;
    close $fh;
    my $config = decode_json($raw);
    is( $config->{skill_name}, 'excel', 'skill name matches repo' );
};

subtest 'init cli works from an installed-style path' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    my ( $stdout, $stderr, $rc );
    ( $stdout, $stderr ) = capture {
        $rc = system( $^X, 'cli/init', '--local', '--windows-user', 'excel-user' );
    };
    is( $rc >> 8, 0, 'init cli exits successfully' );
    like( $stdout, qr/Excel Init/, 'default init cli prints summary title' );
    like( $stdout, qr/excel-user/, 'default init cli prints windows user summary' );
    is( $stderr, q{}, 'default init cli has no stderr' );

    open my $fh, '<', "$home/.excel/config.json" or die $!;
    local $/;
    my $raw = <$fh>;
    close $fh;
    my $saved = decode_json($raw);
    is( $saved->{mode}, 'local', 'installed-style init stored local mode' );
    is( $saved->{windows_user}, 'excel-user', 'installed-style init stored user' );
};

subtest 'json cli mode returns the full payload' => sub {
    my $home = tempdir( CLEANUP => 1 );
    local $ENV{HOME} = $home;

    my ( $stdout, $stderr, $rc );
    ( $stdout, $stderr ) = capture {
        $rc = system( $^X, 'cli/init', '--local', '--windows-user', 'excel-user', '-o', 'json' );
    };
    is( $rc >> 8, 0, 'json init cli exits successfully' );
    like( $stdout, qr/"action"\s*:\s*"init"/, 'json init cli returns json payload' );
    like( $stdout, qr/"windows_user"\s*:\s*"excel-user"/, 'json init cli returns full config payload' );
    is( $stderr, q{}, 'json init cli has no stderr' );
};

subtest 'version metadata exists' => sub {
    open my $fh, '<', '.env' or die $!;
    local $/;
    my $env = <$fh>;
    close $fh;
    like( $env, qr/^VERSION=0\.04$/m, '.env stores version metadata' );
};

done_testing;
