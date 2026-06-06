package Excel::CLI;

use strict;
use warnings;

use Capture::Tiny qw(capture);
use Encode qw(encode);
use File::Path qw(make_path);
use FindBin qw($Bin);
use Getopt::Long qw(GetOptionsFromArray);
use JSON::XS qw(decode_json encode_json);
use MIME::Base64 qw(encode_base64);

our $VERSION = '0.03';

# main(%args)
# Dispatches one Excel skill action from the dotted dashboard command.
# Input: action name in "action" and argv array reference in "argv".
# Output: prints either a human summary or full JSON and returns an exit code.
sub main {
    my (%args) = @_;
    my $action = $args{action} || die "Missing action\n";
    my $argv   = $args{argv}   || [];
    die "argv must be an array reference\n" if ref($argv) ne 'ARRAY';
    my $format = _extract_output_format($argv);

    my $result;
    if ( $action eq 'init' ) {
        $result = _init_config($argv);
    }
    else {
        my $config = _load_runtime_config();
        return _print_result( $config, format => $format ) if !$config->{ok};

        if ( $action eq 'status' ) {
            $result = _status($config);
        }
        elsif ( $action eq 'open' ) {
            $result = _interactive_excel_action( $config, { action => 'open' } );
        }
        elsif ( $action eq 'new' ) {
            $result = _interactive_excel_action( $config, { action => 'new' } );
        }
        elsif ( $action eq 'set-cell' ) {
            $result = _set_cell( $config, $argv );
        }
        elsif ( $action eq 'get-cell' ) {
            $result = _get_cell( $config, $argv );
        }
        elsif ( $action eq 'save-as' ) {
            $result = _save_as( $config, $argv );
        }
        elsif ( $action eq 'close-workbook' ) {
            $result = _close_workbook( $config, $argv );
        }
        else {
            die "Unknown excel action: $action\n";
        }
    }

    return _print_result( $result, format => $format );
}

# _print_result($result, %args)
# Prints one canonical JSON payload or one human-readable summary and returns an exit code.
# Input: result hash reference and optional format override.
# Output: numeric process exit code.
sub _print_result {
    my ( $result, %args ) = @_;
    my $format = $args{format} || 'summary';
    my $output = $format eq 'json' ? _encode_json($result) : _summarize_result($result);
    if ( $result->{ok} ) {
        print $output;
        return 0;
    }

    print STDERR $output;
    return 1;
}

# _extract_output_format($argv)
# Removes the shared CLI output option from argv and returns the selected format.
# Input: argv array reference.
# Output: output format string.
sub _extract_output_format {
    my ($argv) = @_;
    my @filtered;
    my $format = 'summary';
    while (@{$argv}) {
        my $token = shift @{$argv};
        if ( $token eq '-o' ) {
            die "Usage: -o json\n" if !@{$argv};
            my $value = shift @{$argv};
            die "Unsupported output format: $value\n" if $value ne 'json';
            $format = 'json';
            next;
        }

        push @filtered, $token;
    }

    @{$argv} = @filtered;
    return $format;
}

# _encode_json($result)
# Returns canonical pretty JSON for one result payload.
# Input: result hash reference.
# Output: JSON string.
sub _encode_json {
    my ($result) = @_;
    return JSON::XS->new->canonical->pretty->encode($result);
}

# _summarize_result($result)
# Returns a human-readable summary for one result payload.
# Input: result hash reference.
# Output: formatted text string.
sub _summarize_result {
    my ($result) = @_;
    return _summarize_error($result) if !$result->{ok};

    my $action = $result->{action} || '';
    if ( $action eq 'init' ) {
        my @rows = (
            [ 'Status',      'Ready' ],
            [ 'Config Path', $result->{config_path} || '' ],
        );
        if ( $result->{removed_server} ) {
            push @rows, [ 'Removed Server', $result->{removed_server} ];
            push @rows, [ 'Remaining SSH Servers', join( ', ', @{ $result->{remaining_ssh_servers} || [] } ) || '(none)' ];
        }
        elsif ( $result->{config} ) {
            push @rows, [ 'Mode',         $result->{config}->{mode} || '' ];
            push @rows, [ 'Windows User', $result->{config}->{windows_user} || '' ];
            push @rows, [ 'SSH Server',   $result->{config}->{ssh_server} || '(none)' ];
            push @rows, [ 'Task Prefix',  $result->{config}->{task_prefix} || '' ];
            push @rows, [ 'Log Root',     $result->{config}->{log_root} || '' ];
        }
        return _render_named_table( 'Excel Init', \@rows );
    }

    if ( $action eq 'status' ) {
        my @rows = (
            [ 'Host',         $result->{host} || '' ],
            [ 'Mode',         $result->{mode} || '' ],
            [ 'Windows User', $result->{user} || '' ],
            [ 'Explorer PID', _value_or_na( $result->{explorer}->{Id} ) ],
            [ 'Explorer User', _value_or_na( $result->{explorer}->{UserName} ) ],
            [ 'Excel Processes', scalar @{ $result->{excel} || [] } ],
        );
        my $text = _render_named_table( 'Excel Status', \@rows );
        if ( @{ $result->{excel} || [] } ) {
            $text .= "\n";
            $text .= _render_grid(
                [ 'PID', 'User', 'Session', 'Title' ],
                [
                    map {
                        [
                            _value_or_na( $_->{Id} ),
                            _value_or_na( $_->{UserName} ),
                            _value_or_na( $_->{SessionId} ),
                            _value_or_na( $_->{MainWindowTitle} ),
                        ]
                    } @{ $result->{excel} }
                ]
            );
        }
        return $text;
    }

    if ( $action eq 'open' ) {
        return _render_named_table(
            'Excel Open',
            [
                [ 'Host',          _value_or_na( $result->{host} ) ],
                [ 'Visible',       _bool_text( $result->{visible} ) ],
                [ 'Open Workbooks', _value_or_na( $result->{workbooks} ) ],
            ]
        );
    }

    if ( $action eq 'new' ) {
        return _render_named_table(
            'Excel Workbook',
            [
                [ 'Action',          'Created' ],
                [ 'Workbook Count',  _value_or_na( $result->{workbook_count} ) ],
                [ 'Active Workbook', _value_or_na( $result->{active_workbook} ) ],
                [ 'Active Sheet',    _value_or_na( $result->{active_sheet} ) ],
            ]
        );
    }

    if ( $action eq 'set-cell' || $action eq 'get-cell' ) {
        my $title = $action eq 'set-cell' ? 'Excel Cells Written' : 'Excel Cells Read';
        my $verb  = $action eq 'set-cell' ? 'Updated' : 'Read';
        my $text = _render_named_table(
            $title,
            [
                [ 'Action',          $verb ],
                [ 'Active Workbook', _value_or_na( $result->{active_workbook} ) ],
                [ 'Active Sheet',    _value_or_na( $result->{active_sheet} ) ],
                [ 'Cell Count',      scalar @{ $result->{cells} || [] } ],
            ]
        );
        if ( @{ $result->{cells} || [] } ) {
            $text .= "\n";
            $text .= _render_grid(
                [ 'Cell', 'Value' ],
                [
                    map { [ _value_or_na( $_->{address} ), _value_or_na( $_->{value} ) ] }
                      @{ $result->{cells} }
                ]
            );
        }
        return $text;
    }

    if ( $action eq 'save-as' ) {
        return _render_named_table(
            'Excel Save',
            [
                [ 'Action',          'Saved' ],
                [ 'Active Workbook', _value_or_na( $result->{active_workbook} ) ],
                [ 'Saved Path',      _value_or_na( $result->{saved_path} ) ],
                [ 'Format',          _value_or_na( $result->{format} ) ],
            ]
        );
    }

    if ( $action eq 'close-workbook' ) {
        return _render_named_table(
            'Excel Close',
            [
                [ 'Action',            'Closed' ],
                [ 'Closed Workbook',   _value_or_na( $result->{closed_workbook} ) ],
                [ 'Remaining Workbooks', _value_or_na( $result->{workbook_count} ) ],
                [ 'Excel Visible',     _bool_text( $result->{excel_visible} ) ],
            ]
        );
    }

    return _render_named_table( 'Excel Result', [ [ 'Status', 'OK' ] ] );
}

# _summarize_error($result)
# Returns one human-readable error summary.
# Input: result hash reference.
# Output: formatted error text.
sub _summarize_error {
    my ($result) = @_;
    my @rows = ( [ 'Error', $result->{error} || 'Unknown error' ] );
    push @rows, [ 'Reminder',    $result->{reminder} ]    if defined $result->{reminder};
    push @rows, [ 'Config Path', $result->{config_path} ] if defined $result->{config_path};
    push @rows, [ 'Task',        $result->{task} ]        if defined $result->{task};
    push @rows, [ 'Stdout',      $result->{stdout} ]      if defined $result->{stdout} && $result->{stdout} ne '';
    push @rows, [ 'Stderr',      $result->{stderr} ]      if defined $result->{stderr} && $result->{stderr} ne '';
    return _render_named_table( 'Excel Error', \@rows );
}

# _render_named_table($title, $rows)
# Renders one two-column summary table with a title.
# Input: table title and array reference of [label, value] rows.
# Output: formatted text string ending with a newline.
sub _render_named_table {
    my ( $title, $rows ) = @_;
    return $title . "\n" . _render_grid( [ 'Field', 'Value' ], $rows );
}

# _render_grid($headers, $rows)
# Renders a plain-text grid table.
# Input: array reference of header strings and array reference of row array references.
# Output: formatted text string ending with a newline.
sub _render_grid {
    my ( $headers, $rows ) = @_;
    my @all_rows = ( $headers, @{$rows} );
    my @widths;
    for my $row (@all_rows) {
        for my $i ( 0 .. $#{$headers} ) {
            my $value = defined $row->[$i] ? $row->[$i] : q{};
            my $len = length $value;
            $widths[$i] = $len if !defined $widths[$i] || $len > $widths[$i];
        }
    }

    my $separator = join q{}, '+', map { q{-} x ( $_ + 2 ) . '+' } @widths;
    my @lines = ($separator);
    push @lines, _render_grid_row( $headers, \@widths );
    push @lines, $separator;
    push @lines, map { _render_grid_row( $_, \@widths ) } @{$rows};
    push @lines, $separator;
    return join( "\n", @lines ) . "\n";
}

# _render_grid_row($row, $widths)
# Renders one line of a plain-text grid table.
# Input: row array reference and widths array reference.
# Output: formatted row string.
sub _render_grid_row {
    my ( $row, $widths ) = @_;
    my @cells;
    for my $i ( 0 .. $#{$widths} ) {
        my $value = defined $row->[$i] ? $row->[$i] : q{};
        push @cells, sprintf( ' %-*s ', $widths->[$i], $value );
    }
    return '|' . join( '|', @cells ) . '|';
}

# _value_or_na($value)
# Normalizes undefined or empty values for human-readable summaries.
# Input: scalar value.
# Output: printable string.
sub _value_or_na {
    my ($value) = @_;
    return '(n/a)' if !defined $value || $value eq q{};
    return $value;
}

# _bool_text($value)
# Returns a simple yes/no text value for booleans.
# Input: scalar boolean-ish value.
# Output: printable string.
sub _bool_text {
    my ($value) = @_;
    return $value ? 'yes' : 'no';
}

# _init_config($argv)
# Creates or updates the user-owned Excel runtime config under ~/.excel/config.json.
# Input: argv array reference containing optional mode/config flags.
# Output: result hash reference with the saved config path and effective settings.
sub _init_config {
    my ($argv) = @_;
    my @argv = @{$argv};
    my $local = 0;
    my $ssh_server = '';
    my $windows_user = '';
    my $remove_ssh_server = '';
    my $log_root = 'C:\\Users\\Public';
    my $task_prefix = 'DashboardExcelSkill';
    GetOptionsFromArray(
        \@argv,
        'local'               => \$local,
        'ssh-server=s'        => \$ssh_server,
        'windows-user=s'      => \$windows_user,
        'remove-ssh-server=s' => \$remove_ssh_server,
        'log-root=s'          => \$log_root,
        'task-prefix=s'       => \$task_prefix,
    );

    my $config = _read_runtime_config_file();
    $config->{ssh_servers} ||= [];

    if ($remove_ssh_server) {
        my @kept = grep { $_ ne $remove_ssh_server } @{ $config->{ssh_servers} };
        $config->{ssh_servers} = \@kept;
        if ( ( $config->{ssh_server} || '' ) eq $remove_ssh_server ) {
            delete $config->{ssh_server};
            delete $config->{mode} if ( $config->{mode} || '' ) eq 'ssh';
        }
        _write_runtime_config($config);
        return {
            ok                    => 1,
            action                => 'init',
            config_path           => _runtime_config_path(),
            removed_server        => $remove_ssh_server,
            remaining_ssh_servers => $config->{ssh_servers},
        };
    }

    if ( !$local && !$ssh_server ) {
        my $answer = _prompt('Excel mode [remote/local]: ');
        if ( $answer =~ /\Alocal\z/i ) {
            $local = 1;
        }
        else {
            $ssh_server = _prompt('SSH server name: ');
        }
    }

    if ($local) {
        $config->{mode} = 'local';
        $config->{windows_user} = $windows_user || _default_local_windows_user();
        $config->{log_root} = $log_root;
        $config->{task_prefix} = $task_prefix;
        _write_runtime_config($config);
        return {
            ok          => 1,
            action      => 'init',
            config_path => _runtime_config_path(),
            config      => $config,
        };
    }

    die "Usage: dashboard excel.init --local | --ssh-server NAME [--windows-user USER]\n" if !$ssh_server;

    $config->{mode} = 'ssh';
    $config->{ssh_server} = $ssh_server;
    $config->{windows_user} = $windows_user || _default_windows_user_for_ssh_server($ssh_server) || _default_local_windows_user();
    $config->{log_root} = $log_root;
    $config->{task_prefix} = $task_prefix;
    my %seen = map { $_ => 1 } @{ $config->{ssh_servers} };
    push @{ $config->{ssh_servers} }, $ssh_server if !$seen{$ssh_server};
    _write_runtime_config($config);
    return {
        ok          => 1,
        action      => 'init',
        config_path => _runtime_config_path(),
        config      => $config,
    };
}

# _status($config)
# Queries the configured Windows target for the current Explorer and Excel session state.
# Input: config hash reference.
# Output: result hash reference with host details and Excel process visibility.
sub _status {
    my ($config) = @_;
    my $script = <<'POWERSHELL';
$ProgressPreference = 'SilentlyContinue'
$explorer = Get-Process explorer -IncludeUserName -ErrorAction SilentlyContinue | Select-Object -First 1 ProcessName,Id,UserName,SessionId
$excel = @(Get-Process EXCEL -IncludeUserName -ErrorAction SilentlyContinue | Select-Object ProcessName,Id,UserName,SessionId,MainWindowTitle)
$payload = [ordered]@{
  ok = $true
  explorer = $explorer
  excel = $excel
}
$payload | ConvertTo-Json -Depth 5 -Compress
POWERSHELL

    my $run = _run_powershell( $config, $script );
    return $run if !$run->{ok};

    my $data = eval { decode_json( $run->{stdout} ) };
    if ($@) {
        return {
            ok     => 0,
            error  => 'Unable to decode Excel status payload',
            stdout => $run->{stdout},
            stderr => $run->{stderr},
        };
    }

    return {
        ok   => 1,
        host => _target_host($config),
        mode => $config->{mode},
        user => $config->{windows_user},
        %{$data},
    };
}

# _set_cell($config, $argv)
# Parses one or more cell assignments and sends them to the interactive Excel session.
# Input: config hash reference and argv array reference.
# Output: result hash reference with echoed written values.
sub _set_cell {
    my ( $config, $argv ) = @_;
    my @argv = @{$argv};
    my $sheet;
    GetOptionsFromArray( \@argv, 'sheet=s' => \$sheet );
    my @cells = _parse_assignments(@argv);
    die "Usage: dashboard excel.set-cell [--sheet NAME] A1=Hello A2=World\n" if !@cells;

    return _interactive_excel_action(
        $config,
        {
            action => 'set-cell',
            sheet  => $sheet,
            cells  => \@cells,
        },
    );
}

# _get_cell($config, $argv)
# Parses requested cell addresses and reads them from the active sheet.
# Input: config hash reference and argv array reference.
# Output: result hash reference containing the requested cell values.
sub _get_cell {
    my ( $config, $argv ) = @_;
    my @argv = @{$argv};
    my $sheet;
    GetOptionsFromArray( \@argv, 'sheet=s' => \$sheet );
    die "Usage: dashboard excel.get-cell [--sheet NAME] A1 A2\n" if !@argv;

    return _interactive_excel_action(
        $config,
        {
            action    => 'get-cell',
            sheet     => $sheet,
            addresses => \@argv,
        },
    );
}

# _save_as($config, $argv)
# Saves the active workbook to one Windows path, choosing the Excel file format from the extension.
# Input: config hash reference and argv array reference.
# Output: result hash reference containing the saved path and workbook name.
sub _save_as {
    my ( $config, $argv ) = @_;
    my @argv = @{$argv};
    die "Usage: dashboard excel.save-as C:\\Users\\name\\Documents\\file.xls\n" if @argv != 1;

    return _interactive_excel_action(
        $config,
        {
            action => 'save-as',
            path   => $argv[0],
        },
    );
}

# _close_workbook($config, $argv)
# Closes the active workbook while leaving the Excel application running.
# Input: config hash reference and argv array reference.
# Output: result hash reference containing the closed workbook name and remaining count.
sub _close_workbook {
    my ( $config, $argv ) = @_;
    my @argv = @{$argv};
    die "Usage: dashboard excel.close-workbook\n" if @argv;

    return _interactive_excel_action(
        $config,
        {
            action => 'close-workbook',
        },
    );
}

# _interactive_excel_action($config, $payload)
# Runs one Excel action in the interactive Windows desktop session through a scheduled task bridge.
# Input: config hash reference and payload hash reference.
# Output: result hash reference returned by the remote Excel action.
sub _interactive_excel_action {
    my ( $config, $payload ) = @_;
    my $task_name = join '-',
      ( $config->{task_prefix} || 'DashboardExcelSkill' ),
      $payload->{action},
      time,
      int( rand(1000000) );
    my $log_path = $config->{log_root} . '\\' . $task_name . '.log';
    my $payload_b64 = encode_base64( encode_json($payload), q{} );

    my $inner = _interactive_inner_script( $payload_b64, $log_path );
    my $outer = _interactive_outer_script(
        task_name => $task_name,
        user      => $config->{windows_user},
        log_path  => $log_path,
        inner     => $inner,
    );

    my $run = _run_powershell( $config, $outer );
    return $run if !$run->{ok};

    my $result_line = _extract_result_line( $run->{stdout} );
    if ( !$result_line ) {
        return {
            ok     => 0,
            error  => 'Interactive Excel task did not return a RESULT line',
            stdout => $run->{stdout},
            stderr => $run->{stderr},
            task   => $task_name,
        };
    }

    my $decoded = eval { decode_json($result_line) };
    if ($@) {
        return {
            ok     => 0,
            error  => 'Unable to decode remote Excel RESULT payload',
            stdout => $run->{stdout},
            stderr => $run->{stderr},
            task   => $task_name,
        };
    }

    return $decoded;
}

# _interactive_inner_script($payload_b64, $log_path)
# Builds the PowerShell body that runs inside the interactive Windows session.
# Input: base64 JSON payload and remote log file path.
# Output: PowerShell script string.
sub _interactive_inner_script {
    my ( $payload_b64, $log_path ) = @_;
    my $quoted_payload = _ps_single_quote($payload_b64);
    my $quoted_log     = _ps_single_quote($log_path);

    my $script = <<'POWERSHELL';
$ProgressPreference = 'SilentlyContinue'
$logPath = __LOG_PATH__
try {
  $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(__PAYLOAD_B64__))
  $payload = $json | ConvertFrom-Json
  $excel = $null
  try { $excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch {}
  if (-not $excel) { $excel = New-Object -ComObject Excel.Application }
  $excel.Visible = $true

  if ($payload.action -eq 'open') {
    $result = [ordered]@{
      ok = $true
      action = 'open'
      host = $env:COMPUTERNAME
      visible = [bool]$excel.Visible
      workbooks = [int]$excel.Workbooks.Count
    }
  }
  elseif ($payload.action -eq 'new') {
    $wb = $excel.Workbooks.Add()
    $result = [ordered]@{
      ok = $true
      action = 'new'
      workbook_count = [int]$excel.Workbooks.Count
      active_workbook = $excel.ActiveWorkbook.Name
      active_sheet = $excel.ActiveSheet.Name
    }
  }
  elseif ($payload.action -eq 'set-cell') {
    $wb = $excel.ActiveWorkbook
    if (-not $wb) { $wb = $excel.Workbooks.Add() }
    $ws = $null
    if ($payload.sheet) { $ws = $wb.Worksheets.Item([string]$payload.sheet) }
    if (-not $ws) { $ws = $excel.ActiveSheet }
    if (-not $ws) { $ws = $wb.Worksheets.Item(1) }
    $written = @()
    foreach ($cell in $payload.cells) {
      $address = [string]$cell.address
      $value = [string]$cell.value
      $ws.Range($address).Value2 = $value
      $written += [ordered]@{
        address = $address
        value = [string]$ws.Range($address).Text
      }
    }
    $result = [ordered]@{
      ok = $true
      action = 'set-cell'
      active_workbook = $excel.ActiveWorkbook.Name
      active_sheet = $ws.Name
      cells = $written
    }
  }
  elseif ($payload.action -eq 'get-cell') {
    $wb = $excel.ActiveWorkbook
    if (-not $wb) { throw 'No active workbook' }
    $ws = $null
    if ($payload.sheet) { $ws = $wb.Worksheets.Item([string]$payload.sheet) }
    if (-not $ws) { $ws = $excel.ActiveSheet }
    if (-not $ws) { $ws = $wb.Worksheets.Item(1) }
    $values = @()
    foreach ($address in $payload.addresses) {
      $values += [ordered]@{
        address = [string]$address
        value = [string]$ws.Range([string]$address).Text
      }
    }
    $result = [ordered]@{
      ok = $true
      action = 'get-cell'
      active_workbook = $excel.ActiveWorkbook.Name
      active_sheet = $ws.Name
      cells = $values
    }
  }
  elseif ($payload.action -eq 'save-as') {
    $wb = $excel.ActiveWorkbook
    if (-not $wb) { throw 'No active workbook' }
    $path = [string]$payload.path
    $format = $null
    if ($path -match '\.xls$') {
      $format = 56
    }
    elseif ($path -match '\.xlsx$') {
      $format = 51
    }
    if (Test-Path $path) {
      Remove-Item -Path $path -Force
    }
    if ($format) {
      $wb.SaveAs($path, $format)
    }
    else {
      $wb.SaveAs($path)
    }
    $result = [ordered]@{
      ok = $true
      action = 'save-as'
      active_workbook = $excel.ActiveWorkbook.Name
      saved_path = $path
      format = $format
    }
  }
  elseif ($payload.action -eq 'close-workbook') {
    $wb = $excel.ActiveWorkbook
    if (-not $wb) { throw 'No active workbook' }
    $name = $wb.Name
    $wb.Close($false)
    $result = [ordered]@{
      ok = $true
      action = 'close-workbook'
      closed_workbook = $name
      workbook_count = [int]$excel.Workbooks.Count
      excel_visible = [bool]$excel.Visible
    }
  }
  else {
    throw ('Unsupported action: ' + [string]$payload.action)
  }
  Set-Content -Path $logPath -Value ('RESULT ' + ($result | ConvertTo-Json -Depth 6 -Compress)) -Encoding ASCII
}
catch {
  $result = [ordered]@{
    ok = $false
    error = $_.Exception.Message
  }
  Set-Content -Path $logPath -Value ('RESULT ' + ($result | ConvertTo-Json -Depth 6 -Compress)) -Encoding ASCII
  exit 1
}
POWERSHELL

    $script =~ s/__LOG_PATH__/$quoted_log/g;
    $script =~ s/__PAYLOAD_B64__/$quoted_payload/g;
    return $script;
}

# _interactive_outer_script(%args)
# Builds the PowerShell wrapper that registers and starts the interactive scheduled task.
# Input: task_name, user, log_path, and inner script string.
# Output: PowerShell script string.
sub _interactive_outer_script {
    my (%args) = @_;
    my $task_name = _ps_single_quote( $args{task_name} );
    my $user      = _ps_single_quote( $args{user} );
    my $log_path  = _ps_single_quote( $args{log_path} );
    my $inner     = _ps_here_string( $args{inner} );

    return <<"POWERSHELL";
\$ProgressPreference = 'SilentlyContinue'
\$taskName = $task_name
\$logPath = $log_path
\$code = $inner
\$bytes = [Text.Encoding]::Unicode.GetBytes(\$code)
\$enc = [Convert]::ToBase64String(\$bytes)
\$arg = '-NoProfile -NonInteractive -EncodedCommand ' + \$enc
\$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument \$arg
\$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive
\$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
try {
  Remove-Item -Path \$logPath -Force -ErrorAction SilentlyContinue
  Register-ScheduledTask -TaskName \$taskName -Action \$action -Principal \$principal -Settings \$settings -Force | Out-Null
  Start-ScheduledTask -TaskName \$taskName
  for (\$i = 0; \$i -lt 20; \$i++) {
    Start-Sleep -Seconds 1
    if (Test-Path \$logPath) {
      \$content = Get-Content -Path \$logPath -ErrorAction SilentlyContinue
      if (\$content -match '^RESULT ') {
        Write-Output \$content
        break
      }
    }
  }
  if (-not (Test-Path \$logPath)) {
    throw 'Interactive Excel task did not create a log file'
  }
}
finally {
  Unregister-ScheduledTask -TaskName \$taskName -Confirm:\$false -ErrorAction SilentlyContinue | Out-Null
}
POWERSHELL
}

# _run_powershell($config, $script)
# Executes one PowerShell script either locally or over SSH according to the runtime config.
# Input: config hash reference and PowerShell script string.
# Output: hash reference with ok/stdout/stderr or ok/error metadata.
sub _run_powershell {
    my ( $config, $script ) = @_;
    return _run_local_powershell($script) if ( $config->{mode} || '' ) eq 'local';
    return _run_remote_powershell( $config->{ssh_server}, $script );
}

# _run_local_powershell($script)
# Executes one PowerShell script on the current machine.
# Input: PowerShell script string.
# Output: hash reference with ok/stdout/stderr or ok/error metadata.
sub _run_local_powershell {
    my ($script) = @_;
    $script .= "\nexit\n" if $script !~ /\bexit\b\s*\z/s;
    my $encoded = encode_base64( encode( 'UTF-16LE', $script ), q{} );
    my @command = ( 'powershell', '-NoProfile', '-NonInteractive', '-EncodedCommand', $encoded );

    my ( $stdout, $stderr ) = capture {
        system(@command);
    };
    my $exit_code = $? >> 8;

    return {
        ok        => 0,
        error     => 'Local PowerShell command failed',
        exit_code => $exit_code,
        stdout    => $stdout,
        stderr    => $stderr,
    } if $exit_code != 0;

    return {
        ok        => 1,
        exit_code => 0,
        stdout    => $stdout,
        stderr    => $stderr,
    };
}

# _run_remote_powershell($ssh_server, $script)
# Executes one PowerShell script over SSH against the configured Windows host.
# Input: SSH server name and PowerShell script string.
# Output: hash reference with ok/stdout/stderr or ok/error metadata.
sub _run_remote_powershell {
    my ( $ssh_server, $script ) = @_;
    $script .= "\nexit\n" if $script !~ /\bexit\b\s*\z/s;
    my $encoded = encode_base64( encode( 'UTF-16LE', $script ), q{} );
    my $remote_command = "powershell -NoProfile -NonInteractive -EncodedCommand $encoded";
    my $command = 'ssh -n ' . $ssh_server . ' ' . _shell_single_quote($remote_command);

    my ( $stdout, $stderr ) = capture {
        system($command);
    };
    my $exit_code = $? >> 8;

    return {
        ok        => 0,
        error     => 'Remote PowerShell command failed',
        exit_code => $exit_code,
        stdout    => $stdout,
        stderr    => $stderr,
    } if $exit_code != 0;

    return {
        ok        => 1,
        exit_code => 0,
        stdout    => $stdout,
        stderr    => $stderr,
    };
}

# _parse_assignments(@argv)
# Normalizes CLI cell assignments from A1=value or A1 value pairs.
# Input: raw argv list after option parsing.
# Output: list of hash references with address and value keys.
sub _parse_assignments {
    my (@argv) = @_;
    my @cells;
    while (@argv) {
        my $token = shift @argv;
        if ( $token =~ /\A([^=]+)=(.*)\z/s ) {
            push @cells, { address => $1, value => $2 };
            next;
        }

        die "Missing value for cell $token\n" if !@argv;
        push @cells, { address => $token, value => shift @argv };
    }
    return @cells;
}

# _load_runtime_config()
# Loads the user-owned Excel runtime config or returns a reminder payload when it is missing.
# Input: none.
# Output: config hash reference on success or result-style error hash when config is absent.
sub _load_runtime_config {
    my $config_path = _runtime_config_path();
    if ( !-f $config_path ) {
        return {
            ok          => 0,
            error       => 'Excel is not configured yet',
            reminder    => 'Run dashboard excel.init --local or dashboard excel.init --ssh-server <server-name>',
            config_path => $config_path,
        };
    }

    my $config = _read_runtime_config_file();
    return {
        ok          => 0,
        error       => 'Excel config is incomplete',
        reminder    => 'Run dashboard excel.init --local or dashboard excel.init --ssh-server <server-name>',
        config_path => $config_path,
    } if !( $config->{mode} || '' );

    $config->{ok} = 1;
    $config->{config_path} = $config_path;
    return $config;
}

# _read_runtime_config_file()
# Reads ~/.excel/config.json when it exists and returns one hash reference.
# Input: none.
# Output: decoded config hash reference or an empty hash reference.
sub _read_runtime_config_file {
    my $config_path = _runtime_config_path();
    return {} if !-f $config_path;

    open my $fh, '<', $config_path or die "Unable to read $config_path: $!";
    local $/;
    my $raw = <$fh>;
    close $fh;
    return decode_json($raw);
}

# _write_runtime_config($config)
# Persists the user-owned Excel config under ~/.excel/config.json, creating the folder first.
# Input: config hash reference.
# Output: none.
sub _write_runtime_config {
    my ($config) = @_;
    my $dir = _runtime_config_dir();
    make_path($dir) if !-d $dir;
    my $config_path = _runtime_config_path();
    open my $fh, '>', $config_path or die "Unable to write $config_path: $!";
    print {$fh} JSON::XS->new->canonical->pretty->encode($config);
    close $fh;
}

# _runtime_config_dir()
# Resolves the user-owned Excel config directory under HOME.
# Input: none.
# Output: absolute directory path string.
sub _runtime_config_dir {
    my $home = $ENV{HOME} || die "HOME is not set\n";
    return "$home/.excel";
}

# _runtime_config_path()
# Resolves the user-owned Excel config file path.
# Input: none.
# Output: absolute file path string.
sub _runtime_config_path {
    return _runtime_config_dir() . '/config.json';
}

# _prompt($message)
# Prompts the user for one short answer during dashboard excel.init interactive setup.
# Input: prompt text string.
# Output: trimmed answer string.
sub _prompt {
    my ($message) = @_;
    print $message;
    my $answer = <STDIN>;
    defined $answer or die "Interactive input aborted\n";
    chomp $answer;
    return $answer;
}

# _default_windows_user_for_ssh_server($server)
# Derives the configured SSH username for one server from ssh -G output when possible.
# Input: SSH host alias or hostname.
# Output: username string or empty string.
sub _default_windows_user_for_ssh_server {
    my ($server) = @_;
    my ( $stdout, $stderr ) = capture {
        system( 'ssh', '-G', $server );
    };
    return '' if ( $? >> 8 ) != 0;
    for my $line ( split /\r?\n/, $stdout ) {
        next if $line !~ /\Auser\s+(.+)\z/;
        return $1;
    }
    return '';
}

# _default_local_windows_user()
# Returns a reasonable default interactive Windows username when the user does not pass one.
# Input: none.
# Output: username string.
sub _default_local_windows_user {
    return $ENV{USERNAME} || $ENV{USER} || 'user';
}

# _target_host($config)
# Returns the visible target host string for status and result payloads.
# Input: config hash reference.
# Output: host string.
sub _target_host {
    my ($config) = @_;
    return 'localhost' if ( $config->{mode} || '' ) eq 'local';
    return $config->{ssh_server} || '';
}

# _extract_result_line($stdout)
# Pulls the JSON payload after the RESULT marker from remote task output.
# Input: full stdout string from the PowerShell command.
# Output: JSON string or undef.
sub _extract_result_line {
    my ($stdout) = @_;
    for my $line ( split /\r?\n/, $stdout ) {
        next if $line !~ /\ARESULT\s+(.*)\z/;
        return $1;
    }
    return;
}

# _ps_single_quote($value)
# Quotes one string for safe single-quoted PowerShell interpolation.
# Input: plain scalar string.
# Output: PowerShell single-quoted literal.
sub _ps_single_quote {
    my ($value) = @_;
    $value =~ s/'/''/g;
    return "'$value'";
}

# _ps_here_string($value)
# Quotes multi-line content as a PowerShell single-quoted here-string.
# Input: plain scalar string.
# Output: PowerShell here-string literal.
sub _ps_here_string {
    my ($value) = @_;
    return "\@'\n$value\n'@";
}

# _shell_single_quote($value)
# Quotes one string for safe single-quoted local shell interpolation.
# Input: plain scalar string.
# Output: POSIX-shell single-quoted literal.
sub _shell_single_quote {
    my ($value) = @_;
    $value =~ s/'/'"'"'/g;
    return "'$value'";
}

1;
