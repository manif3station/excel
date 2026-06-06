use strict;
use warnings;

use Test::More;

ok( -f 'LICENSE', 'LICENSE exists' );

open my $fh, '<', 'LICENSE' or die $!;
local $/;
my $license = <$fh>;
close $fh;

like( $license, qr/MIT License/, 'MIT license title present' );
like( $license, qr/Permission is hereby granted, free of charge/,
    'MIT permission grant present' );

done_testing;
