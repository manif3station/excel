requires 'perl', '5.38.0';

requires 'Capture::Tiny';
requires 'JSON::XS';
requires 'Text::CSV_PP';

on 'test' => sub {
    requires 'Devel::Cover';
    requires 'Test::More';
};
