<?php
return [
    'mail' => [
        'host' => 'mail.agenturserver.de',
        'username' => 'p457677p20',
        'password' => 'iSulaqem*613g',
        'port' => 587,
        'encryption' => 'tls',
        'from' => 'info@sammyrichter.net',
        'from_name' => 'Schwundliste',
        'to' => 'sammy@sammyrichter.net',
        'subject_prefix' => 'Schwundlisten',
    ],
    // Absichern des Cron-Endpunkts: setze hier einen individuellen Secret-Token
    'cron_token' => 'schwund_secret_7b7f9f7a2c',
];
