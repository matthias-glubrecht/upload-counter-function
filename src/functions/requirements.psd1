# Managed Dependencies fuer die Function App.
# Versionen sind absichtlich auf eine Major-Version "gepinnt" (z.B. '3.*'),
# damit Bugfixes automatisch geladen werden, aber keine Breaking-Changes.

@{
    'PnP.PowerShell'  = '3.*'
    'Az.Accounts'     = '3.*'
    'Az.Storage'      = '7.*'
    'AzTable'         = '2.*'
}
