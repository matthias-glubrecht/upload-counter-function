# Managed Dependencies sind auf Flex Consumption (Linux) NICHT unterstuetzt
# ("Managed Dependencies is not supported in Linux Consumption on Legion").
# Deshalb werden die benoetigten Module stattdessen MIT dem App-Inhalt
# ausgeliefert: Ordner ./Modules wird per infra/restore-modules.ps1 (Save-Module)
# befuellt und ueber den automatisch gesetzten PSModulePath geladen.
#   -> Modul: PnP.PowerShell 3.* (einziges Laufzeit-Modul; ChangeToken-
#      Persistenz laeuft ueber ein Blob-Binding des Hosts, nicht ueber Az/AzTable).
# Daher hier bewusst KEINE Modulreferenzen (sonst scheitert der Worker-Start).
@{
}
