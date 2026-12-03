"""
Verschiebt alle E-Mails einer bestimmten Absender-Domäne in den Outlook-Ordner
"Gelöschte Elemente".

Voraussetzungen:
  - Windows + klassisches Outlook (Desktop-Version), das eingerichtet ist
  - pip install pywin32

Beispiele:
  python outlook_domain_cleanup.py beispiel.de --dry-run      # nur anzeigen, nichts verschieben
  python outlook_domain_cleanup.py beispiel.de                # Posteingang durchsuchen und verschieben
  python outlook_domain_cleanup.py beispiel.de --all-folders  # alle Ordner des Standardpostfachs
  python outlook_domain_cleanup.py beispiel.de --subdomains   # auch news.beispiel.de usw.

Durchführung: Öffne Windows powershell und tippe ein cd "Dateipfad der Datei"
Nutze eines Der Beispiele drüber und lasse das Skript laufen
"""

import argparse
import sys

import win32com.client

# Outlook-Konstanten
OL_FOLDER_DELETED_ITEMS = 3
OL_FOLDER_INBOX = 6
OL_FOLDER_DRAFTS = 16
OL_FOLDER_SENT_MAIL = 5
OL_MAIL_ITEM = 43  # OlObjectClass.olMail


def get_sender_smtp(item) -> str:
    """Gibt die SMTP-Adresse des Absenders zurück (löst Exchange-interne Adressen auf)."""
    try:
        if getattr(item, "SenderEmailType", "") == "EX":
            sender = item.Sender
            if sender is not None:
                exchange_user = sender.GetExchangeUser()
                if exchange_user is not None and exchange_user.PrimarySmtpAddress:
                    return exchange_user.PrimarySmtpAddress.lower()
        return (item.SenderEmailAddress or "").lower()
    except Exception:
        return ""


def domain_matches(address: str, domain: str, include_subdomains: bool) -> bool:
    if "@" not in address:
        return False
    # Vollständige Adresse angegeben (z. B. confluence@ista.atlassian.net): exakter Abgleich
    if "@" in domain:
        return address.strip() == domain
    sender_domain = address.rsplit("@", 1)[1].strip()
    if sender_domain == domain:
        return True
    return include_subdomains and sender_domain.endswith("." + domain)


def iter_folders(folder):
    """Durchläuft einen Ordner und alle Unterordner rekursiv."""
    yield folder
    for sub in folder.Folders:
        yield from iter_folders(sub)


def process_folder(folder, domain, include_subdomains, deleted_folder, dry_run) -> int:
    items = folder.Items
    count = 0

    # Rückwärts iterieren, weil sich die Liste beim Verschieben verändert
    for i in range(items.Count, 0, -1):
        try:
            item = items.Item(i)  # Item() ist 1-basiert (items[i] wäre 0-basiert)
            if item.Class != OL_MAIL_ITEM:
                continue

            address = get_sender_smtp(item)
            if not domain_matches(address, domain, include_subdomains):
                continue

            subject = (item.Subject or "(kein Betreff)")[:80]
            print(f"  [{folder.Name}] {address} | {subject}")

            if not dry_run:
                item.Move(deleted_folder)
            count += 1
        except Exception as exc:
            print(f"  Fehler bei Element {i} in '{folder.Name}': {exc}", file=sys.stderr)

    return count


def main():
    parser = argparse.ArgumentParser(
        description="Verschiebt Mails einer Absender-Domäne in 'Gelöschte Elemente'."
    )
    parser.add_argument("domain", help="Domäne (z. B. beispiel.de) oder vollständige "
                                       "Absenderadresse (z. B. info@beispiel.de)")
    parser.add_argument("--subdomains", action="store_true",
                        help="Auch Subdomains einbeziehen (z. B. news.beispiel.de)")
    parser.add_argument("--all-folders", action="store_true",
                        help="Alle Ordner des Standardpostfachs durchsuchen (nicht nur den Posteingang)")
    parser.add_argument("--dry-run", action="store_true",
                        help="Nur anzeigen, was verschoben würde")
    args = parser.parse_args()

    domain = args.domain.lower().lstrip("@").strip()

    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")

    deleted_folder = namespace.GetDefaultFolder(OL_FOLDER_DELETED_ITEMS)
    inbox = namespace.GetDefaultFolder(OL_FOLDER_INBOX)

    if args.all_folders:
        # Ausgenommen: Gelöschte Elemente, Entwürfe, Gesendete Elemente
        skip_ids = {
            deleted_folder.EntryID,
            namespace.GetDefaultFolder(OL_FOLDER_DRAFTS).EntryID,
            namespace.GetDefaultFolder(OL_FOLDER_SENT_MAIL).EntryID,
        }
        root = inbox.Parent  # Wurzel des Postfachs
        folders = [f for f in iter_folders(root)
                   if f.EntryID not in skip_ids and f.EntryID != root.EntryID]
    else:
        folders = list(iter_folders(inbox))

    target = domain if "@" in domain else f"@{domain}"
    print(f"{'[TESTLAUF] ' if args.dry_run else ''}Suche Mails von {target} "
          f"in {len(folders)} Ordner(n) ...\n")

    total = 0
    for folder in folders:
        try:
            total += process_folder(folder, domain, args.subdomains, deleted_folder, args.dry_run)
        except Exception as exc:
            print(f"Ordner '{folder.Name}' übersprungen: {exc}", file=sys.stderr)

    action = "würden verschoben" if args.dry_run else "verschoben"
    print(f"\nFertig: {total} Mail(s) {action}.")


if __name__ == "__main__":
    main()
