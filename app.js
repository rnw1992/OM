/* Mijn opvolging – Outlook-add-in
 * Statussen (jouw Outlook-categorieën), een vaste opmerking per mail, deadlines, logboek en één overzicht.
 * Alle gegevens blijven op deze pc (localStorage van de add-in); niets gaat naar een server.
 */
'use strict';
(function () {

  /* ------------------------------------------------------------------ */
  /* Instellingen                                                        */
  /* ------------------------------------------------------------------ */
  const STORE_KEY = 'mijnOpvolging.v1';
  const SNAP_KEY = 'mijnOpvolging.snapshots';
  const TAB_KEY = 'mijnOpvolging.tab';
  const COLOR_KEY = 'mijnOpvolging.catColors';
  const PROP_KEY = 'moKey';
  const THEME_KEY = 'mijnOpvolging.theme';
  const AUTO_DL_KEY = 'mijnOpvolging.autoDeadline';   /* standaard deadline per status (standaard uit) */
  const VERSION = '1.40.2';
  const CHUNK = 24000;
  const DATA_VERSION = 3;
  const MAX_AUTO_SNAPS = 7;
  const MAX_MANUAL_SNAPS = 3;
  const BACKUP_REMIND_DAYS = 7;

  /* Statussen = jouw Outlook-categorieën. Kleur alleen gebruikt als de categorie nog niet bestaat. */
  /* Standaardlijst; je eigen lijst staat in Store.data.statuses (aan te passen via Statussen beheren). */
  const DEFAULT_STATUSES = [
    { key: 'actie',       label: 'Actie',             cat: 'Actie',             color: 'Preset0', days: 3 },
    { key: 'gedelegeerd', label: 'Gedelegeerd',       cat: 'Gedelegeerd',       color: 'Preset7', days: 3, waits: true, delegate: true },
    { key: 'antwoord',    label: 'Antwoord verwacht', cat: 'Antwoord verwacht', color: 'Preset1', days: 3, waits: true },
    { key: 'done',        label: 'Afgerond',          cat: 'Afgerond',          color: 'Preset4', days: 0, fixed: true },
  ];
  let STATUS = {};            // sleutel → status (zonder 'done')
  let DONE = DEFAULT_STATUSES.find(st => st.key === 'done');
  const S = k => STATUS[k] || { key: k, label: k, cat: k, color: 'Preset12', days: 0 };
  function rebuildStatus() {
    const list = (Store.data && Store.data.statuses) || DEFAULT_STATUSES;
    STATUS = {}; for (const st of list) { if (st.key === 'done') DONE = st; else STATUS[st.key] = st; }
  }
  const pickDefault = k => (STATUS[k] && !STATUS[k].hidden ? k : (visibleStatuses()[0] || Object.values(STATUS)[0] || { key: k }).key);
  const autoDeadline = () => lsGet(AUTO_DL_KEY, false) === true;
  const defaultDeadline = k => (autoDeadline() && S(k).days ? addWorkdays(S(k).days) : null);
  const visibleStatuses = cur => Object.values(STATUS).filter(st => !st.hidden || st.key === cur);
  const LEGACY_CATS = { 'Wacht op info': 'antwoord', '⏳ Wacht op antwoord': 'antwoord', '📥 Zelf doen': 'actie', '📝 Opmerking': 'actie' };
  const TYPE_MIGRATE = { opmerking: 'actie', wachtinfo: 'antwoord', wacht: 'antwoord', zelf: 'actie', notitie: 'actie' };
  /* Outlook-categoriekleuren Preset0 … Preset24 */
  const PRESET_HEX = ['#e74856', '#f7630c', '#b4693d', '#f2c811', '#13a10e', '#00b7c3', '#8a8a3a', '#2f80ed', '#8764b8', '#c30052',
    '#69797e', '#4a5459', '#a0a0a0', '#6e6e6e', '#3b3a39', '#a4262c', '#ca5010', '#7a4f2a', '#c19c00', '#107c10',
    '#006666', '#5c5c1f', '#004e8c', '#5c2e91', '#8e0038'];

  const BUCKETS = [
    ['binnen', 'Antwoord binnen', 'var(--orange)'],
    ['telaat', 'Te laat', 'var(--red)'],
    ['vandaag', 'Vandaag', 'var(--orange)'],
    ['week', 'Komende 7 dagen', 'var(--green)'],
    ['later', 'Later', 'var(--green)'],
    ['geen', 'Zonder deadline', 'var(--t4)'],
    ['afgerond', 'Afgerond', 'var(--t4)'],
  ];
  const QUICK = [['Morgen', () => addDays(1)], ['3 werkdagen', () => addWorkdays(3)], ['1 week', () => addDays(7)], ['2 weken', () => addDays(14)]];

  /* Engelse vertalingen; sleutel = Nederlandse tekst, {x} = invulwaarde */
  const EN = {
    'Deze mail': 'This email', 'Overzicht': 'Overview', 'Opvolgen': 'Follow up', 'Mijn opvolging — overzicht': 'My follow-up — overview',
    'Weet je het zeker? {n} mails uit je overzicht verwijderen.': 'Are you sure? Remove {n} emails from your overview.', 'Opmerking, deadline en logboek gaan weg en de statuscategorie gaat van de mail af. De mails zelf blijven gewoon in Outlook staan.': 'Note, deadline and log are removed and the status category is taken off. The emails themselves stay in Outlook.', '{n} verwijderd uit je overzicht': '{n} removed from your overview', 'Alleen mails met een opmerking': 'Only emails with a note', 'open': 'open', 'te laat': 'overdue', 'wacht op antwoord': 'awaiting reply', 'Verzonden': 'Sent', 'Alles': 'All', 'Alle': 'All', 'Geen': 'None', '3 werkdg': '3 workdays', 'over {n} dg': 'in {n} d', '{n} dg te laat': '{n} d overdue', '{n} dg': '{n} d', 'over {n} dag': 'in {n} day', 'over {n} dagen': 'in {n} days', '{n} dag te laat': '{n} day overdue', '{n} dagen te laat': '{n} days overdue', 'afgerond': 'done', 'Logboek': 'Log', 'Alles tonen': 'Show all', 'Inklappen': 'Collapse', '{n} opmerking': '{n} note', '{n} opmerkingen': '{n} notes', 'Opgeslagen': 'Saved', 'wordt automatisch bewaard': 'saved automatically', 'Opmerking toevoegen…': 'Add a note…', 'klik om uit te klappen': 'click to expand', 'Open in Outlook': 'Open in Outlook', '+1 dag': '+1 day', '+1 week': '+1 week', 'Laatste back-up: nooit': 'Last backup: never', 'Back-up maken': 'Make backup', 'Zoeken…': 'Search…', 'Zoeken in onderwerp, afzender…': 'Search subject, sender…', 'Geef een status — de mail komt direct in je overzicht.': 'Pick a status — the email goes straight into your overview.', 'Deadline, opmerking en "aan wie" vul je daarna in.': 'Deadline, note and "to whom" can be filled in afterwards.', 'Opgeslagen — je kunt verzenden': 'Saved — you can send', 'alleen voor jou': 'only for you', 'Opgeslagen — vorige opmerking staat in het logboek': 'Saved — previous note is in the log', 'Van': 'From', 'Aan': 'To', 'verstuurd': 'sent', 'ontvangen': 'received', 'Verzonden items': 'Sent Items',
    'Open': 'Open', 'Te laat': 'Overdue', 'Afgerond': 'Done', 'Vandaag': 'Today', 'Komende 7 dagen': 'Next 7 days', 'Later': 'Later', 'Zonder deadline': 'No deadline',
    'Morgen': 'Tomorrow', '3 werkdagen': '3 working days', '1 week': '1 week', '2 weken': '2 weeks', 'Geen': 'None',
    'Status': 'Status', 'Deadline': 'Deadline', 'Opmerking': 'Note', 'Opslaan': 'Save', 'Bijwerken': 'Update', 'Annuleren': 'Cancel', 'OK': 'OK', 'Bevestigen': 'Confirm',
    'Verwijderen': 'Delete', 'Bewerken': 'Edit', 'Klaar': 'Done', 'Heropenen': 'Reopen', 'Open mail': 'Open email', 'Meer acties': 'More actions', 'Meer': 'More',
    'Zoeken': 'Search', 'Alle statussen': 'All statuses', 'Filter op status': 'Filter by status', 'Groot venster': 'Large window', 'Open in groot venster': 'Open in large window',
    'Back-up en herstel': 'Backup and restore', 'Statussen beheren': 'Manage statuses', 'Instellingen': 'Settings', 'Terug naar overzicht': 'Back to overview', 'Terug': 'Back',
    'Logboek': 'Log', 'Alles tonen': 'Show all', 'Alleen opmerkingen ({n})': 'Notes only ({n})', 'Nog geen eerdere opmerkingen.': 'No earlier notes yet.', 'Het logboek is nog leeg.': 'The log is still empty.',
    ' · opmerking': ' · note', ' · bewerkt': ' · edited', ' · bewerken': ' · editing',
    'Deze eerdere opmerking uit het logboek verwijderen?': 'Delete this earlier note from the log?',
    'Verwijderen uit overzicht': 'Remove from overview', 'Tip: kies liever Afgerond als je het logboek wilt bewaren.': 'Tip: choose Done instead if you want to keep the log.',
    '"{s}" helemaal uit je overzicht verwijderen, inclusief opmerking en logboek?': 'Remove "{s}" from your overview completely, including note and log?',
    'Schrijf hier je opmerking…': 'Write your note here…', 'Schrijf een opmerking…': 'Write a note…', 'bijgewerkt {t}': 'updated {t}',
    'Bij bijwerken gaat de vorige opmerking naar het logboek.': 'When you update, the previous note moves to the log.', 'Ctrl+Enter om snel op te slaan.': 'Ctrl+Enter to save quickly.',
    'Bijgewerkt — vorige opmerking staat in het logboek': 'Updated — previous note moved to the log', 'Opgeslagen': 'Saved',
    'Gedelegeerd aan': 'Delegated to', 'Naam van de collega': "Colleague's name",
    'Aan': 'To', 'Van': 'From', 'aan': 'to', 'van': 'from', 'Verstuurd': 'Sent', 'Ontvangen': 'Received', ' · gedelegeerd aan {n}': ' · delegated to {n}', 'antwoord ontvangen': 'reply received',
    'Opvolgen na verzenden': 'Follow up after sending', 'Opmerking (alleen voor jou)': 'Note (only for you)', 'Bijvoorbeeld: offerte nodig vóór vrijdag': 'For example: need the quote before Friday',
    'De opmerking wordt niet meegestuurd. Na verzenden staat deze mail in je overzicht.': 'The note is not sent. After sending, this email appears in your overview.',
    'Deze mail wordt niet opgevolgd.': 'This email will not be followed up.', 'Eerder in dit gesprek': 'Earlier in this conversation', 'Geen mail gevonden.': 'No email found.',
    'Niet meer opvolgen?': 'Stop following up?', 'Niet opvolgen': "Don't follow up", 'Deze mail verdwijnt uit je overzicht, inclusief opmerking en logboek.': 'This email will be removed from your overview, including note and log.',
    '{s}{d}. Na verzenden staat deze mail in je overzicht.': '{s}{d}. After sending, this email appears in your overview.', ' — deadline {d}': ' — deadline {d}',
    'Selecteer een mail om een status, opmerking of deadline toe te voegen.': 'Select an email to add a status, note or deadline.',
    'Dit is het antwoord waarop je wachtte': 'This is the reply you were waiting for',
    '{s} sinds {t}{d}. Klaar? Klik op Afgerond.': '{s} since {t}{d}. Finished? Click Done.', ' · deadline {d}': ' · deadline {d}',
    'Nog niet in je overzicht. ': 'Not in your overview yet. ', 'Deze mail heeft al de categorie "{c}".': 'This email already has the category "{c}".', 'Kies een status en klik op Opslaan.': 'Choose a status and click Save.',
    'In je overzicht gezet': 'Added to your overview',
    'Niets gevonden.': 'Nothing found.', 'Je overzicht is nog leeg.': 'Your overview is still empty.', 'Open een mail, kies een status en klik op Opslaan.': 'Open an email, choose a status and click Save.',
    'Laatste back-up: {t}': 'Last backup: {t}', 'Nog geen back-up gemaakt': 'No backup made yet', 'Back-up maken': 'Make backup', 'Kies links een mail.': 'Choose an email on the left.',
    'Gegevens ophalen uit het paneel…': 'Loading data from the pane…', 'Het grote venster kon je gegevens niet ophalen.': 'The large window could not load your data.', 'Sluit dit venster en gebruik het overzicht in het paneel.': 'Close this window and use the overview in the pane.',
    'Deze Outlook-versie kan het grote venster niet vullen. Gebruik het overzicht in het paneel.': 'This version of Outlook cannot fill the large window. Use the overview in the pane.',
    'Kon het grote venster niet openen.': 'Could not open the large window.', 'Deze mail is nog niet gekoppeld. Open hem één keer vanuit Outlook.': 'This email is not linked yet. Open it once from Outlook.',
    'Kon de mail niet openen. Is hij verplaatst of verwijderd?': 'Could not open the email. Has it been moved or deleted?',
    'Opslaan mislukt: de opslag is vol. Maak een back-up en verwijder oude afgeronde items.': 'Saving failed: storage is full. Make a backup and remove old completed items.',
    /* dagenteller */
    '{n} dag': '{n} day', '{n} dagen': '{n} days', 'nog {n} dag': '{n} day left', 'nog {n} dagen': '{n} days left', 'deadline is vandaag': 'deadline is today',
    '{n} dag over de deadline': '{n} day past the deadline', '{n} dagen over de deadline': '{n} days past the deadline',
    'geen deadline': 'no deadline', 'vandaag': 'today', 'morgen': 'tomorrow', '{d} · {n} dag te laat': '{d} · {n} day overdue', '{d} · {n} dagen te laat': '{d} · {n} days overdue',
    'vandaag · {t}': 'today · {t}', 'gisteren · {t}': 'yesterday · {t}', 'Kies een datum': 'Pick a date', 'Vorige maand': 'Previous month', 'Volgende maand': 'Next month', 'Geen deadline': 'No deadline', 'Weeknummer': 'Week number', '{d}, week {w}': '{d}, week {w}',
    /* back-up */
    'Back-up downloaden': 'Download backup', 'Kopiëren': 'Copy', 'Laatste back-up: ': 'Last backup: ', 'nog nooit': 'never',
    '{a} mails · {b} open · {c} opmerkingen · {k} kB': '{a} emails · {b} open · {c} notes · {k} kB',
    'Back-up gedownload. Bewaar hem in je OneDrive-map.': 'Backup downloaded. Keep it in your OneDrive folder.', 'Downloaden lukt niet. Gebruik "Kopiëren".': 'Download is not possible. Use "Copy".',
    'Back-up gekopieerd. Plak hem in een mail aan jezelf of in een document.': 'Backup copied. Paste it into an email to yourself or into a document.', 'Kopiëren lukt niet in deze versie van Outlook.': 'Copying is not possible in this version of Outlook.',
    'Tip: bewaar het bestand in je OneDrive-map, dan staat het automatisch veilig in de cloud. Lukt downloaden niet, kies dan "Kopiëren" en plak de tekst in een mail aan jezelf.': 'Tip: keep the file in your OneDrive folder so it is safely stored in the cloud. If downloading does not work, choose "Copy" and paste the text into an email to yourself.',
    'Herstellen': 'Restore', 'Back-upbestand kiezen…': 'Choose backup file…', 'Of plak hier de tekst van een back-up…': 'Or paste the text of a backup here…', 'Controleren': 'Check',
    'Je ziet eerst wat er in de back-up staat. Pas daarna kies je Vervangen of Samenvoegen.': 'You first see what is in the backup. Then you choose Replace or Merge.',
    'Automatische momentopnamen': 'Automatic snapshots',
    'Elke dag bewaart de add-in automatisch een kopie (laatste 7 dagen), en vlak voor elk herstel of elke update. Hiermee draai je een vergissing terug. Let op: deze kopieën staan op deze pc; maak voor een nieuwe pc een back-up hierboven.': 'Every day the add-in automatically keeps a copy (last 7 days), and just before every restore or update. Use these to undo a mistake. Note: these copies are stored on this PC; for a new PC, make a backup above.',
    '{a} mails · {c} opmerkingen': '{a} emails · {c} notes', 'Terugzetten…': 'Restore…', 'Nog geen momentopnamen. De eerste wordt morgen gemaakt.': 'No snapshots yet. The first one is made tomorrow.',
    'Downloaden lukt niet in deze versie van Outlook.': 'Downloading is not possible in this version of Outlook.',
    'In de back-up: ': 'In the backup: ', '{a} mails, {b} open, {c} opmerkingen': '{a} emails, {b} open, {c} notes', 'Bron: {s}': 'Source: {s}', 'Nu in je overzicht: ': 'Now in your overview: ', '{a} mails, {c} opmerkingen': '{a} emails, {c} notes',
    'Vervangen': 'Replace', ': je huidige gegevens worden vervangen door de back-up. ': ': your current data is replaced by the backup. ', 'Samenvoegen': 'Merge',
    ': wat ontbreekt wordt aangevuld, niets wordt verwijderd. In beide gevallen wordt eerst automatisch een momentopname gemaakt, zodat je dit kunt terugdraaien.': ': missing items are added, nothing is deleted. In both cases a snapshot is made first, so you can undo this.',
    'Back-up terugzetten': 'Restore backup', 'Je huidige gegevens worden vervangen door deze back-up. Er wordt eerst automatisch een momentopname gemaakt.': 'Your current data will be replaced by this backup. A snapshot is made first.',
    'Hersteld': 'Restored', 'Samengevoegd ✓': 'Merged ✓', 'geplakte tekst': 'pasted text', '{s} (gemaakt {t})': '{s} (made {t})', 'momentopname van {t}': 'snapshot of {t}',
    'Dit is geen geldig back-upbestand (geen JSON).': 'This is not a valid backup file (not JSON).', 'Dit bestand is geen back-up van Mijn opvolging.': 'This file is not a My follow-up backup.',
    'Automatisch (dagelijks)': 'Automatic (daily)', 'Voor herstel': 'Before restore', 'Voor samenvoegen': 'Before merge', 'Voor update naar nieuwe statussen': 'Before update to new statuses',
    /* statussen */
    'Een nieuwe naam of categorie geldt meteen voor alle mails met die status. De categorie op de mail zelf wordt bijgewerkt zodra je de mail opent met het paneel.': 'A new name or category applies immediately to all emails with that status. The category on the email itself is updated when you open the email with the pane.',
    '+ Status toevoegen': '+ Add status', 'Afgerond (vast, kan niet verborgen of verwijderd worden):': 'Done (fixed, cannot be hidden or deleted):', 'Nieuwe status': 'New status',
    'Status toegevoegd — geef hem een naam': 'Status added — give it a name', 'Naam': 'Name', 'Outlook-categorie': 'Outlook category', 'Standaard deadline': 'Default deadline',
    'Wacht op reactie (antwoord herkennen)': 'Waiting for response (detect reply)', 'Veld "aan wie"': '"Delegated to" field', 'Omhoog': 'Move up', 'Omlaag': 'Move down',
    'Verbergen': 'Hide', 'Weer tonen': 'Show again', 'Verborgen — bestaande mails houden deze status': 'Hidden — existing emails keep this status', 'Weer zichtbaar': 'Visible again',
    'Status "{s}" verwijderen?': 'Delete status "{s}"?', 'Verwijderd': 'Deleted', 'In gebruik bij {n} mail(s); verberg hem in plaats van verwijderen': 'Used by {n} email(s); hide it instead of deleting',
    'Opgeslagen — geldt voor alle mails met deze status': 'Saved — applies to all emails with this status', 'Opgeslagen — geldt voor nieuwe markeringen': 'Saved — applies to new markings',
    'Categorie gewijzigd. Mails krijgen de nieuwe categorie zodra je ze opent met het paneel.': 'Category changed. Emails get the new category when you open them with the pane.',
    'wordt aangemaakt': 'will be created', 'Nieuwe categorie "{s}"': 'New category "{s}"', '{n} werkdag': '{n} working day', '{n} werkdagen': '{n} working days',
    'categorie {c}': 'category {c}', 'verborgen': 'hidden', '{n} mail': '{n} email', '{n} mails': '{n} emails', '{n} mail met deze status': '{n} email with this status', '{n} mails met deze status': '{n} emails with this status',
    'Nog niet in gebruik': 'Not used yet', ' · categorie wordt aangemaakt bij eerste gebruik': ' · category is created on first use', 'Kleur': 'Colour',
    'Filter op map': 'Filter by folder', 'Alle mappen': 'All folders', 'Postvak IN': 'Inbox', '· Aan mij': '· To me', '· CC': '· CC', 'Postvak IN (aan mij)': 'Inbox (to me)', 'CC': 'CC', 'Verzonden items': 'Sent Items', '{n} open': '{n} open',
    'Synchroniseren via je mailbox': 'Sync via your mailbox', "Overzicht ook in Outlook op het web en op andere pc's": 'Overview also in Outlook on the web and on other PCs',
    'Synchroniseren mislukt: {e}': 'Sync failed: {e}', 'Laatst opgeslagen in je mailbox: {t} · {k} kB van 32 kB': 'Last saved to your mailbox: {t} · {k} kB of 32 kB', 'Nog niet gesynchroniseerd.': 'Not synced yet.',
    'Niet alles past: oude afgeronde mails en oudere logregels blijven alleen op deze pc.': 'Not everything fits: old completed emails and older log entries stay on this PC only.',
    'Wijzigingen van een ander apparaat zie je zodra je het paneel opnieuw opent.': 'Changes from another device appear when you reopen the pane.', 'Niet beschikbaar in deze versie van Outlook.': 'Not available in this version of Outlook.',
    'Antwoord binnen': 'Reply received', 'Uitgesteld naar {d}': 'Postponed to {d}', 'Ongedaan maken': 'Undo', 'In je overzicht gezet: {s}': 'Added to your overview: {s}',
    'Klik op een status: de mail staat direct in je overzicht.': 'Click a status: the email is added to your overview right away.', 'geen deadline': 'no deadline',
    'Opmerking, deadline of "aan wie" vul je daarna in.': 'Add a note, deadline or "assigned to" afterwards.', '1 werkdag uitstellen': 'Postpone 1 working day', '1 week uitstellen': 'Postpone 1 week',
    '{n} te laat': '{n} overdue', '{n} mail over de deadline': '{n} email past the deadline', '{n} mails over de deadline': '{n} emails past the deadline',
    'Status is nu {s}{d}. Klaar? Klik op Afgerond.': 'Status is now {s}{d}. Done? Click Completed.', 'Antwoord ontvangen': 'Reply received',
    'Status automatisch naar "{s}" met deadline van 1 werkdag': 'Automatically set status to "{s}" with a 1 working day deadline', 'Geldt voor statussen die wachten op een reactie, zoals Antwoord verwacht.': 'Applies to statuses that wait for a response, such as Awaiting reply.',
    'bestaat niet in Outlook': 'does not exist in Outlook', 'ook bij {s}': 'also used by {s}', 'categorie ontbreekt in Outlook': 'category missing in Outlook',
    'Categorie "{c}" bestaat niet in Outlook. Maak hem aan in Outlook (Categoriseren → Nieuwe categorie) of kies een bestaande.': 'Category "{c}" does not exist in Outlook. Create it in Outlook (Categorize → New category) or pick an existing one.',
    'Statussen koppel je aan categorieën die je in Outlook hebt gemaakt. Nieuwe categorie nodig? Maak hem in Outlook (Categoriseren → Nieuwe categorie) en kies hem hier.': 'Statuses are linked to categories you created in Outlook. Need a new one? Create it in Outlook (Categorize → New category) and pick it here.',
    'Geen vrije categorie. Maak eerst een nieuwe categorie in Outlook (Categoriseren → Nieuwe categorie) en kom dan terug.': 'No free category. First create a new category in Outlook (Categorize → New category), then come back.',
    'Status toegevoegd met categorie "{c}" — kies hieronder een andere categorie als je wilt': 'Status added with category "{c}" — pick another category below if you like',
    'Categorie "{c}" aangemaakt in Outlook (zelfde kleur). De oude categorie "{o}" staat nog in Outlook; verwijder hem daar als je hem niet meer gebruikt.': 'Category "{c}" created in Outlook (same colour). The old category "{o}" is still in Outlook; delete it there if you no longer use it.',
    'nieuw, nog niet in Outlook': 'new, not yet in Outlook', 'categorie wordt aangemaakt': 'category will be created', 'Nieuwe status': 'New status', 'Status toegevoegd — geef hem een naam en kleur': 'Status added — give it a name and colour',
    'Categorie "{c}" bestaat nog niet. Kies een kleur; klik op Klaar en hij wordt aangemaakt in Outlook. Hij blijft daar staan, ook als je de add-in verwijdert.': 'Category "{c}" does not exist yet. Pick a colour; click Done and it is created in Outlook. It stays there, even if you remove the add-in.',
    'Categorie "{c}" aangemaakt in Outlook': 'Category "{c}" created in Outlook', 'Kon de categorie niet aanmaken. Hij wordt opnieuw geprobeerd bij het eerste gebruik.': 'Could not create the category. It will be retried on first use.',
    'Elke status is een Outlook-categorie. Maak je hier een nieuwe status, dan maakt de add-in de categorie in Outlook. Die blijft staan, ook als je de add-in verwijdert. Je kunt ook een bestaande categorie kiezen.': 'Each status is an Outlook category. When you create a new status here, the add-in creates the category in Outlook. It stays, even if you remove the add-in. You can also pick an existing category.',
    '{a} toegevoegd, {c} gewijzigd: {s}': '{a} added, {c} changed: {s}', 'categorie volgt als je de mail opent': 'category follows when you open the email', 'Bezig… {d} van {n}': 'Working… {d} of {n}',
    '{n} mails geselecteerd': '{n} emails selected', '{n} staan al in je overzicht': '{n} already in your overview', 'Klik op een status: alle geselecteerde mails krijgen die status en de categorie.': 'Click a status: all selected emails get that status and category.', '+ {n} meer': '+ {n} more',
    'Categorie uit Outlook': 'Category from Outlook', 'Mail met een status-categorie vanzelf in je overzicht zetten': 'Automatically add emails with a status category to your overview',
    'Uit: je ziet de categorie en kiest zelf. Aan: een categorie via het lint of een snelle stap zet de mail meteen in je overzicht.': 'Off: you see the category and choose yourself. On: a category set via the ribbon or a quick step adds the email right away.',
    'meteen afgerond': 'completed right away',
    'Alleen opmerkingen': 'Notes only', 'Jouw mail': 'Your email', 'Ontvangen mail': 'Received email', 'Antwoord': 'Reply', 'E-mail': 'Email', 'Mail laden…': 'Loading email…',
    'Deze mail is nog niet gekoppeld. Open hem één keer vanuit Outlook met het paneel, dan kun je hem hier lezen.': 'This email is not linked yet. Open it once in Outlook with the pane, then you can read it here.',
    'Deze mail kan hier niet getoond worden (je Outlook-versie staat het niet toe, of de mail is verplaatst).': 'This email cannot be shown here (your Outlook version does not allow it, or the email was moved).', 'Openen in Outlook': 'Open in Outlook',
    'Meerdere mails tegelijk werkt nog niet: installeer de add-in opnieuw met de nieuwste manifest.xml (versie 1.10 of hoger).': 'Multiple emails at once does not work yet: reinstall the add-in with the latest manifest.xml (version 1.10 or later).',
    'Meerdere mails tegelijk': 'Multiple emails at once', 'Werkt: selecteer meerdere mails en kies een status in het paneel.': 'Works: select multiple emails and choose a status in the pane.',
    'Werkt nog niet ({r}). Installeer de add-in opnieuw met de nieuwste manifest.xml.': 'Not working yet ({r}). Reinstall the add-in with the latest manifest.xml.',
    'Afgeronde mails gaan uit de add-in zodra de categorie Afgerond op de mail staat; in Outlook blijven ze die categorie houden. Staat hier nog een mail, open hem dan één keer met het paneel.': 'Completed emails leave the add-in as soon as the Completed category is on the email; in Outlook they keep that category. If an email is still listed here, open it once with the pane.',
    'Selecteer een mail en klik op een status.': 'Select an email and click a status.', 'Afgeronde mails': 'Completed emails', 'Afgeronde mails bewaren in de add-in': 'Keep completed emails in the add-in',
    'Uit (aanbevolen): een afgeronde mail gaat uit de add-in en houdt in Outlook de categorie Afgerond. Dat bespaart opslag voor de synchronisatie.': 'Off (recommended): a completed email leaves the add-in and keeps the Completed category in Outlook. This saves storage for syncing.',
    'Kleur van "{c}" aangepast in Outlook': 'Colour of "{c}" changed in Outlook', 'Kon de kleur niet aanpassen. Wijzig hem in Outlook (Categoriseren → Categorieën beheren).': 'Could not change the colour. Change it in Outlook (Categorize → Manage categories).',
    'Opgeslagen — na verzenden staat deze mail in je overzicht': 'Saved — after sending this email is in your overview', 'Wordt opgeslagen…': 'Saving…', 'Opgeslagen — niet opvolgen': 'Saved — not following up', 'De opmerking wordt niet meegestuurd.': 'The note is not sent along.',
    /* instellingen */
    'Taal': 'Language', 'Automatisch (taal van Outlook)': 'Automatic (Outlook language)', 'Thema': 'Theme', 'Automatisch (volgt Outlook)': 'Automatic (follows Outlook)', 'Licht': 'Light', 'Donker': 'Dark',
    'Automatisch': 'Automatic', 'Opties': 'Options', 'Standaard deadline bij een nieuwe status': 'Default deadline for a new status',
    'Na een antwoord status naar "{s}"': 'After a reply, set status to "{s}"', 'Mail met een status-categorie vanzelf toevoegen': 'Automatically add emails with a status category',
    'Afgeronde mails bewaren': 'Keep completed emails', 'Wordt automatisch bewaard': 'Saved automatically', 'Schrijf hier wat je moet onthouden…': 'Write what you need to remember…', 'Mailvoorbeeld tonen in het zijpaneel': 'Show email preview in the side pane', 'Klik op een mail in het overzicht opent hem ook in Outlook': 'Clicking an email in the overview also opens it in Outlook',
    'Meerdere mails tegelijk werkt nog niet ({r}). Installeer de add-in opnieuw met de nieuwste manifest.xml.': 'Multiple emails at once does not work yet ({r}). Reinstall the add-in with the latest manifest.xml.',
    'Categorie verwijderen': 'Remove category', 'De categorie van deze mail verwijderen?': 'Remove the category from this email?',
    'De mail gaat uit je overzicht, inclusief opmerking en logboek.': 'The email leaves your overview, including note and log.', 'Categorie verwijderd': 'Category removed',
    'Uit je overzicht gehaald. De categorie staat nog op de mail; haal hem daar weg in Outlook.': 'Removed from your overview. The category is still on the email; remove it there in Outlook.',
    'Beheer': 'Manage', 'Versie {v}': 'Version {v}', 'Statussen toevoegen, hernoemen en koppelen aan categorieën': 'Add, rename and link statuses to categories', 'Back-up maken en terugzetten': 'Make a backup and restore',
    'De knoppen in het lint volgen altijd de taal van Outlook.': 'The ribbon buttons always follow the Outlook language.', 'Taal: {l}': 'Language: {l}', 'Thema: {l}': 'Theme: {l}',
    'Terugzetten als huidige opmerking':'Restore as current note', 'Opmerking tonen in de lijst van het zijpaneel':'Show note in the side panel list', 'Toont onder elke mail in de lijst je opmerking in een geel kaartje. Uit: de lijst wordt korter en past meer mails; de opmerking staat nog wel bij het detail.':'Shows your note under each email in the list in a yellow card. Off: the list gets shorter and fits more emails; the note is still shown in the detail.', 'Sorteren':'Sort', 'Sorteren op':'Sort by', 'Prioriteit':'Priority', 'Datum ontvangen':'Date received', 'Eerst wat het meest haast heeft: te laat, vandaag, dan de dagen die resteren':'Most urgent first: overdue, today, then the days remaining', 'Nieuwste mail bovenaan':'Newest email on top', 'Uitleg bij de opties': 'Help for the options', 'Kies je een status met een termijn, dan vult de add-in zelf een deadline in (aantal werkdagen vanaf vandaag). Uit: je kiest de deadline altijd zelf.': 'If you pick a status with a time limit, the add-in fills in a deadline itself (a number of working days from today). Off: you always choose the deadline yourself.', 'Komt er antwoord op een mail waarop je wacht, dan springt de status vanzelf naar deze status, omdat de bal weer bij jou ligt. Standaard uit: een status verandert dan alleen als je er zelf op klikt.': 'When a reply arrives to an email you were waiting on, the status switches to this status automatically, because the ball is back in your court. Off by default: a status then only changes when you click it yourself.', 'Geef je een mail in Outlook zelf een categorie die bij een status hoort, dan komt hij ook vanzelf in je overzicht. Uit: alleen via de knoppen in deze add-in.': 'If you give an email a category in Outlook that belongs to a status, it also lands in your overview automatically. Off: only via the buttons in this add-in.', 'Toont onder een mail in het overzicht een voorbeeld van de inhoud. Externe afbeeldingen worden nooit geladen.': 'Shows a preview of the content under an email in the overview. External images are never loaded.', 'Een klik op een mail in je overzicht opent die mail ook in een apart Outlook-venster.': 'Clicking an email in your overview also opens that email in a separate Outlook window.', 'Uit: een mail die je afrondt verdwijnt na korte tijd uit je overzicht, met opmerking en logboek. Aan: hij blijft staan onder Afgerond (kost wel opslagruimte).': 'Off: an email you complete disappears from your overview shortly after, with note and log. On: it stays under Completed (this does use storage).', 'Bewaart een compacte kopie van je gegevens (maximaal 32 kB) in je eigen mailbox, zodat je overzicht ook op een andere computer of in Outlook op het web klopt. Er gaat niets naar een externe server.': 'Stores a compact copy of your data (maximum 32 kB) in your own mailbox, so your overview is also correct on another computer or in Outlook on the web. Nothing is sent to an external server.', 'Nieuwe versie {v} beschikbaar (jij hebt {c}). Sluit Outlook helemaal af en open het opnieuw om te updaten.': 'New version {v} available (you have {c}). Close Outlook completely and reopen it to update.', 'Sluiten': 'Close',
  };
  /* Logboekregels worden in het Nederlands bewaard en bij tonen vertaald */
  const EN_LOG = [
    [/^Antwoord ontvangen van (.*)$/, 'Reply received from $1'], [/^Nieuwe mail van (.*) in dit gesprek$/, 'New email from $1 in this conversation'],
    [/^Toegevoegd via categorie in Outlook: (.*)$/, 'Added via category in Outlook: $1'],
    [/^Status gewijzigd via categorie: (.*) → (.*)$/, 'Status changed via category: $1 → $2'], [/^Status gewijzigd: (.*) → (.*)$/, 'Status changed: $1 → $2'],
    [/^Deadline gewijzigd: (.*) → (.*)$/, 'Deadline changed: $1 → $2'], [/^Deadline ingesteld: (.*)$/, 'Deadline set: $1'], [/^Deadline verwijderd \(was (.*)\)$/, 'Deadline removed (was $1)'],
    [/^Deadline: (.*)$/, 'Deadline: $1'], [/^Geen deadline$/, 'No deadline'], [/^Gedelegeerd aan: leeggemaakt$/, 'Delegated to: cleared'], [/^Gedelegeerd aan (.*)$/, 'Delegated to $1'],
    [/^Gemarkeerd bij schrijven: (.*)$/, 'Marked while writing: $1'], [/^Gemarkeerd als (.*) \(vanuit Verzonden items\)$/, 'Marked as $1 (from Sent Items)'], [/^Gemarkeerd als (.*)$/, 'Marked as $1'],
    [/^Afgerond \(via categorie in Outlook\)$/, 'Done (via category in Outlook)'], [/^Afgerond$/, 'Done'], [/^Heropend \(via categorie in Outlook\)$/, 'Reopened (via category in Outlook)'],
    [/^Heropend bij nieuwe mail$/, 'Reopened on new email'], [/^Heropend$/, 'Reopened'],
  ];
  const DAG_EN = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], MND_EN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const MAAND_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const LANG_KEY = 'mijnOpvolging.lang';
  let LANG = 'nl';
  function detectLang() {
    const pref = (() => { try { return JSON.parse(localStorage.getItem(LANG_KEY) || '"auto"'); } catch (e) { return 'auto'; } })();
    const forced = pref !== 'auto' ? pref : new URLSearchParams(location.search).get('lang');
    if (forced === 'nl' || forced === 'en') return (LANG = forced);
    let dl = ''; try { dl = (window.Office && Office.context && (Office.context.displayLanguage || '')) || ''; } catch (e) { /* */ }
    if (!dl) dl = navigator.language || 'nl';
    return (LANG = /^nl/i.test(dl) ? 'nl' : 'en');
  }
  const tr = (s, v) => t(s, v);
  function t(s, v) { const src = (LANG === 'en' && EN[s] != null) ? EN[s] : s; return v ? src.replace(/\{(\w+)\}/g, (m, k) => (v[k] != null ? v[k] : m)) : src; }
  const tn = (n, one, many, v) => t(Math.abs(n) === 1 ? one : many, Object.assign({ n }, v || {}));
  /* Nederlandse datum in een logregel omzetten naar Engels */
  const NL_DAG = ['zo', 'ma', 'di', 'wo', 'do', 'vr', 'za'], NL_MND = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
  const dateRe = new RegExp(`\\b(${NL_DAG.join('|')}) (\\d{1,2}) (${NL_MND.join('|')})\\b`, 'g');
  function tLog(text) {
    if (LANG !== 'en' || !text) return text;
    for (const [re, rep] of EN_LOG) if (re.test(text)) { text = text.replace(re, rep); break; }
    return text.replace(dateRe, (m, d, n, mo) => `${DAG_EN[NL_DAG.indexOf(d)]} ${n} ${MND_EN[NL_MND.indexOf(mo)]}`);
  }

  const params = new URLSearchParams(location.search);
  const MODE = window.MO_MODE || document.documentElement.dataset.mode || params.get('mode') || 'read';           // compose | read | dialog | command (lintknop zonder paneel)
  const savedTab = (() => { try { return localStorage.getItem(TAB_KEY); } catch (e) { return null; } })();
  const state = {
    tab: MODE === 'dialog' ? 'overzicht' : (params.get('tab') || savedTab || 'mail'),
    ctx: null, ctxCats: [], filter: 'open', search: '', selectedId: null, 
    view: 'list', editingNote: null, restore: null, wide: MODE === 'dialog',
    compose: null, form: null, statusFilter: '', folder: MODE === 'dialog' ? (params.get('folder') || '') : '', editStatus: null,
  };

  /* ------------------------------------------------------------------ */
  /* Hulpfuncties                                                        */
  /* ------------------------------------------------------------------ */
  const pad = n => String(n).padStart(2, '0');
  const toDateStr = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parseDate = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const today = () => toDateStr(new Date());
  function addDays(n) { const d = new Date(); d.setDate(d.getDate() + n); return toDateStr(d); }
  /* Uitstellen: vanaf de deadline, of vanaf vandaag als die al voorbij is */
  function postponeDate(cur, n, work) {
    const d = cur && cur >= today() ? new Date(cur + 'T12:00:00') : new Date();
    if (!work) d.setDate(d.getDate() + n);
    else { let c = 0; while (c < n) { d.setDate(d.getDate() + 1); const w = d.getDay(); if (w !== 0 && w !== 6) c++; } }
    return toDateStr(d);
  }
  function workdaysUntil(s) { const end = parseDate(s); const d = parseDate(today()); let c = 0; while (d < end) { d.setDate(d.getDate() + 1); const w = d.getDay(); if (w !== 0 && w !== 6) c++; } return c; }
  function addWorkdays(n) { const d = new Date(); let c = 0; while (c < n) { d.setDate(d.getDate() + 1); const w = d.getDay(); if (w !== 0 && w !== 6) c++; } return toDateStr(d); }
  const daysUntil = s => Math.round((parseDate(s) - parseDate(today())) / 86400000);
  const DAG = ['zo', 'ma', 'di', 'wo', 'do', 'vr', 'za'];
  const MND = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
  function fmtDate(s) { const d = parseDate(s); const y = d.getFullYear() !== new Date().getFullYear() ? ' ' + d.getFullYear() : ''; return LANG === 'en' ? `${DAG_EN[d.getDay()]} ${d.getDate()} ${MND_EN[d.getMonth()]}${y}` : `${DAG[d.getDay()]} ${d.getDate()} ${MND[d.getMonth()]}${y}`; }
  function fmtTs(iso) {
    const d = new Date(iso); const t = `${pad(d.getHours())}:${pad(d.getMinutes())}`; const ds = toDateStr(d);
    if (ds === today()) return tr('vandaag · {t}', { t });
    if (ds === addDays(-1)) return tr('gisteren · {t}', { t });
    return `${fmtDate(ds)} · ${t}`;
  }
  function deadlineInfo(s) {
    if (!s) return { cls: 'none', text: t('geen deadline') };
    const n = daysUntil(s);
    if (n < 0) return { cls: 'late', text: tn(-n, '{d} · {n} dag te laat', '{d} · {n} dagen te laat', { d: fmtDate(s) }) };
    if (n === 0) return { cls: 'today', text: t('vandaag') };
    if (n === 1) return { cls: 'ok', text: t('morgen') };
    return { cls: 'ok', text: fmtDate(s) };
  }
  function bucket(it) {
    if (it.status === 'afgerond') return 'afgerond';
    if (it.replyPending && (!it.deadline || daysUntil(it.deadline) >= 0)) return 'binnen';
    if (!it.deadline) return 'geen';
    const n = daysUntil(it.deadline);
    if (n < 0) return 'telaat'; if (n === 0) return 'vandaag'; if (n <= 7) return 'week'; return 'later';
  }
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  const normSubj = s => (s || '').replace(/^\s*(?:(?:re|aw|antw|fw|fwd|doorst|tr|wg)\s*:\s*)+/i, '').trim().toLowerCase();
  const clone = o => JSON.parse(JSON.stringify(o));
  const contactText = it => (it.contacts || []).map(c => c.name || c.email).join(', ') || '—';
  const noteText = it => (it.note && it.note.text) || '';
  const lsGet = (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* vol */ } };

  /* Kleur van een categorie volgens jouw Outlook-instellingen (onthouden), anders de standaardkleur. */
  function catHex(cat, fallbackPreset) {
    const map = lsGet(COLOR_KEY, {});
    const preset = String(map[cat] || fallbackPreset || 'Preset12');
    const n = parseInt(preset.replace(/\D/g, ''), 10);
    return PRESET_HEX[isNaN(n) ? 12 : n] || PRESET_HEX[12];
  }
  const statusHex = key => (key === 'done' ? catHex(DONE.cat, DONE.color) : catHex(S(key).cat, S(key).color));
  const itemKey = it => (it.status === 'afgerond' ? 'done' : it.type);
  const itemLabel = it => (it.status === 'afgerond' ? DONE.label : S(it.type).label);

  const NS = 'http://www.w3.org/2000/svg';
  const ICONS = {
    check: '<path d="M4 10.5l4 4 8-9"/>',
    cal: '<rect x="3" y="4" width="14" height="13" rx="2"/><path d="M3 8h14M7 2.5v3M13 2.5v3"/>',
    pen: '<path d="M12.5 3.5l4 4-9 9H3.5v-4z"/>',
    trash: '<path d="M4 5.5h12M8 5.5V4h4v1.5M5.5 5.5l.8 11h7.4l.8-11"/>',
    back: '<path d="M12 4l-6 6 6 6"/>',
    open: '<path d="M11 3.5h5.5V9M16.5 3.5L9.5 10.5M14.5 12v3a1.5 1.5 0 01-1.5 1.5H5A1.5 1.5 0 013.5 15V7A1.5 1.5 0 015 5.5h3"/>',
    search: '<circle cx="8.5" cy="8.5" r="5"/><path d="M12.5 12.5L17 17"/>',
    more: '<circle cx="5" cy="10" r=".9"/><circle cx="10" cy="10" r=".9"/><circle cx="15" cy="10" r=".9"/>',
    expand: '<path d="M11 3.5h5.5V9M9 16.5H3.5V11M16.5 3.5L11 9M3.5 16.5L9 11"/>',
    save: '<path d="M10 3v9M6 8.5l4 4 4-4M4 15.5h12"/>',
    undo: '<path d="M7.5 5L3.5 9l4 4M3.5 9H12a4.5 4.5 0 010 9h-2"/>',
    send: '<path d="M3 3.5l14 6.5-14 6.5 2-6.5zM5 10h6"/>',
    inbox: '<path d="M3 11.5V15a1.5 1.5 0 001.5 1.5h11A1.5 1.5 0 0017 15v-3.5M3 11.5L5 4.5h10l2 7M3 11.5h4.5a2.5 2.5 0 005 0H17"/>',
    note: '<path d="M4.5 3h8l3 3v11h-11z"/><path d="M7 8h6M7 11h6M7 14h3.5"/>',
    swap: '<path d="M4 7h11l-3-3M16 13H5l3 3"/>',
    user: '<circle cx="10" cy="7" r="3"/><path d="M4 17c.6-3.2 3-5 6-5s5.4 1.8 6 5"/>',
    copy: '<rect x="7" y="7" width="10" height="10" rx="1.5"/><path d="M13 7V4.5A1.5 1.5 0 0011.5 3h-7A1.5 1.5 0 003 4.5v7A1.5 1.5 0 004.5 13H7"/>',
    sheet: '<rect x="3" y="3" width="14" height="14" rx="2"/><path d="M3 8h14M3 12.5h14M8 8v9"/>',
    shield: '<path d="M10 2.5l6 2.5v4.5c0 4-2.8 6.6-6 8-3.2-1.4-6-4-6-8V5z"/>',
    tag: '<path d="M3 3h7l7 7-7 7-7-7z"/><circle cx="6.5" cy="6.5" r="1"/>',
    gear: '<path d="M8.6 2.5h2.8l.4 2.1 1.5.8 2-.8 1.4 2.4-1.6 1.4v1.6l1.6 1.4-1.4 2.4-2-.8-1.5.8-.4 2.1H8.6l-.4-2.1-1.5-.8-2 .8-1.4-2.4 1.6-1.4V9.2L3.3 7.8l1.4-2.4 2 .8 1.5-.8z"/><circle cx="10" cy="10" r="2.3"/>',
    up: '<path d="M5 12.5l5-5 5 5"/>',
    down: '<path d="M5 7.5l5 5 5-5"/>',
    eye: '<path d="M2 10s3-5.5 8-5.5S18 10 18 10s-3 5.5-8 5.5S2 10 2 10z"/><circle cx="10" cy="10" r="2.3"/>',
    eyeoff: '<path d="M2 10s3-5.5 8-5.5S18 10 18 10s-3 5.5-8 5.5S2 10 2 10z"/><path d="M3 17L17 3"/>',
    moon: '<path d="M16 12.5A6.5 6.5 0 017.5 4a6.5 6.5 0 108.5 8.5z"/>',
    sun: '<circle cx="10" cy="10" r="3.2"/><path d="M10 2.5v2M10 15.5v2M2.5 10h2M15.5 10h2M4.7 4.7l1.4 1.4M13.9 13.9l1.4 1.4M4.7 15.3l1.4-1.4M13.9 6.1l1.4-1.4"/>',
    contrast: '<circle cx="10" cy="10" r="6.5"/><path d="M10 3.5v13a6.5 6.5 0 000-13z" fill="currentColor"/>',
  };
  function icon(name, cls) {
    const s = document.createElementNS(NS, 'svg');
    s.setAttribute('viewBox', '0 0 20 20'); s.setAttribute('class', 'i' + (cls ? ' ' + cls : ''));
    s.setAttribute('aria-hidden', 'true'); s.innerHTML = ICONS[name] || ''; return s;
  }
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    if (attrs) for (const [k, v] of Object.entries(attrs)) {
      if (v == null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'value') el.value = v;
      else if (k === 'disabled') el.disabled = !!v;
      else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const k of kids.flat(Infinity)) { if (k == null || k === false) continue; el.append(k.nodeType ? k : document.createTextNode(String(k))); }
    return el;
  }
  const swatch = hex => h('span', { class: 'sw', style: `background:${hex}` });
  /* ------------------------------------------------------------------ */
  /* Vloeiende onderdelen: alles komt in en gaat uit met een fade        */
  /* ------------------------------------------------------------------ */
  const reducedMotion = () => !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  /* Element laten uitfaden en daarna verwijderen */
  function fadeOut(el, cb) {
    if (!el || el.dataset.leaving) return;
    el.dataset.leaving = '1';
    const done = () => { el.remove(); if (cb) cb(); };
    if (reducedMotion()) { done(); return; }
    el.classList.add('leave');
    let fired = false; const fin = () => { if (!fired) { fired = true; done(); } };
    el.addEventListener('animationend', fin, { once: true }); setTimeout(fin, 260);
  }

  let toastTimer;
  function toast(msg, err, action) {
    document.querySelectorAll('.toast:not([data-leaving])').forEach(x => fadeOut(x));
    const el = h('div', { class: 'toast' + (err ? ' err' : ''), role: 'status' }, typeof msg === 'string' ? t(msg) : msg,
      action ? h('button', { class: 'tact', type: 'button', onclick: () => { fadeOut(el); action[1](); } }, action[0]) : null);
    document.body.append(el); clearTimeout(toastTimer); toastTimer = setTimeout(() => fadeOut(el), err ? 6000 : action ? 6000 : 2800);
  }

  /* Eén zwevend venster tegelijk (keuzelijst, kalender, menu) */
  let POP = null;
  function closePop(cb) { const p = POP; POP = null; if (p) { p.anchor.setAttribute('aria-expanded', 'false'); fadeOut(p.el, cb); } else if (cb) cb(); }
  function openPop(anchor, content, opts) {
    opts = opts || {};
    if (POP && POP.anchor === anchor) { closePop(); return; }
    closePop();
    const el = h('div', { class: 'popover', role: opts.role || 'dialog' }, content);
    document.body.append(el);
    const r = anchor.getBoundingClientRect(); const vw = innerWidth, vh = innerHeight;
    el.style.minWidth = Math.max(opts.minWidth || 0, r.width) + 'px';
    const w = el.offsetWidth, ht = el.offsetHeight;
    let left = opts.alignRight ? r.right - w : r.left; left = Math.max(8, Math.min(left, vw - w - 8));
    const below = r.bottom + 4 + ht <= vh - 8 || r.top < ht + 12;
    el.style.left = left + 'px'; el.style.top = (below ? r.bottom + 4 : r.top - ht - 4) + 'px';
    el.classList.add(below ? 'down' : 'up');
    if (below && r.bottom + 4 + ht > vh - 8) el.style.maxHeight = (vh - r.bottom - 12) + 'px';
    anchor.setAttribute('aria-expanded', 'true');
    POP = { el, anchor };
    const f = el.querySelector('[aria-selected=true],[data-focus]') || el.querySelector('button');
    if (f) f.focus({ preventScroll: true });
    if (f && f.scrollIntoView) f.scrollIntoView({ block: 'nearest' });
    return el;
  }
  document.addEventListener('mousedown', e => { if (POP && !POP.el.contains(e.target) && !POP.anchor.contains(e.target)) closePop(); }, true);
  document.addEventListener('keydown', e => {
    if (!POP) return;
    if (e.key === 'Escape') { const a = POP.anchor; closePop(); a.focus(); e.preventDefault(); return; }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      const opts = [...POP.el.querySelectorAll('[role=option],[role=menuitem]')]; if (!opts.length) return;
      const i = opts.indexOf(document.activeElement); const n = e.key === 'ArrowDown' ? Math.min(opts.length - 1, i + 1) : Math.max(0, i - 1);
      opts[n].focus(); e.preventDefault();
    }
  });
  addEventListener('resize', () => closePop());

  /* Keuzelijst in Outlook-stijl: options = [{ value, label, hex?, hint? }] */
  function dropdown(o) {
    const cur = o.options.find(x => x.value === o.value) || o.options[0] || { label: '' };
    const btn = h('button', { class: 'dd' + (o.cls ? ' ' + o.cls : ''), type: 'button', 'aria-haspopup': 'listbox', 'aria-expanded': 'false', 'aria-label': o.label, 'data-value': o.value == null ? '' : String(o.value),
      onclick: () => openPop(btn, h('div', { class: 'ddlist', role: 'listbox', 'aria-label': o.label }, o.options.map(x => {
        const on = x.value === o.value;
        if (x.action) return [h('div', { class: 'ddsep', role: 'separator' }), h('button', { type: 'button', role: 'option', class: 'ddo' + (x.danger ? ' danger' : ''), 'aria-selected': 'false', 'data-value': String(x.value),
          onclick: () => closePop(() => x.action()) }, x.icon ? icon(x.icon, 'sm') : null, h('span', { class: 'ddl' }, x.label))];
        return h('button', { type: 'button', role: 'option', class: 'ddo' + (on ? ' on' : ''), 'aria-selected': String(on), 'data-value': String(x.value),
          onclick: () => closePop(() => { if (!on) o.onChange(x.value); }) },
          x.hex ? swatch(x.hex) : null, h('span', { class: 'ddl' }, x.label, x.hint ? h('small', null, x.hint) : null), on ? icon('check', 'sm') : null);
      })), { role: 'presentation' }) },
      cur.hex ? swatch(cur.hex) : null, h('span', { class: 'ddv' }, cur.label), icon('down', 'sm chev'));
    return btn;
  }

  /* Datumkiezer (kalender) in Outlook-stijl */
  /* ISO-weeknummer (zoals in de Nederlandse agenda) */
  function isoWeek(d) { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1)); return Math.ceil(((t - y0) / 86400000 + 1) / 7); }
  const MAAND = ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober', 'november', 'december'];
  function datePicker(value, onPick, opts) {
    opts = opts || {};
    const btn = h('button', { class: 'dd date' + (opts.cls ? ' ' + opts.cls : ''), type: 'button', 'aria-haspopup': 'dialog', 'aria-expanded': 'false', 'aria-label': opts.label || t('Deadline'), 'data-value': value || '',
      onclick: () => { view = value ? parseDate(value) : new Date(); view.setDate(1); openPop(btn, cal(), { minWidth: 252 }); } },
      icon('cal'), h('span', { class: 'ddv' + (value ? '' : ' ph') }, value ? fmtDate(value) : t('Kies een datum')), value && !opts.noWk ? h('span', { class: 'wkb' }, 'wk ' + isoWeek(parseDate(value))) : null,
      opts.extra ? h('span', { class: 'dex' + (opts.extraCls ? ' ' + opts.extraCls : '') }, '· ' + opts.extra) : null, icon('down', 'sm chev'));
    let view;
    function cal() {
      const wrap = h('div', { class: 'cal' });
      const draw = dir => {
        wrap.innerHTML = '';
        const y = view.getFullYear(), m = view.getMonth();
        const first = (new Date(y, m, 1).getDay() + 6) % 7; const days = new Date(y, m + 1, 0).getDate();
        const nav = d => { view = new Date(y, m + d, 1); draw(d); };
        const cells = [h('span', { class: 'wd wn' }, LANG === 'en' ? 'wk' : 'wk'), ...(LANG === 'en' ? ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa', 'Su'] : ['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo']).map(d => h('span', { class: 'wd' }, d))];
        const total = Math.ceil((first + days) / 7) * 7;
        for (let c = 0; c < total; c++) {
          const i = c - first;
          if (c % 7 === 0) cells.push(h('span', { class: 'wn', title: t('Weeknummer') }, String(isoWeek(new Date(y, m, Math.max(1, Math.min(days, i + 3)))))));
          if (i < 0 || i >= days) { cells.push(h('span')); continue; }
          const ds = toDateStr(new Date(y, m, i + 1)); const wk = (c % 7) >= 5;
          cells.push(h('button', { type: 'button', class: 'day' + (ds === value ? ' sel' : '') + (ds === today() ? ' tod' : '') + (wk ? ' wk' : ''), 'data-date': ds, 'data-focus': ds === value ? '1' : null,
            'aria-label': t('{d}, week {w}', { d: fmtDate(ds), w: isoWeek(parseDate(ds)) }), onclick: () => closePop(() => onPick(ds)) }, String(i + 1)));
        }
        const grid = h('div', { class: 'grid' + (dir && !reducedMotion() ? (dir > 0 ? ' slide-l' : ' slide-r') : '') }, cells);
        wrap.append(
          h('div', { class: 'calh' }, h('b', null, `${(LANG === 'en' ? MAAND_EN : MAAND)[m]} ${y}`), h('span', { style: 'flex:1' }),
            h('button', { type: 'button', class: 'iconbtn sm', 'aria-label': t('Vorige maand'), onclick: () => nav(-1) }, icon('up')),
            h('button', { type: 'button', class: 'iconbtn sm', 'aria-label': t('Volgende maand'), onclick: () => nav(1) }, icon('down'))),
          grid,
          h('div', { class: 'calf' },
            h('button', { type: 'button', class: 'b sub', onclick: () => closePop(() => onPick(today())) }, t('Vandaag')),
            opts.allowNone && value ? h('button', { type: 'button', class: 'b sub', onclick: () => closePop(() => onPick(null)) }, t('Geen deadline')) : null));
      };
      draw(0); return wrap;
    }
    return btn;
  }

  /* Menu (…) als zwevend venster */
  function menuButton(items) {
    const btn = h('button', { class: 'iconbtn', title: t('Meer'), 'aria-label': t('Meer acties'), 'aria-haspopup': 'menu', 'aria-expanded': 'false', type: 'button',
      onclick: () => openPop(btn, h('div', { class: 'menulist', role: 'menu' }, items.map(([ic, label, fn, danger]) =>
        h('button', { type: 'button', role: 'menuitem', class: danger ? 'danger' : '', onclick: () => closePop(fn) }, icon(ic), label))), { alignRight: true, role: 'presentation' }) }, icon('more'));
    return btn;
  }

  /* Bevestigingsvenster (vervangt de harde browser-popup) */
  function ask(text, o) {
    o = o || {};
    return new Promise(resolve => {
      const prev = document.activeElement;
      const close = v => { document.removeEventListener('keydown', key, true); fadeOut(ov, () => { if (prev && prev.focus) prev.focus(); }); resolve(v); };
      const key = e => { if (e.key === 'Escape') { e.preventDefault(); close(false); } };
      const ok = h('button', { class: 'b ' + (o.danger ? 'danger' : 'p'), type: 'button', 'data-ok': '1', onclick: () => close(true) }, t(o.ok || 'OK'));
      const ov = h('div', { class: 'overlay', onmousedown: e => { if (e.target === ov) close(false); } },
        h('div', { class: 'modal', role: 'alertdialog', 'aria-modal': 'true', 'aria-label': t(o.title || 'Bevestigen') },
          o.title ? h('h3', null, t(o.title)) : null,
          h('div', { class: 'mtext' }, typeof text === 'string' ? t(text) : text),
          h('div', { class: 'row', style: 'justify-content:flex-end' },
            h('button', { class: 'b', type: 'button', onclick: () => close(false) }, t(o.cancel || 'Annuleren')), ok)));
      document.addEventListener('keydown', key, true);
      document.body.append(ov); setTimeout(() => ok.focus(), 0);
    });
  }

  /* ------------------------------------------------------------------ */
  /* Thema: volg Outlook (licht/donker)                                  */
  /* ------------------------------------------------------------------ */
  function isDarkHex(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || '').trim()); if (!m) return null;
    const n = parseInt(m[1], 16); const r = n >> 16, g = (n >> 8) & 255, b = n & 255;
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.5;
  }
  function applyTheme(officeTheme) {
    let dark = null;
    const pref = lsGet(THEME_KEY, 'auto');
    const forced = pref !== 'auto' ? pref : params.get('theme');
    if (forced === 'dark' || forced === 'light') dark = forced === 'dark';
    try {
      const t = officeTheme || (window.Office && Office.context && Office.context.officeTheme);
      if (dark === null && t && t.bodyBackgroundColor) dark = isDarkHex(t.bodyBackgroundColor);
    } catch (e) { /* niet beschikbaar */ }
    if (dark === null && window.matchMedia) dark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    const theme = dark ? 'dark' : 'light';
    const changed = document.documentElement.dataset.theme && document.documentElement.dataset.theme !== theme;
    document.documentElement.dataset.theme = theme;
    if (changed) { try { setTimeout(() => render(), 0); } catch (e) { /* nog niet gestart */ } }   // leesvenster opnieuw kleuren
    /* groot venster loopt mee met het thema van Outlook */
    if (OPEN_DLG && OPEN_DLG.messageChild) { try { OPEN_DLG.messageChild(JSON.stringify({ type: 'theme', theme })); } catch (e) { /* venster dicht */ } }
  }
  let OPEN_DLG = null;

  /* ------------------------------------------------------------------ */
  /* Opslag                                                              */
  /* ------------------------------------------------------------------ */
  const DONE_DEFAULT = () => DEFAULT_STATUSES.find(st => st.key === 'done');
  /* v1.13: "Wacht op info" is samengevoegd met "Antwoord verwacht" (die blijft). Werkt ook op gegevens van
     een ander apparaat dat nog de oude lijst heeft. Geeft het aantal wijzigingen. */
  function mergeWacht(d) {
    let n = 0; const list = d.statuses || []; const now = new Date().toISOString();
    const i = list.findIndex(st => st.key === 'wachtinfo');
    if (i >= 0) {
      const w = list.splice(i, 1)[0];
      let ant = list.find(st => st.key === 'antwoord');
      if (!ant) { ant = clone(DEFAULT_STATUSES.find(st => st.key === 'antwoord')); list.splice(Math.max(0, list.length - 1), 0, ant); }
      ant.hidden = false;
      ant.oldCats = [...new Set([...(ant.oldCats || []), w.cat, ...(w.oldCats || [])])].filter(c => c && c !== ant.cat);
      d.statusesUpdated = now; n++;
    }
    for (const it of Object.values(d.items || {})) if (it.type === 'wachtinfo') { it.type = 'antwoord'; it.updated = now; n++; }
    /* v1.16: status "Opmerking" vervalt (filter op opmerkingen vervangt hem); die mails worden Actie */
    const j = list.findIndex(st => st.key === 'opmerking');
    if (j >= 0) {
      const o = list.splice(j, 1)[0];
      const act = list.find(st => st.key === 'actie') || (list.splice(0, 0, clone(DEFAULT_STATUSES.find(st => st.key === 'actie'))), list[0]);
      act.oldCats = [...new Set([...(act.oldCats || []), o.cat, ...(o.oldCats || [])])].filter(c => c && c !== act.cat);
      d.dropCats = [...new Set([...(d.dropCats || []), o.cat])];
      d.statusesUpdated = now; n++;
    }
    for (const it of Object.values(d.items || {})) if (it.type === 'opmerking') { it.type = 'actie'; it.catFix = true; it.updated = now; n++; }
    return n;
  }
  /* Het logboek bewaart alleen opmerkingen; verwijzingen naar al verwerkte antwoorden gaan naar seenReplies */
  function slimItem(it) {
    if (!Array.isArray(it.log)) return it;
    if (it.log.some(e => e.kind !== 'note')) {
      const refs = it.log.filter(e => (e.kind === 'reply' || e.kind === 'mail') && e.ref).map(e => e.ref);
      it.seenReplies = [...new Set([...(it.seenReplies || []), ...refs])].slice(-40);
      it.log = it.log.filter(e => e.kind === 'note');
    }
    return it;
  }
  function migrate(data) {
    if (!data || !data.items) return data;
    if (!Array.isArray(data.statuses) || !data.statuses.length) data.statuses = clone(DEFAULT_STATUSES);
    if (!data.statuses.some(st => st.key === 'done')) data.statuses.push(clone(DONE_DEFAULT()));
    mergeWacht(data);
    if ((data.version || 1) >= DATA_VERSION) return data;
    for (const it of Object.values(data.items)) {
      it.type = TYPE_MIGRATE[it.type] || it.type;
      if (!DEFAULT_STATUSES.some(d => d.key === it.type)) it.type = 'actie';
      it.log = it.log || [];
      if (!('note' in it)) {
        const i = it.log.findIndex(e => e.kind === 'note');
        it.note = i >= 0 ? it.log.splice(i, 1)[0] : null;
      }
      if (it.delegatedTo == null) it.delegatedTo = '';
      slimItem(it);
    }
    data.version = DATA_VERSION;
    return data;
  }
  const Store = {
    data: null,
    empty() { return { version: DATA_VERSION, items: {}, statuses: clone(DEFAULT_STATUSES), lastBackup: null, lastSnapshot: null, updated: null }; },
    load() {
      try { const raw = localStorage.getItem(STORE_KEY); this.data = raw ? JSON.parse(raw) : this.empty(); }
      catch (e) { console.error(e); this.data = this.empty(); }
      if (!this.data.items) this.data.items = {};
      const before = this.data.version || 1;
      const hadWacht = (this.data.statuses || []).some(st => st.key === 'wachtinfo' || st.key === 'opmerking') || Object.values(this.data.items).some(it => it.type === 'wachtinfo' || it.type === 'opmerking');
      migrate(this.data); rebuildStatus();
      if (hadWacht && before >= DATA_VERSION) this.write();
      if (before < DATA_VERSION && Object.keys(this.data.items).length) {
        this.snapshot('manual', 'Voor update naar nieuwe statussen', clone(Object.assign({}, this.data, { version: before })));
        this.write();
      }
      return this.data;
    },
    write() {
      this.data.updated = new Date().toISOString();
      if (MODE === 'dialog') return true;                 // het paneel bewaart; zie notifyChanged
      try { localStorage.setItem(STORE_KEY, JSON.stringify(this.data)); if (window.MO_SYNC) window.MO_SYNC.schedule(); return true; }
      catch (e) { toast('Opslaan mislukt: de opslag is vol. Maak een back-up en verwijder oude afgeronde items.', true); return false; }
    },
    save() { const ok = this.write(); if (ok) notifyChanged(); return ok; },
    items() { return Object.values(this.data.items); },
    get(id) { return this.data.items[id]; },
    put(it) { it.updated = new Date().toISOString(); this.data.items[it.id] = it; return this.save(); },
    remove(id) { delete this.data.items[id]; (this.data.deleted = this.data.deleted || {})[id] = new Date().toISOString(); return this.save(); },
    sizeKB() { return Math.round(((localStorage.getItem(STORE_KEY) || '').length + (localStorage.getItem(SNAP_KEY) || '').length) * 2 / 1024); },
    snapshots() { return lsGet(SNAP_KEY, []); },
    writeSnapshots(arr) {
      while (arr.length) { try { localStorage.setItem(SNAP_KEY, JSON.stringify(arr)); return true; } catch (e) { arr.shift(); } }
      localStorage.removeItem(SNAP_KEY); return false;
    },
    snapshot(kind, reason, data) {
      let arr = this.snapshots();
      arr.push({ id: uid(), ts: new Date().toISOString(), kind, reason, data: data || clone(this.data) });
      const auto = arr.filter(s => s.kind === 'auto').slice(-MAX_AUTO_SNAPS);
      const man = arr.filter(s => s.kind !== 'auto').slice(-MAX_MANUAL_SNAPS);
      arr = [...auto, ...man].sort((a, b) => a.ts.localeCompare(b.ts));
      this.writeSnapshots(arr);
    },
    /* Eén keer per dag: bewaar de stand van vóór de eerste wijziging van vandaag. */
    dailySnapshot() {
      if (this.data.lastSnapshot === today() || !this.items().length) return;
      this.snapshot('auto', 'Automatisch (dagelijks)');
      this.data.lastSnapshot = today(); this.write();
    },
  };

  /* Alleen berichten van de eigen site accepteren (oudere Outlook-versies geven geen herkomst mee; die regelt Office zelf) */
  const ownOrigin = a => !a || a.origin == null || a.origin === '' || a.origin === location.origin;
  /* Berichten tussen paneel en groot venster (dat heeft in de nieuwe Outlook eigen opslag). In stukken, i.v.m. maximale berichtgrootte. */
  function sendChunked(send, msg) {
    const text = JSON.stringify(msg); const id = uid(); const n = Math.max(1, Math.ceil(text.length / CHUNK));
    try { for (let i = 0; i < n; i++) send(JSON.stringify({ type: 'chunk', id, i, n, part: text.slice(i * CHUNK, (i + 1) * CHUNK) })); return true; }
    catch (e) { console.warn('bericht versturen', e); return false; }
  }
  const chunkBuf = {};
  function receiveChunked(raw, onMsg) {
    let m; try { m = JSON.parse(raw); } catch (e) { return; }
    if (m.type !== 'chunk') { onMsg(m); return; }
    const b = chunkBuf[m.id] = chunkBuf[m.id] || { parts: [], got: 0 };
    if (b.parts[m.i] == null) { b.parts[m.i] = m.part; b.got++; }
    if (b.got === m.n) { delete chunkBuf[m.id]; try { onMsg(JSON.parse(b.parts.join(''))); } catch (e) { console.warn(e); } }
  }

  function notifyChanged() {
    if (MODE === 'dialog') sendChunked(m => Office.context.ui.messageParent(m), { type: 'data', data: Store.data });
  }


  /* ------------------------------------------------------------------ */
  /* Synchronisatie via je mailbox (roamingSettings, max. 32 kB)          */
  /* Zo staat je overzicht ook in Outlook op het web en op andere pc's.   */
  /* ------------------------------------------------------------------ */
  const SYNC_KEY = 'mo.sync', SYNC_PREF = 'mijnOpvolging.sync', SYNC_LIMIT = 30000;
  const Sync = {
    info: lsGet('mijnOpvolging.syncInfo', { last: null, size: 0, level: 0, error: null }),
    timer: null, busy: false,
    rs() { try { return (window.Office && Office.context && Office.context.roamingSettings) || null; } catch (e) { return null; } },
    available() { return MODE !== 'dialog' && !!this.rs(); },
    enabled() { return this.available() && lsGet(SYNC_PREF, true) !== false; },
    async pack(obj) {
      const json = JSON.stringify(obj);
      if (!window.CompressionStream) return 'j:' + json;
      const buf = new Uint8Array(await new Response(new Blob([json]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer());
      let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
      return 'z:' + btoa(bin);
    },
    async unpack(str) {
      if (!str || typeof str !== 'string') return null;
      if (str.startsWith('j:')) return JSON.parse(str.slice(2));
      if (!str.startsWith('z:') || !window.DecompressionStream) return null;
      const bin = atob(str.slice(2)); const buf = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
      return JSON.parse(await new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text());
    },
    /* Hoe hoger het niveau, hoe minder er meegaat (alles blijft wel op deze pc) */
    compact(level) {
      const month = Date.now() - 30 * 86400000;
      const logN = [40, 12, 4, 0][level];
      const items = {};
      for (const it of Store.items()) {
        if (it.status === 'afgerond' && level >= 1 && new Date(it.doneAt || it.updated || 0).getTime() < month) continue;
        if (it.status === 'afgerond' && level >= 2) continue;
        const c = Object.assign({}, it);
        c.log = (it.log || []).slice(0, logN);
        c.itemIds = [...new Set([it.mainItemId, it.replyItemId, ...(it.itemIds || []).slice(-3)].filter(Boolean))];
        items[it.id] = c;
      }
      const del = {}; const cutoff = Date.now() - 90 * 86400000;
      for (const [id, ts] of Object.entries(Store.data.deleted || {})) if (new Date(ts).getTime() > cutoff) del[id] = ts;
      return { v: 1, ts: new Date().toISOString(), statuses: Store.data.statuses, statusesUpdated: Store.data.statusesUpdated || null, del, items };
    },
    schedule() { if (!this.enabled()) return; clearTimeout(this.timer); this.timer = setTimeout(() => this.push(), 1500); },
    async push() {
      if (!this.enabled() || this.busy) return; this.busy = true;
      try {
        let str = '', level = 0;
        for (; level <= 3; level++) { str = await this.pack(this.compact(level)); if (str.length <= SYNC_LIMIT) break; }
        if (str.length > SYNC_LIMIT) throw new Error('te groot');
        const rs = this.rs(); rs.set(SYNC_KEY, str);
        await pa(cb => rs.saveAsync(cb));
        this.info = { last: new Date().toISOString(), size: str.length, level, error: null };
      } catch (e) { console.warn('sync', e); this.info = Object.assign({}, this.info, { error: String((e && e.message) || e) }); }
      lsSet('mijnOpvolging.syncInfo', this.info); this.busy = false;
    },
    /* Gegevens uit je mailbox samenvoegen met deze pc */
    async pull() {
      if (!this.enabled()) return 0;
      let remote; try { remote = await this.unpack(this.rs().get(SYNC_KEY)); } catch (e) { console.warn('sync lezen', e); return 0; }
      if (!remote || !remote.items) return 0;
      const d = Store.data; let changed = 0;
      d.deleted = Object.assign({}, remote.del || {}, d.deleted || {});
      for (const [id, ts] of Object.entries(d.deleted)) { const it = d.items[id]; if (it && (it.updated || '') <= ts) { delete d.items[id]; changed++; } }
      if (remote.statuses && (remote.statusesUpdated || '') > (d.statusesUpdated || '')) { d.statuses = remote.statuses; d.statusesUpdated = remote.statusesUpdated; changed++; }
      for (const r of Object.values(remote.items)) { r.type = TYPE_MIGRATE[r.type] || r.type; slimItem(r); }
      for (const r of Object.values(remote.items)) {
        if (d.deleted[r.id] && d.deleted[r.id] >= (r.updated || '')) continue;
        const cur = d.items[r.id];
        if (!cur) { d.items[r.id] = r; changed++; continue; }
        if ((r.updated || '') === (cur.updated || '') && (r.log || []).every(e => (cur.log || []).some(x => x.id === e.id))) continue;
        const newer = (r.updated || '') > (cur.updated || '') ? r : cur, other = newer === r ? cur : r;
        const ids = new Set(); const log = [];
        for (const e of [...(cur.log || []), ...(r.log || [])]) if (!ids.has(e.id)) { ids.add(e.id); log.push(e); }
        if (other.note && other.note.text && (!newer.note || newer.note.id !== other.note.id) && !ids.has(other.note.id)) log.push(Object.assign({ kind: 'note' }, other.note));
        log.sort((a, b) => b.ts.localeCompare(a.ts));
        const m = Object.assign({}, newer, { log, itemIds: [...new Set([...(cur.itemIds || []), ...(r.itemIds || [])])] });
        if (JSON.stringify(m) !== JSON.stringify(cur)) { d.items[r.id] = m; changed++; }
      }
      if (changed) { migrate(d); rebuildStatus(); localStorage.setItem(STORE_KEY, JSON.stringify(d)); }
      this.info = Object.assign({}, this.info, { pulled: new Date().toISOString() }); lsSet('mijnOpvolging.syncInfo', this.info);
      this.schedule();
      return changed;
    },
  };
  window.MO_SYNC = Sync;

  /* ------------------------------------------------------------------ */
  /* Back-up, herstel en export                                          */
  /* ------------------------------------------------------------------ */
  /* Back-upbestand controleren voordat het teruggezet kan worden: alleen gewone gegevens, juiste soorten velden,
     geen gevaarlijke sleutels (zoals __proto__). Wat niet klopt, wordt overgeslagen. */
  const BAD_KEYS = new Set(['__proto__', 'constructor', 'prototype']);
  function cleanBackupData(input) {
    const deep = (v, depth) => {
      if (depth > 8) return null;
      if (Array.isArray(v)) return v.slice(0, 5000).map(x => deep(x, depth + 1));
      if (v && typeof v === 'object') { const o = {}; for (const [k, x] of Object.entries(v)) if (!BAD_KEYS.has(k)) o[k] = deep(x, depth + 1); return o; }
      if (typeof v === 'string') return v.slice(0, 20000);
      return typeof v === 'number' && isFinite(v) || typeof v === 'boolean' || v === null ? v : null;
    };
    const d = deep(input, 0) || {};
    const isStr = v => typeof v === 'string';
    const items = {}; let dropped = 0;
    for (const [k, it] of Object.entries(d.items || {})) {
      if (!it || typeof it !== 'object' || Array.isArray(it) || !isStr(it.id) || it.id !== k || !isStr(it.subject)) { dropped++; continue; }
      it.status = it.status === 'afgerond' ? 'afgerond' : 'open';
      if (!isStr(it.type)) it.type = 'actie';
      it.log = Array.isArray(it.log) ? it.log.filter(e => e && typeof e === 'object' && !Array.isArray(e) && isStr(e.ts) && !isNaN(Date.parse(e.ts)) && isStr(e.kind) && isStr(e.text)) : [];
      it.seenReplies = Array.isArray(it.seenReplies) ? it.seenReplies.filter(isStr).slice(-40) : []; slimItem(it);
      it.contacts = Array.isArray(it.contacts) ? it.contacts.filter(c => c && typeof c === 'object').map(c => ({ name: isStr(c.name) ? c.name : '', email: isStr(c.email) ? c.email : '' })) : [];
      it.itemIds = Array.isArray(it.itemIds) ? it.itemIds.filter(isStr) : [];
      for (const f of ['mainItemId', 'replyItemId', 'conversationId', 'mailDate', 'doneAt', 'created', 'updated', 'direction', 'role', 'catSynced']) if (it[f] != null && !isStr(it[f])) it[f] = null;
      if (!isStr(it.delegatedTo)) it.delegatedTo = '';
      if (it.deadline != null && !(isStr(it.deadline) && /^\d{4}-\d{2}-\d{2}$/.test(it.deadline))) it.deadline = null;
      if (it.note != null && !(typeof it.note === 'object' && !Array.isArray(it.note) && isStr(it.note.text))) it.note = null;
      if (it.mailCats != null && (typeof it.mailCats !== 'object' || Array.isArray(it.mailCats))) it.mailCats = {};
      items[k] = it;
    }
    d.items = items;
    if (Array.isArray(d.statuses)) {
      d.statuses = d.statuses.filter(st => st && typeof st === 'object' && isStr(st.key) && /^[a-z0-9_-]{1,40}$/i.test(st.key) && isStr(st.label) && isStr(st.cat))
        .map(st => Object.assign(st, { color: /^Preset\d{1,2}$/.test(st.color) ? st.color : 'Preset12', days: typeof st.days === 'number' ? Math.max(0, Math.min(60, Math.round(st.days))) : 0 }));
    } else delete d.statuses;
    if (d.deleted != null) { const del = {}; if (typeof d.deleted === 'object' && !Array.isArray(d.deleted)) for (const [k, v] of Object.entries(d.deleted)) if (isStr(v)) del[k] = v; d.deleted = del; }
    for (const f of ['lastBackup', 'lastSnapshot', 'updated', 'statusesUpdated']) if (d[f] != null && !isStr(d[f])) d[f] = null;
    return { data: d, dropped };
  }
  const Backup = {
    build() { return JSON.stringify({ app: 'mijn-opvolging', format: DATA_VERSION, exported: new Date().toISOString(), data: Store.data }, null, 1); },
    fileName() { return `mijn-opvolging-backup-${today()}.json`; },
    markDone() { Store.data.lastBackup = new Date().toISOString(); Store.write(); },
    parse(text) {
      let o; try { o = JSON.parse(text); } catch (e) { throw new Error(t('Dit is geen geldig back-upbestand (geen JSON).')); }
      if (!o || o.app !== 'mijn-opvolging' || !o.data || typeof o.data !== 'object' || !o.data.items || typeof o.data.items !== 'object' || Array.isArray(o.data.items)) throw new Error(t('Dit bestand is geen back-up van Mijn opvolging.'));
      const c = cleanBackupData(o.data);
      o.data = migrate(c.data); o.dropped = c.dropped;
      o.exported = typeof o.exported === 'string' && !isNaN(Date.parse(o.exported)) ? o.exported : null;
      return o;
    },
    summary(data) {
      const items = Object.values(data.items || {});
      const notes = items.reduce((n, i) => n + (i.log || []).filter(e => e.kind === 'note').length + ((i.note && i.note.text) ? 1 : 0), 0);
      return { items: items.length, open: items.filter(i => i.status !== 'afgerond').length, notes };
    },
    replace(data) {
      Store.snapshot('manual', 'Voor herstel'); const keep = Store.data.lastBackup;
      Store.data = migrate(clone(data)); Store.data.lastBackup = keep; Store.data.lastSnapshot = today(); rebuildStatus(); return Store.save();
    },
    merge(data) {
      Store.snapshot('manual', 'Voor samenvoegen');
      data = migrate(clone(data));
      for (const st of data.statuses || []) if (!Store.data.statuses.some(x => x.key === st.key)) Store.data.statuses.push(st);
      rebuildStatus();
      for (const it of Object.values(data.items || {})) {
        const cur = Store.data.items[it.id];
        if (!cur) { Store.data.items[it.id] = it; continue; }
        const newer = (it.updated || '') > (cur.updated || '') ? it : cur;
        const other = newer === it ? cur : it;
        const ids = new Set(); const log = [];
        for (const e of [...(cur.log || []), ...(it.log || [])]) { if (!ids.has(e.id)) { ids.add(e.id); log.push(e); } }
        if (other.note && other.note.text && (!newer.note || newer.note.id !== other.note.id) && !ids.has(other.note.id)) log.push(Object.assign({ kind: 'note' }, other.note));
        log.sort((a, b) => b.ts.localeCompare(a.ts));
        newer.log = log; newer.itemIds = [...new Set([...(cur.itemIds || []), ...(it.itemIds || [])])];
        Store.data.items[it.id] = newer;
      }
      return Store.save();
    },
  };
  /* Waarschuwing voordat bedrijfsgegevens de add-in verlaten (back-up downloaden of kopiëren) */
  const confirmSensitive = action => ask(h('div', null, h('p', null, h('b', null, t('Let op: bedrijfsgegevens'))), h('p', null, t('De back-up bevat bedrijfsgegevens: onderwerpen, namen, opmerkingen en logboeken. Bewaar het alleen op je werk-OneDrive of je werk-pc, nooit op een privé-locatie, usb-stick of in privé-mail.'))),
    { title: action, ok: t('Ik begrijp het, doorgaan') });
  function download(name, text, mime) {
    try {
      const blob = new Blob([text], { type: mime });
      const a = h('a', { href: URL.createObjectURL(blob), download: name, style: 'display:none' });
      document.body.append(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 3000);
      return true;
    } catch (e) { console.error(e); return false; }
  }
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (e) { /* val terug */ }
    const ta = h('textarea', { style: 'position:fixed;left:-9999px;top:0' }); ta.value = text; document.body.append(ta); ta.select();
    let ok = false; try { ok = document.execCommand('copy'); } catch (e) { ok = false; } ta.remove(); return ok;
  }

  /* ------------------------------------------------------------------ */
  /* Outlook (Office.js)                                                 */
  /* ------------------------------------------------------------------ */
  const mb = () => (window.Office && Office.context && Office.context.mailbox) || null;
  /* Office-aanroep als belofte; met time-out, zodat een call die nooit antwoordt niets blokkeert. */
  const pa = (fn, ms) => new Promise((res, rej) => {
    let klaar = false;
    const tm = setTimeout(() => { if (!klaar) { klaar = true; rej(new Error('time-out')); } }, ms || 12000);
    try { fn(r => { if (klaar) return; klaar = true; clearTimeout(tm); if (r.status === Office.AsyncResultStatus.Succeeded) res(r.value); else rej(r.error); }); }
    catch (e) { if (!klaar) { klaar = true; clearTimeout(tm); rej(e); } }
  });
  const hasSet = v => { try { return Office.context.requirements.isSetSupported('Mailbox', v); } catch (e) { return false; } };
  const OUR_CATS = () => [...Object.values(STATUS).flatMap(s => [s.cat, ...(s.oldCats || [])]), DONE.cat, ...(DONE.oldCats || []), ...Object.keys(LEGACY_CATS)];

  async function loadCategoryColors() {
    const m = mb(); if (!m || !hasSet('1.8') || !m.masterCategories) return null;
    const list = await pa(cb => m.masterCategories.getAsync(cb)).catch(() => null);
    if (!list) return null;
    const map = {}; for (const c of list) map[c.displayName] = String(c.color || '');
    lsSet(COLOR_KEY, map);
    return list;
  }
  /* Maakt de categorie in je Outlook-categorielijst (die van jou is: blijft staan als je de add-in verwijdert).
     Bestaat hij al, dan blijft jouw kleur. Geeft true als de categorie (nu) bestaat. */
  async function ensureCategory(name, preset) {
    const m = mb(); if (!m || !m.masterCategories || !hasSet('1.8')) return true;
    const list = await loadCategoryColors();
    if (!list || list.some(c => c.displayName === name)) return true;
    try { await pa(cb => m.masterCategories.addAsync([{ displayName: name, color: Office.MailboxEnums.CategoryColor[preset] || Office.MailboxEnums.CategoryColor.Preset12 }], cb)); }
    catch (e) { console.warn('categorie toevoegen', e); return false; }
    await loadCategoryColors(); return true;
  }
  /* Kleur van een bestaande categorie wijzigen. Outlook kent geen "wijzig", dus: uit de lijst halen en
     met de nieuwe kleur terugzetten. De categorie op je mails blijft staan (zelfde naam). */
  async function recolorCategory(name, preset) {
    const m = mb(); if (!m || !m.masterCategories || !m.masterCategories.removeAsync) return false;
    const color = Office.MailboxEnums.CategoryColor[preset] || preset;
    try {
      await pa(cb => m.masterCategories.removeAsync([name], cb));
      await pa(cb => m.masterCategories.addAsync([{ displayName: name, color }], cb));
    } catch (e) {
      console.warn('kleur wijzigen', e);
      try { await pa(cb => m.masterCategories.addAsync([{ displayName: name, color }], cb)); } catch (e2) { /* bestond nog */ }
      await loadCategoryColors(); return false;
    }
    await loadCategoryColors(); return true;
  }
  async function currentCats() {
    const m = mb(); const item = m && m.item; if (!item || !item.categories || !hasSet('1.8')) return [];
    try { return ((await pa(cb => item.categories.getAsync(cb))) || []).map(c => c.displayName); } catch (e) { return []; }
  }
  /* Welke status hoort bij de categorieën op de mail? 'done' | statuskey | null */
  function statusFromCats(cats) {
    if (cats.includes(DONE.cat)) return 'done';
    for (const [k, s] of Object.entries(STATUS)) if (cats.includes(s.cat)) return k;
    for (const [n, k] of Object.entries(LEGACY_CATS)) if (cats.includes(n)) return k;
    return null;
  }
  /* Zet de categorie op de geopende mail: want = statuskey | 'done' | null (alles van ons weg). */
  async function syncCategory(want) {
    const m = mb(); const item = m && m.item; if (!item || !item.categories || !hasSet('1.8')) return false;
    try {
      const wantCat = want === 'done' ? DONE.cat : want ? S(want).cat : null;
      const cur = await currentCats();
      const remove = cur.filter(n => OUR_CATS().includes(n) && n !== wantCat);
      if (remove.length) await pa(cb => item.categories.removeAsync(remove, cb));
      let added = false;
      if (wantCat && !cur.includes(wantCat)) {
        if (await ensureCategory(wantCat, want === 'done' ? DONE.color : S(want).color)) { await pa(cb => item.categories.addAsync([wantCat], cb)); added = true; }
      }
      state.ctxCats = cur.filter(n => !remove.includes(n)).concat(added ? [wantCat] : []);
      return true;
    } catch (e) { console.warn('categorie', e); return false; }
  }
  async function applyCat(it) {
    const want = it ? itemKey(it) : null;
    const ok = await syncCategory(want);
    if (!ok || !it || !Store.get(it.id)) return;
    let ch = false; const id = state.ctx && !state.ctx.compose && state.ctx.itemId;
    if (it.catSynced !== want) { it.catSynced = want; ch = true; }
    if (id) { const mc = it.mailCats = it.mailCats || {}; if (mc[id] !== want) { delete mc[id]; mc[id] = want; const ks = Object.keys(mc); if (ks.length > 6) delete mc[ks[0]]; ch = true; } }
    if (ch) Store.write();
  }
  async function readCustomKey(item) {
    try { const props = await pa(cb => item.loadCustomPropertiesAsync(cb)); return { props, key: props.get(PROP_KEY) || null }; }
    catch (e) { return { props: null, key: null }; }
  }
  /* Echte aankomsttijd van de mail in Outlook: bovenste "Received:"-regel in de mailheaders (anders "Date:"). Niet het moment waarop je hem in de add-in zet. */
  function parseArrival(raw, sent) {
    const lines = String(raw || '').replace(/\r?\n[ \t]+/g, ' ').split(/\r?\n/);
    let when = NaN;
    if (!sent) { const r = lines.find(l => /^received:/i.test(l)); if (r && r.includes(';')) when = Date.parse(r.slice(r.lastIndexOf(';') + 1).trim()); }
    if (isNaN(when)) { const d = lines.find(l => /^date:/i.test(l)); if (d) when = Date.parse(d.slice(5).trim()); }
    return !isNaN(when) && when < Date.now() + 864e5 ? new Date(when).toISOString() : null;
  }
  async function arrivalOf(item, sent) {
    if (!item || typeof item.getAllInternetHeadersAsync !== 'function') return null;
    try { return parseArrival(await pa(cb => item.getAllInternetHeadersAsync(cb)), sent); } catch (e) { return null; }
  }
  async function readContext() {
    const m = mb(); const item = m && m.item; if (!item) return null;
    const me = ((m.userProfile && m.userProfile.emailAddress) || '').toLowerCase();
    const { key } = await readCustomKey(item);
    if (MODE === 'compose') {
      const subject = await pa(cb => item.subject.getAsync(cb)).catch(() => '');
      const to = await pa(cb => item.to.getAsync(cb)).catch(() => []);
      return { compose: true, subject, to: to || [], conversationId: item.conversationId || null, key, me, itemId: null, isSent: true, date: new Date().toISOString() };
    }
    const from = item.from || item.sender || {};
    const created = item.dateTimeCreated instanceof Date ? item.dateTimeCreated : new Date(item.dateTimeCreated || Date.now());
    const isSent = (from.emailAddress || '').toLowerCase() === me;
    return {
      compose: false, itemId: item.itemId, conversationId: item.conversationId || null, subject: item.subject || '',
      from, to: item.to || [], cc: item.cc || [], date: created.toISOString(), received: await arrivalOf(item, isSent), isSent, key, me,
    };
  }
  function openMail(itemId) {
    if (!itemId) { toast('Deze mail is nog niet gekoppeld. Open hem één keer vanuit Outlook.', true); return; }
    if (MODE === 'dialog') { Office.context.ui.messageParent(JSON.stringify({ type: 'open', itemId })); return; }
    try { mb().displayMessageForm(itemId); }
    catch (e) { toast('Kon de mail niet openen. Is hij verplaatst of verwijderd?', true); }
  }
  function openDialog(onClose) {
    const url = location.origin + location.pathname.replace(/[^/]*$/, 'app.html') + '?mode=dialog&theme=' + (document.documentElement.dataset.theme || 'light') + '&lang=' + LANG + '&folder=' + folderOfCtx(state.ctx);
    Office.context.ui.displayDialogAsync(url, { height: 85, width: 80, displayInIframe: false, promptBeforeOpen: false }, r => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { toast('Kon het grote venster niet openen.', true); if (onClose) onClose(); return; }
      const dlg = r.value; OPEN_DLG = dlg;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, a => ownOrigin(a) && receiveChunked(a.message, msg => {
        if (msg.type === 'open') openMail(msg.itemId);
        if (msg.type === 'body' && msg.itemId && dlg.messageChild) {
          loadBody(msg.itemId).then(b => b, e => ({ error: String((e && e.message) || e) }))
            .then(b => sendChunked(m => dlg.messageChild(m), { type: 'body', itemId: msg.itemId, body: b }));
        }
        if (msg.type === 'hello') {
          if (!dlg.messageChild) { toast('Deze Outlook-versie kan het grote venster niet vullen. Gebruik het overzicht in het paneel.', true); return; }
          sendChunked(m => dlg.messageChild(m), { type: 'data', data: Store.data, colors: lsGet(COLOR_KEY, {}) });
          /* kleuren nog eens vers uit Outlook en doorsturen (jouw instellingen) */
          loadCategoryColors().then(l => { if (l && dlg.messageChild) sendChunked(m => dlg.messageChild(m), { type: 'colors', colors: lsGet(COLOR_KEY, {}) }); }).catch(() => {});
        }
        if (msg.type === 'data' && msg.data && msg.data.items) {
          Store.load(); Store.dailySnapshot();
          const keep = { lastBackup: Store.data.lastBackup, lastSnapshot: Store.data.lastSnapshot };
          Store.data = Object.assign(msg.data, keep); rebuildStatus(); Store.save(); render(); schedulePurge(3000);
        }
      }));
      dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { OPEN_DLG = null; Store.load(); render(); if (onClose) onClose(); });
    });
  }

  /* ------------------------------------------------------------------ */
  /* Koppelen van mails aan items                                        */
  /* ------------------------------------------------------------------ */
  function newItem(ctx, type) {
    const sent = ctx.compose || ctx.isSent;
    const src = sent ? (ctx.to || []) : [ctx.from];
    const contacts = src.filter(c => c && (c.emailAddress || c.displayName)).map(c => ({ name: c.displayName || c.emailAddress, email: (c.emailAddress || '').toLowerCase() }));
    return {
      id: uid(), type, status: 'open', subject: ctx.subject || '(geen onderwerp)', direction: sent ? 'verstuurd' : 'ontvangen',
      contacts, mailDate: ctx.received || ctx.date || new Date().toISOString(), rc: ctx.received ? 1 : 0, deadline: null, conversationId: ctx.conversationId || null,
      itemIds: ctx.itemId ? [ctx.itemId] : [], mainItemId: ctx.itemId || null, replyItemId: null, note: null, delegatedTo: '',
      role: roleOf(ctx), log: [], created: new Date().toISOString(), updated: null, doneAt: null,
    };
  }
  /* Map-soort: verzonden, aan mij (Postvak IN) of CC */
  function roleOf(ctx) {
    if (ctx.compose || ctx.isSent) return 'sent';
    const me = ctx.me || '';
    const inList = l => (l || []).some(c => (c.emailAddress || '').toLowerCase() === me);
    if (inList(ctx.to)) return 'to';
    if (inList(ctx.cc)) return 'cc';
    return 'to';
  }
  const REPLY_ACT_KEY = 'mijnOpvolging.replyAct2';   // v1.26: standaard uit; een status verandert alleen als jij erop klikt
  const AUTO_CAT_KEY = 'mijnOpvolging.autoCat';   /* mail met status-categorie vanzelf toevoegen (standaard uit) */
  /* Status na een ontvangen antwoord: Actie (of de eerste status die niet wacht) */
  const replyTarget = () => (STATUS.actie && !STATUS.actie.hidden ? 'actie' : (visibleStatuses().find(st => !st.waits && st.days) || {}).key);
  const roleOfItem = it => it.role || (it.direction === 'verstuurd' ? 'sent' : 'to');
  function addLog(it, kind, text, extra) { if (kind !== 'note') return; it.log = it.log || []; it.log.unshift(Object.assign({ id: uid(), ts: new Date().toISOString(), kind, text }, extra || {})); }
  const sortLog = it => it.log.sort((a, b) => b.ts.localeCompare(a.ts));

  function findForMail(ctx) {
    if (!ctx) return null;
    const items = Store.items();
    if (ctx.key && Store.get(ctx.key)) return Store.get(ctx.key);
    if (ctx.conversationId) { const m = items.find(i => i.conversationId === ctx.conversationId); if (m) return m; }
    if (ctx.itemId) { const m = items.find(i => (i.itemIds || []).includes(ctx.itemId)); if (m) return m; }
    const s = normSubj(ctx.subject);
    if (!s) return null;
    if (!ctx.compose && !ctx.isSent && ctx.from) {
      const f = (ctx.from.emailAddress || '').toLowerCase();
      const m = items.find(i => S(i.type).waits && i.status === 'open' && !i.conversationId && normSubj(i.subject) === s && (i.contacts || []).some(c => c.email === f));
      if (m) return m;
    }
    if (!ctx.compose && ctx.isSent) {
      const m = items.find(i => i.direction === 'verstuurd' && !i.mainItemId && !i.conversationId && normSubj(i.subject) === s);
      if (m) return m;
    }
    return null;
  }

  /* Onderwerp of ontvangers ontbreken (bijv. opgeslagen voordat ze ingevuld waren)? Vul ze aan vanuit de mail. */
  const NO_SUBJ = s => !s || s === '(geen onderwerp)';
  function contactsOf(list) { return (list || []).filter(c => c && (c.emailAddress || c.displayName)).map(c => ({ name: c.displayName || c.emailAddress, email: (c.emailAddress || '').toLowerCase() })); }
  function repairFromMail(it, m) {
    let ch = false;
    if (NO_SUBJ(it.subject) && m.subject) { it.subject = m.subject; ch = true; }
    if (!(it.contacts || []).length) {
      const c = contactsOf(it.direction === 'verstuurd' ? m.to : [m.from]);
      if (c.length) { it.contacts = c; ch = true; }
    }
    return ch;
  }
  /* Op de achtergrond: lege onderwerpen/namen aanvullen door de mail zelf even te laden */
  async function repairItems() {
    const m = mb(); if (!m || typeof m.loadItemByIdAsync !== 'function' || !hasSet('1.15')) return;
    /* mails die van Opmerking naar Actie gingen: categorie op de mail meeveranderen */
    for (const it of Store.items().filter(i => i.catFix).slice(0, 30)) {
      const ids = [...new Set([it.mainItemId, ...Object.keys(it.mailCats || {})].filter(Boolean))];
      let ok = true; for (const id of ids) if (!(await setCatOnMail(id, itemKey(it)))) ok = false;
      const cur = Store.get(it.id); if (cur) { delete cur.catFix; Store.put(cur); }
      void ok;
    }
    /* vervallen categorie ("Opmerking") uit je Outlook-categorielijst halen */
    const drop = (Store.data.dropCats || []).filter(c => !Object.values(STATUS).some(st => st.cat === c) && c !== DONE.cat);
    if (drop.length && m.masterCategories && m.masterCategories.removeAsync && !Store.items().some(i => i.catFix)) {
      try { await pa(cb => m.masterCategories.removeAsync(drop, cb)); } catch (e) { console.warn('categorie verwijderen', e); }
      Store.data.dropCats = []; Store.save(); loadCategoryColors().catch(() => {});
    }
    /* bestaande mails: echte aankomsttijd uit de mailheaders halen (rc: 1 = klaar, negatief = mislukt) */
    for (const it of Store.items().filter(i => i.mainItemId && i.rc !== 1 && !(i.rc <= -3)).slice(0, 15)) {
      const run = async () => {
        const mi = await pa(cb => m.loadItemByIdAsync(it.mainItemId, cb));
        try { return await arrivalOf(mi, it.direction === 'verstuurd'); }
        finally { if (mi.unloadAsync) { try { await pa(cb => mi.unloadAsync(cb)); } catch (e) { /* */ } } }
      };
      const p = loadChain.then(run, run); loadChain = p.catch(() => {});
      let when = null; try { when = await p; } catch (e) { /* mail niet (meer) te laden */ }
      const cur = Store.get(it.id); if (!cur) continue;
      if (when) { cur.mailDate = when; cur.rc = 1; } else cur.rc = Math.min(0, cur.rc || 0) - 1;
      Store.put(cur);
    }
    const todo = Store.items().filter(i => i.mainItemId && (NO_SUBJ(i.subject) || !(i.contacts || []).length)).slice(0, 20);
    let n = 0;
    for (const it of todo) {
      const run = async () => {
        const mi = await pa(cb => m.loadItemByIdAsync(it.mainItemId, cb));
        try { return { subject: mi.subject || '', to: mi.to || [], from: mi.from || mi.sender || null }; }
        finally { if (mi.unloadAsync) { try { await pa(cb => mi.unloadAsync(cb)); } catch (e) { /* */ } } }
      };
      const p = loadChain.then(run, run); loadChain = p.catch(() => {});
      try { const info = await p; const cur = Store.get(it.id); if (cur && repairFromMail(cur, info)) { Store.put(cur); n++; } } catch (e) { /* mail niet (meer) te laden */ }
    }
    if (n) render();
  }
  /* Werk een gevonden item bij met wat we nu over de mail weten. */
  async function processMail() {
    const ctx = state.ctx; if (!ctx || ctx.compose) { state.ctxCats = ctx && ctx.compose ? await currentCats() : []; return null; }
    state.ctxCats = await currentCats();
    let it = findForMail(ctx);
    /* Categorie gezet met Outlook zelf (lint, rechtermuisklik, snelle stap)? Dan komt de mail vanzelf in je overzicht. */
    if (!it) {
      const cs = statusFromCats(state.ctxCats);
      if (!cs || cs === 'done' || !ctx.itemId || MODE !== 'read' || !lsGet(AUTO_CAT_KEY, false)) return null;
      it = newItem(ctx, cs); it.deadline = defaultDeadline(cs); it.catSynced = cs; it.mailCats = { [ctx.itemId]: cs };
      addLog(it, 'created', `Toegevoegd via categorie in Outlook: ${S(cs).label}`);
      if (it.deadline) addLog(it, 'deadline', `Deadline: ${fmtDate(it.deadline)}`);
      Store.put(it); state.form = null;
      if (!state.ctxCats.includes(S(cs).cat)) await applyCat(it);   /* oude categorie (bv. "Wacht op info") → huidige */
      return it;
    }
    let changed = repairFromMail(it, ctx);
    if (!ctx.isSent && it.direction === 'ontvangen' && (!it.role || ctx.itemId === it.mainItemId)) { const r = roleOf(ctx); if (it.role !== r) { it.role = r; changed = true; } }
    if (ctx.conversationId && !it.conversationId) { it.conversationId = ctx.conversationId; changed = true; }
    if (ctx.itemId && !(it.itemIds || []).includes(ctx.itemId)) { it.itemIds = [...(it.itemIds || []), ctx.itemId]; changed = true; }
    if (ctx.received && ctx.itemId && ctx.itemId === it.mainItemId && (it.mailDate !== ctx.received || it.rc !== 1)) { it.mailDate = ctx.received; it.rc = 1; changed = true; }
    if (ctx.itemId && !it.mainItemId && ((ctx.isSent && it.direction === 'verstuurd') || (!ctx.isSent && it.direction === 'ontvangen'))) { it.mainItemId = ctx.itemId; changed = true; }
    /* Nieuwe mail van iemand anders in dit gesprek */
    const fresh = !ctx.isSent && ctx.itemId && ctx.date > it.created && !(it.seenReplies || []).includes(ctx.itemId);
    if (fresh) {
      const who = (ctx.from && (ctx.from.displayName || ctx.from.emailAddress)) || 'onbekend';
      const waits = S(it.type).waits && it.status === 'open';
      it.seenReplies = [...(it.seenReplies || []), ctx.itemId].slice(-40);
      addLog(it, waits ? 'reply' : 'mail', waits ? `Antwoord ontvangen van ${who}` : `Nieuwe mail van ${who} in dit gesprek`, { ref: ctx.itemId, ts: ctx.date });
      sortLog(it);
      if (waits) {
        it.replyItemId = ctx.itemId; it.replyReceived = true;
        const tgt = replyTarget();
        if (lsGet(REPLY_ACT_KEY, false) && tgt && tgt !== it.type) {        /* de bal ligt nu bij jou */
          addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(tgt).label}`); it.type = tgt;
          if (autoDeadline()) { const d = addWorkdays(1); if (it.deadline !== d) { it.deadline = d; addLog(it, 'deadline', `Deadline ingesteld: ${fmtDate(d)}`); } }
          it.replyPending = true;
        }
      }
      changed = true;
    }
    /* Categorie gewijzigd buiten de add-in om (bijvoorbeeld met een snelle stap)? Dan nemen we die over. */
    const catStatus = statusFromCats(state.ctxCats);
    const prevCat = it.mailCats ? it.mailCats[ctx.itemId] : it.catSynced;   /* wat de add-in op déze mail zette */
    if (catStatus && prevCat !== undefined && catStatus !== prevCat && catStatus !== itemKey(it)) {
      if (catStatus === 'done') { it.status = 'afgerond'; it.doneAt = new Date().toISOString(); addLog(it, 'done', 'Afgerond (via categorie in Outlook)'); }
      else {
        if (it.status === 'afgerond') { it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend (via categorie in Outlook)'); }
        if (it.type !== catStatus) { addLog(it, 'type', `Status gewijzigd via categorie: ${S(it.type).label} → ${S(catStatus).label}`); it.type = catStatus; }
      }
      changed = true;
    }
    if (changed) Store.put(it);
    /* Een andere mail uit hetzelfde gesprek (bv. een antwoord) krijgt NIET vanzelf de categorie: alleen mails waar jij zelf een status op zette. */
    const bekend = !ctx.itemId || ctx.compose || ctx.itemId === it.mainItemId || (it.replyPending && ctx.itemId === it.replyItemId) || (it.mailCats && ctx.itemId in it.mailCats) || (!it.mainItemId && !it.mailCats);
    if (bekend) await applyCat(it);
    if (it.status === 'afgerond') schedulePurge(changed ? 7000 : 1500);
    return it;
  }

  /* ------------------------------------------------------------------ */
  /* Afgerond = uit de add-in (scheelt opslag); de mail houdt in Outlook  */
  /* de categorie Afgerond. Eerst de categorie zetten, dan pas weghalen.  */
  /* ------------------------------------------------------------------ */
  const KEEP_DONE_KEY = 'mijnOpvolging.keepDone';
  const PANE_PREVIEW_KEY = 'mijnOpvolging.panePreview';   // zijpaneel: mailvoorbeeld onder het detail (standaard aan)
  const SORT_KEY = 'mijnOpvolging.sort';   // overzicht: 'deadline' (standaard) of 'ontvangen'
  const NOTE_LIST_KEY = 'mijnOpvolging.listNote';   // zijpaneel: opmerking in de lijst tonen (standaard aan)
  const OPEN_CLICK_KEY = 'mijnOpvolging.openOnClick';   // paneel: klik op een mail in het overzicht opent hem ook in Outlook
  const purgeOn = () => MODE !== 'dialog' && !lsGet(KEEP_DONE_KEY, false);
  async function setCatOnMail(id, want) {
    const m = mb(); if (!m || typeof m.loadItemByIdAsync !== 'function' || !hasSet('1.15')) return false;
    const wantCat = want == null ? null : want === 'done' ? DONE.cat : S(want).cat;
    const run = async () => {
      const it = await pa(cb => m.loadItemByIdAsync(id, cb));
      try {
        if (!it.categories) return false;
        /* zo min mogelijk aanroepen: oude statuscategorieën zonder eerst te lezen eraf, dan de nieuwe erop */
        const andere = OUR_CATS().filter(n => n !== wantCat);
        if (andere.length) {
          try { await pa(cb => it.categories.removeAsync(andere, cb)); }
          catch (e) {
            const cur = ((await pa(cb => it.categories.getAsync(cb))) || []).map(c => c.displayName);
            const remove = cur.filter(n => andere.includes(n));
            if (remove.length) await pa(cb => it.categories.removeAsync(remove, cb));
          }
        }
        if (wantCat) { await ensureCategory(wantCat, want === 'done' ? DONE.color : S(want).color); await pa(cb => it.categories.addAsync([wantCat], cb)); }
        return true;
      } finally { if (it.unloadAsync) { try { it.unloadAsync(() => {}); } catch (e) { /* */ } } }
    };
    const p = loadChain.then(run, run); loadChain = p.catch(() => {});
    try { return await p; } catch (e) { console.warn('categorie zetten', e); return false; }
  }
  async function purgeDone(it) {
    if (!purgeOn() || !it || it.status !== 'afgerond' || !Store.get(it.id)) return false;
    const mc = Object.assign({}, it.mailCats || {});
    const everCat = it.catSynced !== undefined || Object.keys(mc).length;
    const ids = [...new Set([it.mainItemId, ...Object.keys(mc)].filter(Boolean))];
    const curId = MODE === 'read' && state.ctx && !state.ctx.compose ? state.ctx.itemId : null;
    let ok = !!ids.length || !everCat;
    for (const id of ids) {
      if (mc[id] === 'done') continue;
      if (id === curId) { if (await syncCategory('done')) { mc[id] = 'done'; continue; } ok = false; continue; }
      if (await setCatOnMail(id, 'done')) mc[id] = 'done'; else ok = false;
    }
    if (!Store.get(it.id) || it.status !== 'afgerond') return false;          // intussen heropend
    if (ok) { Store.remove(it.id); return true; }
    it.mailCats = mc; it.purgePending = true; Store.write(); return false;
  }
  let purgeTimer = null;
  function schedulePurge(ms) {
    if (!purgeOn()) return;
    clearTimeout(purgeTimer);
    purgeTimer = setTimeout(async () => {
      let n = 0;
      for (const it of Store.items().filter(i => i.status === 'afgerond')) { try { if (await purgeDone(it)) n++; } catch (e) { console.warn(e); } }
      if (n) render();
    }, ms == null ? 7000 : ms);
  }

  /* ------------------------------------------------------------------ */
  /* Acties                                                              */
  /* ------------------------------------------------------------------ */
  const isCurrent = it => MODE !== 'dialog' && state.ctx && !state.ctx.compose && findForMail(state.ctx) === it;
  const seen = it => { delete it.replyPending; return it; };
  function changeType(it, type) {
    if (it.type === type) return false;
    addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(type).label}`);
    it.type = type;
    if (!it.deadline) { const d = defaultDeadline(type); if (d) { it.deadline = d; addLog(it, 'deadline', `Deadline ingesteld: ${fmtDate(d)}`); } }
    return true;
  }
  const Act = {
    postpone(it, n, work) {
      const was = it.deadline; Act.setDeadline(it, postponeDate(it.deadline, n, work));
      toast(t('Uitgesteld naar {d}', { d: fmtDate(it.deadline) }), false, [t('Ongedaan maken'), () => { Act.setDeadline(it, was); }]);
    },
    setDeadline(it, d) {
      if ((it.deadline || null) === (d || null)) return;
      const from = it.deadline ? fmtDate(it.deadline) : null;
      it.deadline = d || null;
      addLog(it, 'deadline', d ? (from ? `Deadline gewijzigd: ${from} → ${fmtDate(d)}` : `Deadline ingesteld: ${fmtDate(d)}`) : `Deadline verwijderd (was ${from})`);
      Store.put(seen(it)); render();
    },
    setType(it, type) {
      if (!changeType(it, type)) return;
      Store.put(seen(it)); if (isCurrent(it)) applyCat(it); render();
    },
    setDelegated(it, name) {
      name = (name || '').trim(); if ((it.delegatedTo || '') === name) return;
      it.delegatedTo = name; addLog(it, 'delegate', name ? `Gedelegeerd aan ${name}` : 'Gedelegeerd aan: leeggemaakt');
      Store.put(seen(it)); render();
    },
    done(it) {
      it.status = 'afgerond'; it.doneAt = new Date().toISOString(); addLog(it, 'done', 'Afgerond');
      Store.put(seen(it)); if (isCurrent(it)) applyCat(it); toast('Afgerond'); render(); schedulePurge();
    },
    reopen(it, type) {
      it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend');
      if (type) changeType(it, type);
      Store.put(seen(it)); if (isCurrent(it)) applyCat(it); render();
    },
    /* Vaste opmerking bijwerken: de vorige gaat met datum naar het logboek. */
    updateNote(it, text) {
      text = (text || '').trim();
      if (text === noteText(it)) return false;
      if (it.note && it.note.text) { it.log.push(Object.assign({}, it.note, { kind: 'note' })); sortLog(it); }
      it.note = text ? { id: uid(), ts: new Date().toISOString(), text } : null;
      Store.put(seen(it)); return true;
    },
    editNote(it, id, text) {
      const e = it.log.find(x => x.id === id); if (!e) return;
      text = (text || '').trim(); if (!text) return;
      e.text = text; e.edited = new Date().toISOString(); Store.put(seen(it));
    },
    /* Eerdere opmerking weer de huidige maken; de huidige gaat naar het logboek */
    restoreNote(it, id) {
      const i = (it.log || []).findIndex(x => x.id === id && x.kind === 'note'); if (i < 0) return;
      const e = it.log.splice(i, 1)[0];
      if (it.note && it.note.text) it.log.push(Object.assign({}, it.note, { kind: 'note' }));
      it.note = { id: e.id, ts: e.ts, text: e.text };
      sortLog(it); state.editingNote = null; Store.put(seen(it)); render();
    },
    deleteNote(it, id) {
      ask(t('Deze eerdere opmerking uit het logboek verwijderen?'), { ok: t('Verwijderen'), danger: true }).then(y => { if (!y) return;
        it.log = it.log.filter(x => x.id !== id); Store.put(seen(it)); render(); });
    },
    /* Categorie van de mail halen: de mail heeft dan geen status meer en gaat uit je overzicht. */
    removeCategory(it) {
      ask(h('div', null, h('p', null, t('Weet je het zeker? Deze mail uit je overzicht verwijderen.')), h('p', { class: 'hint' }, t('Opmerking, deadline en logboek gaan weg en de statuscategorie gaat van de mail af. De mail zelf blijft gewoon in Outlook staan.'))),
        { title: t('Categorie verwijderen'), ok: t('Verwijderen'), danger: true }).then(async y => { if (!y) return;
        const cur = isCurrent(it); const curId = cur && state.ctx ? state.ctx.itemId : null;
        const ids = [...new Set([it.mainItemId, ...Object.keys(it.mailCats || {})].filter(id => id && id !== curId))];
        Store.remove(it.id); state.selectedId = null; state.view = 'list'; render();
        let ok = true;
        if (cur && !(await syncCategory(null))) ok = false;
        for (const id of ids) { if (!(await setCatOnMail(id, null))) ok = false; }
        toast(ok ? t('Categorie verwijderd') : t('Uit je overzicht gehaald. De categorie staat nog op de mail; haal hem daar weg in Outlook.'), !ok);
        render(); });
    },
    removeItem(it) {
      ask(h('div', null, h('p', null, `"${it.subject}" helemaal uit je overzicht verwijderen, inclusief opmerking en logboek?`), h('p', { class: 'hint' }, t('Tip: kies liever Afgerond als je het logboek wilt bewaren.'))),
        { title: t('Verwijderen uit overzicht'), ok: t('Verwijderen'), danger: true }).then(y => { if (!y) return;
        const cur = isCurrent(it); Store.remove(it.id); if (cur) syncCategory(null);
        state.selectedId = null; state.view = 'list'; render(); });
    },
  };

  /* ------------------------------------------------------------------ */
  /* Weergave: onderdelen                                                */
  /* ------------------------------------------------------------------ */
  const statusPill = it => h('span', { class: 'pill' }, swatch(statusHex(itemKey(it))), itemLabel(it));
  function statusChips(value, onPick, withDone, onRemove) {
    return dropdown({ label: t('Status'), value, onChange: onPick, cls: 'wide', options: [...visibleStatuses(value).map(st => ({ value: st.key, label: st.label, hex: statusHex(st.key) })),
      ...(withDone ? [{ value: 'done', label: DONE.label, hex: statusHex('done') }] : []),
      ...(onRemove ? [{ value: '__remove__', label: t('Categorie verwijderen'), icon: 'trash', danger: true, action: onRemove }] : [])] });
  }
  function delegatedField(value, onChange, placeholder) {
    return h('div', { class: 'field' }, h('span', { class: 'lbl' }, t('Gedelegeerd aan')),
      h('input', { class: 'inp', value: value || '', placeholder: placeholder || t('Naam van de collega'), onchange: e => onChange(e.target.value) }));
  }

  /* ------------------------------------------------------------------ */
  /* Leesvenster: de mail zelf lezen in het overzicht                    */
  /* ------------------------------------------------------------------ */
  const BODIES = {};               // itemId → { html, from, date, subject } | { error }
  let loadChain = Promise.resolve();
  /* Paneel: haal de inhoud van een mail op (één tegelijk; Outlook laadt maar één mail tegelijk) */
  function loadBody(itemId) {
    const run = async () => {
      const m = mb(); if (!m) throw new Error('geen mailbox');
      const cur = m.item && m.item.itemId === itemId ? m.item : null;
      let it = cur, loaded = false;
      if (!it) {
        if (typeof m.loadItemByIdAsync !== 'function' || !hasSet('1.15')) throw new Error('niet ondersteund');
        it = await pa(cb => m.loadItemByIdAsync(itemId, cb)); loaded = true;
      }
      try {
        let html = String(await pa(cb => it.body.getAsync((Office.CoercionType && Office.CoercionType.Html) || 'html', cb), 30000) || '');
        const diag = { atts: [], failed: [], missing: [] };
        if (/src\s*=\s*["']?cid:/i.test(html) || (it.attachments || []).length) html = await inlineImages(it, html, diag);
        const from = it.from || it.sender || {};
        const d = it.dateTimeCreated instanceof Date ? it.dateTimeCreated : new Date(it.dateTimeCreated || Date.now());
        return { diag, html: String(html || ''), from: from.displayName || from.emailAddress || '', date: d.toISOString(), subject: it.subject || '' };
      } finally { if (loaded && it.unloadAsync) { try { await pa(cb => it.unloadAsync(cb)); } catch (e) { /* */ } } }
    };
    const p = loadChain.then(run, run); loadChain = p.catch(() => {}); return p;
  }
  /* Afbeeldingen die in de mail zelf zitten (logo's, handtekening, schermafbeeldingen) staan als "cid:" in de mail. */
  async function inlineImages(it, html, diag) {
    const isImg = a => /^image\//i.test(a.contentType || '') || /\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(a.name || '');
    const atts = (it.attachments || []).filter(a => a.isInline || isImg(a));
    diag.atts = atts.map(a => (a.name || '?') + (a.isInline ? '' : ' (bijlage)'));
    if (!atts.length || typeof it.getAttachmentContentAsync !== 'function') { diag.why = atts.length ? 'niet ondersteund' : 'geen bijlagen'; return html; }
    const data = {}; let total = 0;
    for (const a of atts) {
      if (total > 20e6) { diag.failed.push((a.name || '?') + ' (te groot)'); continue; }
      let c = null;
      for (let tries = 0; tries < 2 && !c; tries++) { try { c = await pa(cb => it.getAttachmentContentAsync(a.id, cb), 45000); } catch (e) { c = null; } }
      if (c && /base64/i.test(c.format || '') && c.content) {
        const type = /^image\//i.test(a.contentType || '') ? a.contentType : 'image/' + (((a.name || '').match(/\.(\w+)$/) || [])[1] || 'png').toLowerCase().replace('jpg', 'jpeg');
        data[a.id] = `data:${type};base64,${c.content}`; total += c.content.length;
      } else diag.failed.push((a.name || '?') + (c ? ' (' + (c.format || 'onbekend') + ')' : ' (ophalen mislukt)'));
    }
    const used = new Set(), seen = {}; let seq = 0;
    const norm = x => String(x || '').toLowerCase().replace(/[<>]/g, '').trim();
    const byCid = cid => {
      const c = norm(decodeURIComponent(cid)); if (seen[c] !== undefined) return seen[c];      // zelfde plaatje twee keer in de mail
      const base = c.split('@')[0], stem = base.replace(/\.\w+$/, '');
      const hit = atts.find(a => data[a.id] && (norm(a.contentId) === c || norm(a.contentId) === base || norm(a.name) === base || norm(a.name) === c || norm(a.name).replace(/\.\w+$/, '') === stem));
      let r = null;
      if (hit) { used.add(hit.id); r = data[hit.id]; }
      else {
        while (seq < atts.length && (!data[atts[seq].id] || used.has(atts[seq].id))) seq++;      // anders: in volgorde
        if (seq < atts.length) { used.add(atts[seq].id); r = data[atts[seq++].id]; }
      }
      if (!r) diag.missing.push(base);
      return (seen[c] = r);
    };
    html = html.replace(/(src\s*=\s*["']?)cid:([^"'\s>]+)/gi, (m0, pre, cid) => { const d = byCid(cid); return d ? pre + d : m0; });
    html = html.replace(/(url\(\s*["']?)cid:([^"')\s]+)(["']?\s*\))/gi, (m0, pre, cid, end) => { const d = byCid(cid); return d ? pre + d + end : m0; });
    /* Afbeeldingen die als bijlage meekwamen maar niet in de tekst staan: onderaan tonen, zodat je alles ziet. */
    const extra = atts.filter(a => data[a.id] && !used.has(a.id));
    if (extra.length) html += '<hr style="margin:18px 0;border:0;border-top:1px solid #8884"><div>' + extra.map(a => '<p style="margin:0 0 12px"><img alt="' + String(a.name || '').replace(/[<>"&]/g, '') + '" src="' + data[a.id] + '" style="max-width:100%;height:auto"></p>').join('') + '</div>';
    return html;
  }
  function requestBody(itemId) {
    if (BODIES[itemId]) return;
    BODIES[itemId] = { loading: true };
    if (MODE === 'dialog') { try { Office.context.ui.messageParent(JSON.stringify({ type: 'body', itemId })); } catch (e) { BODIES[itemId] = { error: String(e) }; } return; }
    loadBody(itemId).then(b => { BODIES[itemId] = b; }, e => { BODIES[itemId] = { error: String((e && e.message) || e) }; }).then(() => render());
  }

  /* ---------- Mail voorbereiden voor het leesvenster (zonder iets te laden: DOMParser haalt niets op) ---------- */
  const NAMED = { white: [255, 255, 255], black: [0, 0, 0], whitesmoke: [245, 245, 245], gainsboro: [220, 220, 220], lightgray: [211, 211, 211], lightgrey: [211, 211, 211], silver: [192, 192, 192], gray: [128, 128, 128], grey: [128, 128, 128], darkgray: [169, 169, 169], dimgray: [105, 105, 105], navy: [0, 0, 128], windowtext: [0, 0, 0], window: [255, 255, 255], ivory: [255, 255, 240], snow: [255, 250, 250], beige: [245, 245, 220], linen: [250, 240, 230] };
  const COLOR_TOKEN = /#[0-9a-f]{3,8}\b|rgba?\([^)]*\)|\b(?:white|black|whitesmoke|gainsboro|lightgr[ae]y|silver|gr[ae]y|darkgray|dimgray|navy|windowtext|window|ivory|snow|beige|linen)\b/gi;
  function parseColor(c) {
    c = String(c).trim().toLowerCase();
    if (NAMED[c]) return NAMED[c].concat(1);
    let m = c.match(/^#([0-9a-f]{3,8})$/);
    if (m) { let x = m[1]; if (x.length === 3 || x.length === 4) x = x.split('').map(ch => ch + ch).join(''); if (x.length !== 6 && x.length !== 8) return null;
      return [parseInt(x.slice(0, 2), 16), parseInt(x.slice(2, 4), 16), parseInt(x.slice(4, 6), 16), x.length === 8 ? parseInt(x.slice(6, 8), 16) / 255 : 1]; }
    m = c.match(/^rgba?\(([^)]*)\)$/);
    if (m) { const p = m[1].split(/[\s,\/]+/).filter(Boolean); if (p.length < 3) return null;
      const v = p.slice(0, 3).map(x => /%$/.test(x) ? parseFloat(x) * 2.55 : parseFloat(x)); if (v.some(isNaN)) return null;
      return v.concat(p[3] != null ? (/%$/.test(p[3]) ? parseFloat(p[3]) / 100 : parseFloat(p[3])) : 1); }
    return null;
  }
  function toHsl(r, g, b) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2; let h = 0, s = 0;
    if (mx !== mn) { const d = mx - mn; s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
    return [h, s, l]; }
  function hslCss(h, s, l, a) { return 'hsl(' + Math.round(h * 360) + ' ' + Math.round(s * 100) + '% ' + Math.round(l * 100) + '%' + (a < 1 ? ' / ' + a : '') + ')'; }
  /* kind 'bg': lichte achtergrond -> donker (bijna wit -> doorzichtig); kind 'fg': donkere tekst -> licht. Al passende kleuren blijven. */
  function darkColor(tok, kind) {
    const c = parseColor(tok); if (!c) return tok;
    const [h, s, l] = toHsl(c[0], c[1], c[2]);
    if (kind === 'bg') { if (l <= .5) return tok; if (l > .9 && s < .6) return 'transparent'; return hslCss(h, Math.min(s, .55), .1 + (1 - l) * .45, c[3]); }
    if (l >= .55) return tok;
    return hslCss(h, Math.min(s, .8), .9 - l * .55, c[3]);
  }
  function darkCssText(css) {
    return String(css).replace(/(^|[;{\s"'])(background-color|background|color|border-color)(\s*:\s*)([^;}{"]+)/gi, (m0, pre, prop, sep, val) => {
      if (/url\(/i.test(val) && !/color/i.test(prop)) return pre + prop + sep + val.replace(/url\([^)]*\)/gi, u => '\u0000' + encodeURIComponent(u) + '\u0000').replace(COLOR_TOKEN, t2 => darkColor(t2, 'bg')).replace(/\u0000([^\u0000]*)\u0000/g, (x, u) => decodeURIComponent(u));
      return pre + prop + sep + val.replace(COLOR_TOKEN, t2 => darkColor(t2, /^color$/i.test(prop) ? 'fg' : 'bg'));
    });
  }
  const BLANK_IMG = 'data:image/gif;base64,R0lGODlhAQABAAAAACH5BAEKAAEALAAAAAABAAEAAAICTAEAOw==';
  const EXT_CSS = /url\(\s*["']?\s*(?:https?:)?\/\/|@import/i;
  function prepMail(html, dark, showExt) {
    let doc;
    try { doc = new DOMParser().parseFromString(String(html || ''), 'text/html'); } catch (e) { return { head: '', body: String(html || '').replace(/[&<>]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[ch]), ext: 0, missing: 0 }; }
    let ext = 0, missing = 0;
    doc.querySelectorAll('script,meta,base,link[rel~="prefetch"],link[rel~="preload"],link[rel~="dns-prefetch"],link[rel~="preconnect"]').forEach(n => n.remove());
    /* Links: alleen gewone webadressen, mail en telefoon; geen herkomst meesturen. Andere soorten (javascript:, file:, programma-links) worden onklikbaar. */
    let links = 0;
    doc.querySelectorAll('a, area').forEach(a => {
      ['href', 'xlink:href'].forEach(attr => {
        if (!a.hasAttribute(attr)) return;
        const raw = (a.getAttribute(attr) || '').replace(/[\u0000-\u0020\u007f-\u009f]/g, '');
        if (/^(https?:\/\/|mailto:|tel:)/i.test(raw)) { a.setAttribute(attr, raw); return; }
        a.removeAttribute(attr); a.setAttribute('data-mo-link', 'geblokkeerd'); links++;
      });
      a.removeAttribute('ping'); a.setAttribute('rel', 'noopener noreferrer'); a.setAttribute('referrerpolicy', 'no-referrer');
    });
    doc.querySelectorAll('img').forEach(img => {
      const src = (img.getAttribute('src') || '').trim();
      img.removeAttribute('srcset'); img.removeAttribute('sizes');
      if (/^(data|blob):/i.test(src)) return;
      if (/^cid:/i.test(src) || !src) { missing += src ? 1 : 0; if (src) { img.setAttribute('src', BLANK_IMG); img.setAttribute('data-mo-blocked', ''); } return; }
      ext++;
      if (!showExt) { img.setAttribute('data-mo-src', src); img.setAttribute('src', BLANK_IMG); img.setAttribute('data-mo-blocked', ''); img.removeAttribute('srcset'); }
    });
    doc.querySelectorAll('[background],[style],style,link[rel~="stylesheet"],video[poster]').forEach(n => {
      if (n.hasAttribute('background') && /^\s*(https?:)?\/\//i.test(n.getAttribute('background'))) ext++;
      if (n.tagName === 'LINK' || n.tagName === 'VIDEO') ext++;
      else if (EXT_CSS.test(n.tagName === 'STYLE' ? n.textContent : (n.getAttribute('style') || ''))) ext++;
    });
    if (dark) {
      doc.querySelectorAll('style').forEach(n => { n.textContent = darkCssText(n.textContent); });
      doc.querySelectorAll('*').forEach(n => {
        if (n.hasAttribute('style')) n.setAttribute('style', darkCssText(';' + n.getAttribute('style')).replace(/^;/, ''));
        if (n.hasAttribute('bgcolor')) n.setAttribute('bgcolor', darkColor(n.getAttribute('bgcolor'), 'bg'));
        if (n.tagName === 'FONT' && n.hasAttribute('color')) n.setAttribute('color', darkColor(n.getAttribute('color'), 'fg'));
        if (n.tagName === 'BODY') { ['text', 'link', 'vlink', 'alink'].forEach(a => { if (n.hasAttribute(a)) n.setAttribute(a, darkColor(n.getAttribute(a), 'fg')); }); }
      });
    }
    const body = doc.body;
    const wrapStyle = [body.getAttribute('style') || '', body.getAttribute('bgcolor') ? 'background-color:' + body.getAttribute('bgcolor') : '', body.getAttribute('text') ? 'color:' + body.getAttribute('text') : ''].filter(Boolean).join(';');
    const head = Array.from(doc.head.querySelectorAll('style')).map(n => n.outerHTML).join('');
    return { head, body: (wrapStyle ? '<div style="' + wrapStyle.replace(/"/g, '&quot;') + '">' : '<div>') + body.innerHTML + '</div>', ext, missing, links };
  }
  function mailReader(it, fill) {
    const ids = [['main', it.mainItemId, it.direction === 'verstuurd' ? t('Jouw mail') : t('Ontvangen mail')], ['reply', it.replyItemId, t('Antwoord')]].filter(x => x[1]);
    if (!ids.length) return h('div', { class: 'reader' + (fill ? ' fill' : '') }, h('div', { class: 'hint' }, t('Deze mail is nog niet gekoppeld. Open hem één keer vanuit Outlook met het paneel, dan kun je hem hier lezen.')));
    const pickKey = state.readerFor === it.id && ids.some(x => x[0] === state.readerPick) ? state.readerPick : ids[ids.length - 1][0];
    const id = ids.find(x => x[0] === pickKey)[1];
    requestBody(id);
    const b = BODIES[id] || { loading: true };
    const seg = ids.length > 1 ? h('div', { class: 'seg' }, ids.map(([k, , l]) => h('button', { type: 'button', class: 'segb' + (k === pickKey ? ' on' : ''), onclick: () => { state.readerFor = it.id; state.readerPick = k; render(); } }, l))) : null;
    let body, extBar = null;
    if (b.loading) body = h('div', { class: 'hint' }, t('Mail laden…'));
    else if (b.error) body = h('div', { class: 'hint readerr' }, t('Deze mail kan hier niet getoond worden (je Outlook-versie staat het niet toe, of de mail is verplaatst).'));
    else {
      const frame = h('iframe', { class: 'mailframe', title: t('E-mail'), sandbox: 'allow-same-origin allow-popups allow-popups-to-escape-sandbox', referrerpolicy: 'no-referrer' });
      /* Externe afbeeldingen worden nooit geladen (geen trackingpixels); scripts en actieve inhoud blijven geblokkeerd.
         Donker thema: kleuren aanpassen zoals Outlook dat doet (lichte achtergronden donker, donkere tekst licht); afbeeldingen blijven zoals ze zijn. */
      const dark = document.documentElement.dataset.theme === 'dark';
      /* Alleen afbeeldingen uit de mail zelf (cid → data:) tonen; externe bronnen blijven geblokkeerd. */
      const pm = prepMail(b.html || '', dark, false);
      const csp = "default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; font-src data:";
      if (pm.ext) extBar = h('div', { class: 'extbar' }, icon('eyeoff', 'sm'),
        h('span', null, t('{n} externe afbeelding(en) niet geladen, ter bescherming van je gegevens. Open de mail in Outlook om ze te zien.', { n: pm.ext })));
      const pageBg = dark ? (getComputedStyle(document.documentElement).getPropertyValue('--card').trim() || '#252525') : '#ffffff';
      const baseCss = 'html{background:' + pageBg + '}body{margin:0;padding:18px 22px;font:14px/1.55 "Segoe UI Variable Text","Segoe UI",system-ui,sans-serif;color:' + (dark ? '#e6e6e6' : '#242424') + ';background:transparent;word-wrap:break-word}img{max-width:100%;height:auto}img[data-mo-blocked]{background:rgba(128,128,128,.14);outline:1px dashed rgba(128,128,128,.45);outline-offset:-1px}' + (dark ? 'a{color:#60a9e8}' : '');
      frame.srcdoc = '<!DOCTYPE html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="' + csp + '"><meta name="referrer" content="no-referrer"><base target="_blank"><style>' + baseCss + '</style>' + pm.head + '</head><body>' + pm.body + '</body></html>';
      const diag = h('div', { class: 'image-diagnostics', role: 'status', 'aria-live': 'polite' }, 'Afbeeldingen controleren…');
      frame.addEventListener('load', () => {
        try { const d = frame.contentDocument; if (!d) { diag.textContent = 'Afbeeldingen konden niet worden gecontroleerd.'; return; }
          const imgs = Array.from(d.querySelectorAll('img'));
          const unavailable = img => img.hasAttribute('data-mo-blocked') || !img.getAttribute('src') || (img.complete && img.naturalWidth === 0);
          const update = () => {
            const failed = imgs.filter(unavailable).length;
            const pending = imgs.filter(img => !unavailable(img) && !img.complete).length;
            diag.textContent = imgs.length ? `${imgs.length - failed - pending} geladen · ${failed} niet geladen${pending ? ' · ' + pending + ' bezig' : ''}.` + (failed ? ' Open de mail in Outlook om de ontbrekende afbeeldingen te controleren.' : '') : 'Geen IMG-afbeeldingen in deze e-mail gevonden.';
            imgs.filter(unavailable).forEach(img => {
              img.style.minWidth = '100px'; img.style.minHeight = '48px'; img.style.objectFit = 'contain'; img.style.border = '1px dashed #a0a0a0';
              img.title = 'Afbeelding niet beschikbaar. Open de mail in Outlook om de originele afbeelding te bekijken.';
              img.alt = img.alt || 'Afbeelding niet beschikbaar';
            });
          };
          imgs.forEach(img => { img.addEventListener('load', update); img.addEventListener('error', update); });
          update();
        } catch(e) { diag.textContent = 'Afbeeldingen konden niet worden gecontroleerd.'; }
      });
      if (!fill) frame.addEventListener('load', () => { try { frame.style.height = Math.min(4000, frame.contentDocument.documentElement.scrollHeight + 4) + 'px'; } catch (e) { /* */ } });
      body = h('div', { class: 'mailbox' }, diag, frame);
    }
    const from = b && !b.loading && !b.error ? shortName(b.from) : '';
    return h('div', { class: 'reader' + (fill ? ' fill' : '') },
      h('div', { class: 'mailmeta' }, h('b', null, from), seg, h('span', { style: 'flex:1' }), b && b.date ? h('span', null, tsPlain(b.date)) : null),
      extBar, body);
  }

  const EV_ICON = { note: 'note', sent: 'send', reply: 'inbox', mail: 'inbox', deadline: 'cal', done: 'check', reopen: 'undo', type: 'tag', created: 'tag', delegate: 'user' };
  function logView(it, onCollapse) {
    const entries = (it.log || []).filter(e => e.kind === 'note');
    return h('div', { class: 'stack', style: 'gap:10px' },
      h('div', { class: 'loghead' }, h('b', null, t('Logboek')), h('span', { class: 'cnt' }, String(entries.length)),
        h('span', { style: 'flex:1' }),
        onCollapse ? h('button', { class: 'lx', type: 'button', onclick: onCollapse }, t('Inklappen'), ' ▴') : null),
      entries.length ? h('div', { class: 'tl' }, entries.map(e => logEntry(it, e))) :
        h('div', { class: 'hint' }, t('Nog geen eerdere opmerkingen.')));
  }
  function logEntry(it, e) {
    const isNote = e.kind === 'note';
    const cls = 'ev ' + (isNote ? 'note' : e.kind === 'reply' ? 'reply' : e.kind === 'done' ? 'done' : 'sys');
    if (state.editingNote === e.id) {
      const ta = h('textarea', { class: 'ta', value: e.text });
      setTimeout(() => ta.focus(), 0);
      return h('div', { class: cls }, h('span', { class: 'dot' }, icon('pen', 'sm')),
        h('div', { class: 'when' }, fmtTs(e.ts), t(' · bewerken')), ta,
        h('div', { class: 'row', style: 'margin-top:6px' },
          h('button', { class: 'b p sm', type: 'button', onclick: () => { Act.editNote(it, e.id, ta.value); state.editingNote = null; render(); } }, t('Opslaan')),
          h('button', { class: 'b sm', type: 'button', onclick: () => { state.editingNote = null; render(); } }, t('Annuleren'))));
    }
    return h('div', { class: cls },
      h('span', { class: 'dot' }, icon(EV_ICON[e.kind] || 'note', 'sm')),
      h('div', { class: 'when' }, fmtTs(e.ts), isNote ? t(' · opmerking') : null, e.edited ? h('span', { class: 'edited' }, t(' · bewerkt')) : null,
        isNote ? h('span', { class: 'acts' },
          h('button', { class: 'iconbtn', title: t('Terugzetten als huidige opmerking'), 'aria-label': t('Terugzetten als huidige opmerking'), type: 'button', onclick: () => Act.restoreNote(it, e.id) }, icon('undo', 'sm')),
          h('button', { class: 'iconbtn', title: t('Bewerken'), 'aria-label': t('Bewerken'), type: 'button', onclick: () => { state.editingNote = e.id; render(); } }, icon('pen', 'sm')),
          h('button', { class: 'iconbtn', title: t('Verwijderen'), 'aria-label': t('Verwijderen'), type: 'button', onclick: () => Act.deleteNote(it, e.id) }, icon('trash', 'sm'))) : null),
      h('div', { class: 'tx' }, isNote ? e.text : tLog(e.text)));
  }

  /* ------------------------------------------------------------------ */
  /* v1.14: compacte weergave (onderwerp boven, alleen de naam, deadline */
  /* als datum, opmerking slaat zichzelf op, logboek ingeklapt)          */
  /* ------------------------------------------------------------------ */
  const ORDER = ['antwoord', 'actie', 'gedelegeerd'];
  const CHIP_ORDER = ['actie', 'antwoord', 'gedelegeerd'];
  const byChip = (a, b) => { const x = CHIP_ORDER.indexOf(a.key), y = CHIP_ORDER.indexOf(b.key); return (x < 0 ? 99 : x) - (y < 0 ? 99 : y); };
  const byOrder = (a, b) => { const x = ORDER.indexOf(a.key), y = ORDER.indexOf(b.key); return (x < 0 ? 99 : x) - (y < 0 ? 99 : y); };
  const shortName = n => { const s = String(n || '').trim(); const p = s.split(/\s+[|·–—-]\s+|\s*\|\s*/)[0].trim(); return p || s; };
  const contactShort = it => (it.contacts || []).map(c => shortName(c.name || c.email)).join(', ') || '—';
  const listSubj = s => (s || '').replace(/^\s*(?:(?:re|aw|antw|fw|fwd|doorst|tr|wg)\s*:\s*)+/i, '').trim() || (s || '');
  const tsPlain = iso => fmtTs(iso).replace(' · ', ' ');
  /* "over 4 dagen" / "3 dg te laat" (kort in het smalle paneel) */
  function dueText(d, short) {
    const n = daysUntil(d);
    if (n === 0) return t('vandaag');
    if (n < 0) return short ? t('{n} dg te laat', { n: -n }) : tn(-n, '{n} dag te laat', '{n} dagen te laat');
    return short ? t('over {n} dg', { n }) : tn(n, 'over {n} dag', 'over {n} dagen');
  }
  function dueBlock(it) {
    if (it.status === 'afgerond') return h('div', { class: 'due done' }, h('b', null, fmtDate(toDateStr(new Date(it.doneAt || it.updated)))), h('span', null, t('afgerond')));
    if (!it.deadline) return h('div', { class: 'due none' }, h('span', null, t('geen deadline')));
    const n = daysUntil(it.deadline);
    if (n === 0) return h('div', { class: 'due today', 'data-days': '0' }, h('b', null, t('Vandaag')), h('span', null, fmtDate(it.deadline)));
    return h('div', { class: 'due' + (n < 0 ? ' late' : ''), 'data-days': String(n) }, h('b', null, fmtDate(it.deadline)), h('span', null, dueText(it.deadline, !state.wide)));
  }
  /* Snelle deadline-knoppen als één strook */
  const QUICK_LBL = { '3 werkdagen': '3 werkdg' };
  function quickStrip(value, onPick) {
    return h('div', { class: 'qstrip' },
      QUICK.map(([l, f]) => { const d = f(); return h('button', { class: 'chip' + (value === d ? ' on' : ''), type: 'button', 'data-q': l, onclick: () => onPick(d) }, t(QUICK_LBL[l] || l)); }),
      h('button', { class: 'chip' + (!value ? ' on' : ''), type: 'button', 'data-q': 'geen', onclick: () => onPick(null) }, t('Geen')));
  }
  /* Opmerking die zichzelf opslaat. Binnen één keer typen wordt de opmerking bijgewerkt; de vorige
     opmerking gaat één keer naar het logboek (niet elke tussenstand). */
  function noteBox(it, wide) {
    const sess = { id: null, last: noteText(it) };
    let timer = null;
    const st = h('span', { class: 'nsaved' }, icon('check', 'sm'), t('Wordt automatisch bewaard'));
    const okMsg = moved => { st.className = 'nsaved ok'; st.innerHTML = ''; st.append(icon('check', 'sm'), moved ? t('Opgeslagen — vorige opmerking staat in het logboek') : t('Opgeslagen')); };
    const save = () => {
      clearTimeout(timer); const v = ta.value.trim(); if (v === sess.last) return;
      if (sess.id && it.note && it.note.id === sess.id) {
        if (v) { it.note.text = v; it.note.ts = new Date().toISOString(); } else it.note = null;
        Store.put(seen(it));
      } else {
        const moved = !!(it.note && it.note.text);
        if (!Act.updateNote(it, v)) return;
        sess.moved = moved;
      }
      sess.id = it.note ? it.note.id : null; sess.last = v; okMsg(sess.moved);
    };
    const grow = () => { ta.style.height = 'auto'; ta.style.height = Math.min(220, ta.scrollHeight + 2) + 'px'; };
    const ta = h('textarea', { class: 'ta note1', rows: 1, 'aria-label': t('Opmerking'), placeholder: t('Schrijf hier wat je moet onthouden…'), value: noteText(it),
      oninput: () => { grow(); clearTimeout(timer); timer = setTimeout(save, 1000); },
      onblur: () => { const before = sess.last; save(); if (sess.last === before && !sess.id) return; setTimeout(() => { const a = document.activeElement; if (!POP && !document.querySelector('.overlay') && (!a || !/^(TEXTAREA|INPUT)$/.test(a.tagName))) render(); }, 350); },
      onkeydown: e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); save(); } } });
    requestAnimationFrame(grow);
    return h('div', { class: 'curnote notecard' + (wide ? ' nw' : '') },
      h('div', { class: 'nh' }, h('span', { class: 'nb' }, icon('pen', 'sm')), h('b', null, t('Opmerking')),
        it.note ? h('em', null, t('bijgewerkt {t}', { t: tsPlain(it.note.ts) })) : null),
      ta, st);
  }
  /* Logboek: eerdere opmerkingen, altijd zichtbaar (geen inklappen meer); niets als er nog geen zijn */
  function logBox(it) {
    if (!(it.log || []).some(e => e.kind === 'note')) return null;
    return h('div', { class: 'logbox open' }, logView(it, null));
  }
  function whoLine(it) {
    const sent = it.direction === 'verstuurd';
    return `${sent ? t('Aan') : t('Van')} ${contactShort(it)} · ${sent ? t('verstuurd') : t('ontvangen')} ${tsPlain(it.mailDate)}` + (it.delegatedTo ? t(' · gedelegeerd aan {n}', { n: it.delegatedTo }) : '');
  }
  const FOLDER_NAME = { to: 'Postvak IN', cc: 'Postvak IN', sent: 'Verzonden items' };
  /* Detail in het smalle paneel (A) */
  function detailView(it, opts) {
    opts = opts || {};
    const done = it.status === 'afgerond';
    const mailId = it.mainItemId || it.replyItemId;
    const n = it.deadline ? daysUntil(it.deadline) : null;
    return h('div', { class: 'stack dp' },
      opts.banner || null,
      h('div', { class: 'dhead' }, h('h2', null, it.subject), h('div', { class: 'who' }, whoLine(it))),
      noteBox(it, false),
      !done ? [
        h('div', { class: 'ctl2' },
          statusChips(it.type, k => (k === 'done' ? Act.done(it) : Act.setType(it, k)), true, () => Act.removeCategory(it)),
          datePicker(it.deadline, d => Act.setDeadline(it, d), { allowNone: true, noWk: true, extra: it.deadline ? (n === 0 ? t('vandaag') : n < 0 ? t('{n} dg te laat', { n: -n }) : t('{n} dg', { n })) : null, extraCls: n != null && n <= 0 ? 'late' : '' })),
        quickStrip(it.deadline, d => Act.setDeadline(it, d)),
        S(it.type).delegate ? delegatedField(it.delegatedTo, v => Act.setDelegated(it, v)) : null]
        : h('div', { class: 'meta' }, statusPill(it), ' ', fmtTs(it.doneAt || it.updated)),
      h('div', { class: 'btns' },
        done ? h('button', { class: 'b', type: 'button', onclick: () => Act.reopen(it) }, icon('undo'), t('Heropenen'))
             : h('button', { class: 'b done pri', type: 'button', onclick: () => Act.done(it) }, icon('check'), t('Afgerond')),
        mailId ? h('button', { class: 'b', type: 'button', onclick: () => openMail(mailId) }, icon('open'), t('Open mail')) : null),
      h('button', { class: 'b del', type: 'button', 'data-act': 'del', onclick: () => Act.removeCategory(it) }, icon('trash'), t('Verwijderen')),
      logBox(it, false),
      opts.showOpen && lsGet(PANE_PREVIEW_KEY, true) ? mailReader(it) : null);
  }
  /* Detail in het grote venster: alles op één regel, de mail vult de rest */
  function detailWide(it) {
    const done = it.status === 'afgerond';
    const mailId = it.mainItemId || it.replyItemId;
    const sent = it.direction === 'verstuurd';
    const folder = FOLDER_NAME[roleOfItem(it)];
    return h('div', { class: 'dw' },
      h('div', { class: 'dwh' },
        h('h2', null, it.subject),
        h('div', { class: 'meta' }, `${contactShort(it)} — ${sent ? t('verstuurd') : t('ontvangen')} ${tsPlain(it.mailDate)}` + (folder ? ' · ' + t(folder) : '') + (it.delegatedTo ? t(' · gedelegeerd aan {n}', { n: it.delegatedTo }) : '')),
        noteBox(it, true),
        h('div', { class: 'tb' },
          !done ? [
            statusChips(it.type, k => (k === 'done' ? Act.done(it) : Act.setType(it, k)), true, () => Act.removeCategory(it)),
            datePicker(it.deadline, d => Act.setDeadline(it, d), { allowNone: true }),
            h('button', { class: 'b sub', type: 'button', onclick: () => Act.postpone(it, 1, true) }, t('+1 dag')),
            h('button', { class: 'b sub', type: 'button', onclick: () => Act.postpone(it, 7, false) }, t('+1 week')),
            h('span', { class: 'vsep' }),
            h('button', { class: 'b done pri', type: 'button', onclick: () => Act.done(it) }, icon('check'), t('Afgerond'))]
            : [h('span', { class: 'meta' }, statusPill(it), ' ', fmtTs(it.doneAt || it.updated)), h('button', { class: 'b', type: 'button', onclick: () => Act.reopen(it) }, icon('undo'), t('Heropenen'))],
          mailId ? h('button', { class: 'b ghost', type: 'button', onclick: () => openMail(mailId) }, icon('open'), t('Open in Outlook')) : null,
          menuButton([['trash', t('Verwijderen uit overzicht'), () => Act.removeItem(it), true]])),
        !done && S(it.type).delegate ? delegatedField(it.delegatedTo, v => Act.setDelegated(it, v)) : null,
        logBox(it, true)),
      h('div', { class: 'dwm' }, mailReader(it, true)));
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Mail schrijven                                            */
  /* ------------------------------------------------------------------ */
  function composeView() {
    const ctx = state.ctx;
    if (!ctx) return h('div', { class: 'pad' }, t('Geen mail gevonden.'));
    const existing = findForMail(ctx);
    if (!state.compose) {
      const fromCat = statusFromCats(state.ctxCats);
      const type = existing ? existing.type : (fromCat && fromCat !== 'done' ? fromCat : pickDefault('antwoord'));
      state.compose = {
        on: existing ? existing.status === 'open' : true, type,
        deadline: existing ? existing.deadline : (defaultDeadline(type)), deadlineTouched: !!existing,
        note: existing ? noteText(existing) : '',
        delegatedTo: existing ? existing.delegatedTo : (ctx.to || []).map(c => c.displayName || c.emailAddress).join(', '),
      };
    }
    const c = state.compose;
    if (!existing && c.on && !c.autoStarted) { c.autoStarted = true; scheduleCompose(300); }      /* vinkje staat aan = meteen opgeslagen */
    const pickType = k => { c.type = k; if (!c.deadlineTouched) c.deadline = defaultDeadline(k); render(); scheduleCompose(); };
    const setDl = d => { c.deadline = d; c.deadlineTouched = true; render(); scheduleCompose(); };
    const n = c.deadline ? daysUntil(c.deadline) : null;
    const ext = c.deadline ? ['wk ' + isoWeek(parseDate(c.deadline)), n > 0 ? tn(workdaysUntil(c.deadline), 'over {n} werkdag', 'over {n} werkdagen') : dueText(c.deadline, false)].join(' · ') : null;
    const toggle = () => { c.on = !c.on; render(); scheduleCompose(0); };
    return h('div', { class: 'cmp' }, h('div', { class: 'scroll' }, h('div', { class: 'pad stack dp' },
      h('div', { class: 'check' + (c.on ? ' on' : ''), role: 'checkbox', 'aria-checked': String(c.on), tabindex: 0,
        onclick: toggle, onkeydown: e => { if (e.key === ' ' || e.key === 'Enter') { e.preventDefault(); toggle(); } } },
        h('span', { class: 'box' }, c.on ? icon('check', 'sm') : null), t('Opvolgen na verzenden')),
      c.on ? [
        h('div', { class: 'field' }, h('span', { class: 'lab' }, t('Status')),
          h('div', { class: 'pills', role: 'radiogroup', 'aria-label': t('Status'), 'data-value': c.type },
            visibleStatuses(c.type).slice().sort(byOrder).map(st =>
              h('button', { class: 'pl' + (st.key === c.type ? ' on' : ''), type: 'button', role: 'radio', 'aria-checked': String(st.key === c.type), 'data-value': st.key, onclick: () => pickType(st.key) },
                h('i', { style: `background:${statusHex(st.key)}` }), st.label)))),
        S(c.type).delegate ? delegatedField(c.delegatedTo, v => { c.delegatedTo = v; scheduleCompose(); }) : null,
        h('div', { class: 'field' }, h('span', { class: 'lab' }, t('Deadline')),
          datePicker(c.deadline, setDl, { allowNone: true, noWk: true, extra: ext, cls: 'full' }),
          quickStrip(c.deadline, setDl)),
        h('div', { class: 'field' }, h('span', { class: 'lab' }, t('Opmerking'), h('em', null, t('alleen voor jou'))),
          h('textarea', { class: 'ta', placeholder: t('Bijvoorbeeld: offerte nodig vóór vrijdag'), value: c.note, oninput: e => { c.note = e.target.value; scheduleCompose(900); } }))] :
        h('div', { class: 'hint' }, t('Deze mail wordt niet opgevolgd.')),
      existing && existing.log && existing.log.length ? h('div', { class: 'stack', style: 'gap:8px;margin-top:6px' },
        h('div', { class: 'divider' }), h('div', { class: 'loghead' }, h('b', null, t('Eerder in dit gesprek')), h('span', { class: 'cnt' }, String(existing.log.length))),
        h('div', { class: 'tl' }, existing.log.slice(0, 5).map(e => h('div', { class: 'ev ' + (e.kind === 'note' ? 'note' : 'sys') },
          h('span', { class: 'dot' }, icon(EV_ICON[e.kind] || 'note', 'sm')), h('div', { class: 'when' }, fmtTs(e.ts)), h('div', { class: 'tx' }, e.kind === 'note' ? e.text : tLog(e.text)))))) : null)),
      composeBar(c));
  }
  function composeBar(c) {
    const txt = c.on ? (c.savedAt ? t('Opgeslagen — je kunt verzenden') : t('Wordt opgeslagen…')) : (c.savedAt ? t('Opgeslagen — niet opvolgen') : null);
    if (!txt) return h('div', { class: 'csaved hide' });
    return h('div', { class: 'csaved' + (c.savedAt ? ' ok' : '') }, c.savedAt ? icon('check', 'sm') : null, txt);
  }
  let composeTimer = null;
  function scheduleCompose(ms) {
    clearTimeout(composeTimer);
    composeTimer = setTimeout(() => saveCompose(true).catch(e => console.warn('opslaan', e)), ms == null ? 400 : ms);
  }
  async function saveCompose(auto) {
    const c = state.compose; if (!c) return;
    state.ctx = await readContext();             // onderwerp/ontvangers kunnen intussen gewijzigd zijn
    const ctx = state.ctx;
    let it = findForMail(ctx);
    if (!c.on) {
      if (it) {
        const mine = c.createdId === it.id;                       /* net bij dit concept aangemaakt: zonder vragen weg */
        if (!mine && !(await ask(t('Deze mail verdwijnt uit je overzicht, inclusief opmerking en logboek.'), { title: t('Niet meer opvolgen?'), ok: t('Niet opvolgen'), danger: true }))) { c.on = true; render(); return; }
        Store.remove(it.id);
      }
      await tagCompose(null, null); c.savedAt = Date.now(); composeSaved(auto); return;
    }
    const isNew = !it;
    if (isNew) { it = newItem(ctx, c.type); addLog(it, 'sent', `Gemarkeerd bij schrijven: ${S(c.type).label}`); c.createdId = it.id; }
    else {
      it.subject = ctx.subject || it.subject;
      if (state.compose) state.compose.sig = (ctx.subject || '') + '|' + (ctx.to || []).map(c => c.emailAddress || c.displayName).join(',');
      if (ctx.to && ctx.to.length) it.contacts = newItem(ctx, c.type).contacts;
      if (it.status === 'afgerond') { it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend bij nieuwe mail'); }
      if (it.type !== c.type) { addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(c.type).label}`); it.type = c.type; }
    }
    if ((it.deadline || null) !== (c.deadline || null) || (isNew && c.deadline)) {
      addLog(it, 'deadline', c.deadline ? `Deadline: ${fmtDate(c.deadline)}` : 'Geen deadline'); it.deadline = c.deadline || null;
    }
    if (S(c.type).delegate && (c.delegatedTo || '').trim() !== (it.delegatedTo || '')) { it.delegatedTo = (c.delegatedTo || '').trim(); if (it.delegatedTo) addLog(it, 'delegate', `Gedelegeerd aan ${it.delegatedTo}`); }
    if (c.note.trim() !== noteText(it)) {
      if (it.note && it.note.text) { it.log.push(Object.assign({}, it.note, { kind: 'note' })); sortLog(it); }
      it.note = c.note.trim() ? { id: uid(), ts: new Date().toISOString(), text: c.note.trim() } : null;
    }
    if (!Store.put(it)) return;
    const msg = t('{s}{d}. Na verzenden staat deze mail in je overzicht.', { s: S(it.type).label, d: it.deadline ? t(' — deadline {d}', { d: fmtDate(it.deadline) }) : '' });
    await tagCompose(it, msg);
    c.savedAt = Date.now(); composeSaved(auto);
  }
  /* Niet alles opnieuw tekenen tijdens het typen: alleen de regel "Opgeslagen" bijwerken */
  function composeSaved(auto) {
    const el = document.querySelector('.csaved');
    const typing = document.activeElement && /^(TEXTAREA|INPUT)$/.test(document.activeElement.tagName);
    if (auto && typing && el) { el.replaceWith(composeBar(state.compose)); return; }
    render();
  }
  /* Koppel het concept aan het item (eigen eigenschap), zet categorie en melding. */
  async function tagCompose(it, message) {
    const item = mb().item;
    try {
      const { props } = await readCustomKey(item);
      if (props) { if (it) props.set(PROP_KEY, it.id); else props.remove(PROP_KEY); await pa(cb => props.saveAsync(cb)); }
    } catch (e) { console.warn('eigenschap', e); }
    await applyCat(it);
    try {
      if (message) await pa(cb => item.notificationMessages.replaceAsync('mijnOpvolging', { type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage, message: message.slice(0, 150), icon: 'Icon.16', persistent: true }, cb));
      else await pa(cb => item.notificationMessages.removeAsync('mijnOpvolging', cb)).catch(() => {});
    } catch (e) { console.warn('melding', e); }
    try { if (hasSet('1.3')) await pa(cb => item.saveAsync(cb)); } catch (e) { console.warn('concept opslaan', e); }
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Deze mail (lezen)                                         */
  /* ------------------------------------------------------------------ */
  /* Meerdere mails geselecteerd: allemaal tegelijk een status geven */
  const findById = (id, conv) => Store.items().find(i => i.mainItemId === id || (i.itemIds || []).includes(id)) || (conv ? Store.items().find(i => i.conversationId === conv) : null);
  const MULTI = { state: 'onbekend', last: null };
  async function onSelection() {
    const m = mb(); if (!m || !m.getSelectedItemsAsync || state.busy) return;
    let list = [];
    try { list = (await pa(cb => m.getSelectedItemsAsync(cb))) || []; MULTI.last = list.length; } catch (e) { console.warn('selectie', e); MULTI.last = 'fout: ' + ((e && e.message) || e); return; }
    const sameAsBefore = state.multi && list.length === state.multi.length && list.every((x, i) => x.itemId === state.multi[i].itemId);
    if (sameAsBefore) return;
    list = list.filter(x => !x.itemType || String(x.itemType).toLowerCase() === 'message');
    if (list.length > 1) { state.multi = list; state.tab = 'mail'; state.view = 'list'; render(); }
    else if (state.multi) { state.multi = null; refreshContext(); }
  }
  async function bulkMark(k) {
    const m = mb(); const list = state.multi || []; if (!list.length) return;
    const me = ((m.userProfile && m.userProfile.emailAddress) || '').toLowerCase();
    const canLoad = typeof m.loadItemByIdAsync === 'function' && hasSet('1.15');
    const wantCat = k === 'done' ? DONE.cat : S(k).cat;
    const catOk = canLoad ? await ensureCategory(wantCat, k === 'done' ? DONE.color : S(k).color) : false;
    let added = 0, changed = 0, catsSet = 0;
    state.busy = { done: 0, total: list.length }; render();
    try {
    /* Stap 1 (traag, Outlook-aanroepen): per mail laden + categorie zetten. Outlook laadt mails een voor een
       (loadChain); daarom zo min mogelijk aanroepen: laden, oude statuscategorie eraf, nieuwe erop. De aankomsttijd
       (extra aanroep) halen we niet nu maar later op de achtergrond (repairItems). */
    const voorbereid = [];
    const andere = OUR_CATS().filter(nm => nm !== wantCat);
    for (const sel of list) {
      const ctx = { compose: false, itemId: sel.itemId, conversationId: sel.conversationId || null, subject: sel.subject || '', from: {}, to: [], cc: [], date: new Date().toISOString(), isSent: false, me };
      let catDone = false;
      if (canLoad) {
        const run = async () => {
          const loaded = await pa(cb => m.loadItemByIdAsync(sel.itemId, cb));
          try {
            const from = loaded.from || loaded.sender || {};
            const created = loaded.dateTimeCreated instanceof Date ? loaded.dateTimeCreated : new Date(loaded.dateTimeCreated || Date.now());
            Object.assign(ctx, { subject: loaded.subject || ctx.subject, conversationId: loaded.conversationId || ctx.conversationId, from, to: loaded.to || [], cc: loaded.cc || [],
              date: created.toISOString(), isSent: (from.emailAddress || '').toLowerCase() === me });
            if (catOk && loaded.categories) {
              try { await pa(cb => loaded.categories.removeAsync(andere, cb)); }
              catch (e) {   /* verwijderen mislukt (bv. categorie staat er niet op): eerst ophalen wat erop staat */
                const cur = ((await pa(cb => loaded.categories.getAsync(cb))) || []).map(c => c.displayName);
                const remove = cur.filter(nm => andere.includes(nm));
                if (remove.length) await pa(cb => loaded.categories.removeAsync(remove, cb));
              }
              await pa(cb => loaded.categories.addAsync([wantCat], cb));
              catDone = true;
            }
          } finally { if (loaded.unloadAsync) { try { loaded.unloadAsync(() => {}); } catch (e) { /* */ } } }
        };
        const p = loadChain.then(run, run); loadChain = p.catch(() => {});
        try { await p; } catch (e) { console.warn('mail laden / categorie zetten', e); }
      }
      voorbereid.push({ sel, ctx, catDone });
      state.busy.done++; render();
    }
    /* Stap 2 (snel, geen wachten): de opvolgregels bijwerken, in de volgorde van de selectie. */
    for (const v of voorbereid) {
      const { sel, ctx, catDone } = v;
      let it = findById(sel.itemId, ctx.conversationId);
      if (k === 'done') {
        if (!it) { it = newItem(ctx, pickDefault('actie')); addLog(it, 'created', `Gemarkeerd als ${DONE.label} (meerdere mails tegelijk)`); added++; }
        else if (it.status !== 'afgerond') { addLog(it, 'done', 'Afgerond'); changed++; }
        it.status = 'afgerond'; it.doneAt = it.doneAt || new Date().toISOString();
      } else if (it) {
        if (it.status === 'afgerond') { it.status = 'open'; it.doneAt = null; addLog(it, 'reopen', 'Heropend'); }
        if (it.type !== k) { addLog(it, 'type', `Status gewijzigd: ${S(it.type).label} → ${S(k).label}`); it.type = k; if (S(k).days && !it.deadline) it.deadline = defaultDeadline(k); changed++; }
      } else {
        it = newItem(ctx, k); addLog(it, 'created', `Gemarkeerd als ${S(k).label} (meerdere mails tegelijk)`);
        it.deadline = defaultDeadline(k); if (it.deadline) addLog(it, 'deadline', `Deadline: ${fmtDate(it.deadline)}`); added++;
      }
      if (catDone) { it.catSynced = k; it.mailCats = Object.assign(it.mailCats || {}, { [sel.itemId]: k }); catsSet++; }
      Store.put(it);
    }
    } finally { state.busy = null; render(); }
    setTimeout(() => repairItems().catch(e => console.warn('herstel', e)), 1500);   /* aankomsttijden op de achtergrond aanvullen */
    if (k === 'done') schedulePurge(1000);
    toast(t('{a} toegevoegd, {c} gewijzigd: {s}', { a: added, c: changed, s: k === 'done' ? DONE.label : S(k).label }) + (catsSet < list.length ? ' · ' + t('categorie volgt als je de mail opent') : ''));
  }
  /* Meerdere mails: uit je overzicht halen én de status-categorie eraf. De mails zelf blijven in Outlook. */
  async function bulkRemove() {
    const list = (state.multi || []).slice(); if (!list.length) return;
    const ok = await ask(h('div', null, h('p', null, t('Weet je het zeker? {n} mails uit je overzicht verwijderen.', { n: list.length })),
      h('p', { class: 'hint' }, t('Opmerking, deadline en logboek gaan weg en de statuscategorie gaat van de mail af. De mails zelf blijven gewoon in Outlook staan.'))),
      { title: t('Verwijderen'), ok: t('Verwijderen'), danger: true });
    if (!ok) return;
    let removed = 0, cats = 0;
    state.busy = { done: 0, total: list.length }; render();
    for (const sel of list) { const it = findById(sel.itemId, sel.conversationId); if (it) { Store.remove(it.id); removed++; } }
    let volgende = 0;   /* de categorie van de mails halen kost tijd: 4 tegelijk */
    await Promise.all(Array.from({ length: Math.min(4, list.length) }, async () => {
      while (volgende < list.length) { const sel = list[volgende++]; if (await setCatOnMail(sel.itemId, null)) cats++; state.busy.done++; render(); }
    }));
    state.busy = null; render();
    toast(t('{n} verwijderd uit je overzicht', { n: removed }) + (cats < list.length ? ' · ' + t('bij {n} mail(s) staat de categorie er nog; haal die in Outlook weg', { n: list.length - cats }) : ''), cats < list.length);
  }
  function multiView() {
    const list = state.multi;
    const known = list.map(x => findById(x.itemId, x.conversationId));
    const nKnown = known.filter(Boolean).length;
    if (state.busy) return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' }, h('b', null, t('Bezig… {d} van {n}', { d: state.busy.done, n: state.busy.total })),
      h('div', { class: 'prog' }, h('span', { style: `width:${Math.round(state.busy.done / state.busy.total * 100)}%` }))));
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack' },
      h('div', null, h('b', null, t('{n} mails geselecteerd', { n: list.length })), nKnown ? h('span', { class: 'muted' }, ' · ' + t('{n} staan al in je overzicht', { n: nKnown })) : null),
      h('div', { class: 'hint' }, t('Klik op een status: alle geselecteerde mails krijgen die status en de categorie.')),
      h('div', { class: 'qsgrid' }, [...visibleStatuses().map(st => h('button', { class: 'qs', type: 'button', 'data-status': st.key, onclick: () => bulkMark(st.key) },
        swatch(statusHex(st.key)), h('span', { class: 'ql' }, st.label), (autoDeadline() ? h('small', null, st.days ? tn(st.days, '{n} werkdag', '{n} werkdagen') : t('geen deadline')) : null))),
        h('button', { class: 'qs del', type: 'button', 'data-status': 'del', onclick: () => bulkRemove() }, icon('trash'), h('span', { class: 'ql' }, t('Verwijderen'))),
        h('button', { class: 'qs done', type: 'button', 'data-status': 'done', onclick: () => bulkMark('done') },
          icon('check'), h('span', { class: 'ql' }, DONE.label))]),
      h('div', { class: 'mlist' }, list.slice(0, 12).map((x, i) => h('div', { class: 'mrow' }, known[i] ? swatch(statusHex(itemKey(known[i]))) : h('span', { class: 'nodot' }),
        h('span', { class: 'ms' }, x.subject || t('(geen onderwerp)')), known[i] ? h('small', null, itemLabel(known[i])) : null)),
        list.length > 12 ? h('div', { class: 'meta' }, t('+ {n} meer', { n: list.length - 12 })) : null)));
  }
  /* Losse mail die (nog) niet in je overzicht staat: alleen de statuscategorie van de mail halen */
  async function removeCtxCat() {
    const has = (state.ctxCats || []).some(n => OUR_CATS().includes(n));
    if (!has) { toast(t('Deze mail heeft geen statuscategorie en staat niet in je overzicht; er is niets te verwijderen.')); return; }
    const ok = await ask(h('div', null, h('p', null, t('Weet je het zeker? De statuscategorie van deze mail verwijderen.')), h('p', { class: 'hint' }, t('De mail zelf blijft gewoon in Outlook staan.'))),
      { title: t('Verwijderen'), ok: t('Verwijderen'), danger: true });
    if (!ok) return;
    const done = await syncCategory(null); render();
    toast(done ? t('Categorie verwijderd') : t('De categorie kon niet verwijderd worden; haal hem in Outlook weg.'), !done);
  }
  function mailView() {
    if (state.multi && state.multi.length > 1) return multiView();
    const ctx = state.ctx;
    if (!ctx) return h('div', { class: 'empty' }, h('div', { class: 'big' }, '✉️'), t('Selecteer een mail om een status, opmerking of deadline toe te voegen.'),
      MULTI.state !== 'ok' && MULTI.state !== 'onbekend' ? h('div', { class: 'hint', style: 'margin-top:10px' }, t('Meerdere mails tegelijk werkt nog niet: installeer de add-in opnieuw met de nieuwste manifest.xml (versie 1.10 of hoger).')) : null);
    const it = findForMail(ctx);
    if (it) {
      const justReplied = it.status === 'open' && it.replyItemId === ctx.itemId && (S(it.type).waits || it.replyPending);
      const banner = justReplied ? h('div', { class: 'bar ok' }, icon('check', 'lg'), h('div', null, h('b', null, t('Dit is het antwoord waarop je wachtte')),
        it.replyPending ? t('Status is nu {s}{d}. Klaar? Klik op Afgerond.', { s: S(it.type).label, d: it.deadline ? t(' · deadline {d}', { d: fmtDate(it.deadline) }) : '' })
          : t('{s} sinds {t}{d}. Klaar? Klik op Afgerond.', { s: S(it.type).label, t: fmtTs(it.mailDate), d: it.deadline ? t(' · deadline {d}', { d: fmtDate(it.deadline) }) : '' }))) : null;
      return h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(it, { banner, showSubject: false })));
    }
    /* Nog niet gemarkeerd: één klik op een status en de mail staat in je overzicht */
    const fc = statusFromCats(state.ctxCats || []); const fromCat = fc && fc !== 'done' && STATUS[fc] ? fc : null;
    const mark = k => {
      const done = k === 'done'; const type = done ? pickDefault('actie') : k;
      const n = newItem(ctx, type);
      addLog(n, 'created', `Gemarkeerd als ${done ? DONE.label : S(k).label}` + (ctx.isSent ? ' (vanuit Verzonden items)' : ''));
      if (done) { n.status = 'afgerond'; n.doneAt = new Date().toISOString(); }
      else { n.deadline = defaultDeadline(k); if (n.deadline) addLog(n, 'deadline', `Deadline: ${fmtDate(n.deadline)}`); }
      if (!Store.put(n)) return;
      applyCat(n); render(); if (done) schedulePurge();
      toast(t('In je overzicht gezet: {s}', { s: done ? DONE.label : S(k).label }), false, [t('Ongedaan maken'), () => {
        const cur = isCurrent(n); Store.remove(n.id); if (cur) syncCategory(null); render(); }]);
    };
    const sorted = visibleStatuses().slice().sort(byOrder);
    const ctxWho = ctx.isSent ? `${t('Aan')} ${(ctx.to || []).map(c => shortName(c.displayName || c.emailAddress)).join(', ') || '—'} · ${t('verstuurd')} ${tsPlain(ctx.date)}`
      : `${t('Van')} ${shortName((ctx.from && (ctx.from.displayName || ctx.from.emailAddress)) || '—')} · ${t('ontvangen')} ${tsPlain(ctx.date)}`;
    return h('div', { class: 'scroll' }, h('div', { class: 'pad stack dp' },
      h('div', { class: 'dhead' }, h('h2', null, ctx.subject || t('(geen onderwerp)')), h('div', { class: 'who' }, ctxWho)),
      h('div', { class: 'qsgrid' }, [...sorted.map(st => h('button', { class: 'qs' + (st.key === fromCat ? ' on' : ''), type: 'button', 'data-status': st.key, onclick: () => mark(st.key) },
        h('span', { class: 'qt' }, swatch(statusHex(st.key)), h('span', { class: 'ql' }, st.label)), (autoDeadline() ? h('small', null, st.days ? tn(st.days, '{n} werkdag', '{n} werkdagen') : t('geen deadline')) : null))),
        h('button', { class: 'qs done' + (fc === 'done' ? ' on' : ''), type: 'button', 'data-status': 'done', onclick: () => mark('done') },
          icon('check'), h('span', { class: 'ql' }, DONE.label)),
        h('button', { class: 'qs del', type: 'button', 'data-status': 'del', onclick: () => removeCtxCat() }, icon('trash'), h('span', { class: 'ql' }, t('Verwijderen')))])));
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Overzicht                                                 */
  /* ------------------------------------------------------------------ */
  const receivedTs = it => it.mailDate || it.created || '';
  const sortReceived = items => items.slice().sort((a, b) => receivedTs(b).localeCompare(receivedTs(a)));
  function sortBar() {
    return h('div', { class: 'sortbar' }, h('span', { class: 'sl' }, t('Sorteren op')),
      dropdown({ label: t('Sorteren'), value: lsGet(SORT_KEY, 'deadline'), cls: 'subtle',
        options: [{ value: 'deadline', label: t('Prioriteit') }, { value: 'ontvangen', label: t('Datum ontvangen') }],
        onChange: v => { lsSet(SORT_KEY, v); render(); } }), compactToggle());
  }
  function sortItems(items) {
    const order = Object.fromEntries(BUCKETS.map((b, i) => [b[0], i]));
    return items.slice().sort((a, b) => {
      const ba = order[bucket(a)], bb = order[bucket(b)]; if (ba !== bb) return ba - bb;
      if (a.status === 'afgerond') return (b.doneAt || '').localeCompare(a.doneAt || '');
      if (a.deadline && b.deadline && a.deadline !== b.deadline) return a.deadline.localeCompare(b.deadline);
      return (b.updated || '').localeCompare(a.updated || '');
    });
  }
  /* 'in' = alles in Postvak IN (aan mij + CC) */
  const inFolder = (it, f) => { const r = roleOfItem(it); return f === 'in' ? r === 'to' || r === 'cc' || !!(it.replyPending && it.status === 'open') : r === f; };  /* antwoord binnen = staat in je Postvak IN */
  /* Map van de geselecteerde mail: zo opent het overzicht in de map waar je staat */
  const folderOfCtx = ctx => !ctx ? '' : (ctx.compose || ctx.isSent) ? 'sent' : 'in';
  function matchFilter(it, f, ignoreStatus) {
    if (!ignoreStatus && state.statusFilter && it.type !== state.statusFilter) return false;
    if (state.folder && !inFolder(it, state.folder)) return false;
    if (f === 'afgerond') return it.status === 'afgerond';
    if (it.status === 'afgerond') return false;
    if (f === 'telaat') return bucket(it) === 'telaat';
    if (f === 'vandaag') return bucket(it) === 'vandaag';
    if (f === 'wacht') return it.type === 'antwoord';
    return true;
  }
  function matchSearch(it, q) {
    if (!q) return true; q = q.toLowerCase();
    return [it.subject, contactText(it), it.delegatedTo, noteText(it), ...(it.log || []).map(e => e.text)].some(s => (s || '').toLowerCase().includes(q));
  }
  function backupDue() {
    if (!Store.items().length) return false;
    const lb = Store.data.lastBackup; if (!lb) return true;
    return (Date.now() - new Date(lb).getTime()) / 86400000 > BACKUP_REMIND_DAYS;
  }

  /* Tellers bovenaan: klik = filter */
  function kpiBar(wide) {
    const open = Store.items().filter(i => i.status !== 'afgerond');
    const c = { open: open.length, telaat: open.filter(i => bucket(i) === 'telaat').length, vandaag: open.filter(i => bucket(i) === 'vandaag').length, wacht: open.filter(i => i.type === 'antwoord').length };
    const k = (key, label, cls) => h('button', { class: 'k filter' + (cls ? ' ' + cls : '') + (state.filter === key ? ' on' : ''), type: 'button', 'data-k': key,
      onclick: () => { state.filter = state.filter === key && key !== 'open' ? 'open' : key; render(); } }, h('b', null, String(c[key])), ' ', t(label));
    return h('div', { class: 'kpibar' }, k('open', 'open'), k('telaat', 'te laat', 'red'), k('vandaag', 'vandaag', 'org'), wide ? k('wacht', 'wacht op antwoord') : null);
  }
  function searchBox(wide) {
    const input = h('input', { type: 'search', placeholder: wide ? t('Zoeken in onderwerp, afzender…') : t('Zoeken…'), value: state.search, 'aria-label': t('Zoeken'),
      oninput: e => { state.search = e.target.value; const pos = e.target.selectionStart; render(); const el = document.querySelector('.search input'); if (el) { el.focus(); el.setSelectionRange(pos, pos); } } });
    return h('label', { class: 'search' + (wide ? ' wide' : '') }, icon('search'), input);
  }
  /* Map als tabbladen */
  function folderSegs() {
    if (state.filter === 'afgerond') state.filter = 'open';
    const cur = (state.folder === 'to' || state.folder === 'cc') ? 'in' : (state.folder || '');
    const seg = (v, l) => h('button', { class: 'sg' + (cur === v ? ' on' : '') + (v === 'done' ? ' filter' : ''), type: 'button', role: 'tab', 'aria-selected': String(cur === v), 'data-value': v,
      onclick: () => { if (v === 'done') { state.filter = 'afgerond'; state.folder = ''; } else { state.folder = v; if (state.filter === 'afgerond') state.filter = 'open'; } render(); } }, t(l));
    return h('div', { class: 'segs', role: 'tablist', 'aria-label': t('Filter op map'), 'data-value': cur }, seg('in', 'Postvak IN'), seg('sent', 'Verzonden'), seg('', 'Alles'));
  }
  /* Statusfilter als chips met aantallen */
  const hasNote = it => !!noteText(it) || (it.log || []).some(e => e.kind === 'note');
  function statusBar(base) {
    const cur = state.statusFilter || '';
    const nf = h('button', { class: 'chf note' + (state.noteFilter ? ' on' : ''), type: 'button', 'data-value': 'note', title: t('Alleen mails met een opmerking'),
      onclick: () => { state.noteFilter = !state.noteFilter; render(); } }, icon('pen', 'sm'), t('Opmerking'), ' ', h('em', null, String(base.filter(hasNote).length)));
    const list = Object.values(STATUS).filter(st => !st.hidden || base.some(i => i.type === st.key)).sort(byChip);
    const lbl = st => { const w = st.label.split(' ')[0]; return w.length > 9 ? w.slice(0, 5) + '.' : w; };
    const chip = (v, label, n, hex, full) => h('button', { class: 'chf' + (cur === v ? ' on' : ''), type: 'button', 'data-value': v, title: full || label,
      onclick: () => { state.statusFilter = cur === v ? '' : v; render(); } }, hex ? h('i', { style: `background:${hex}` }) : null, label, ' ', h('em', null, String(n)));
    return h('div', { class: 'chips', role: 'group', 'aria-label': t('Filter op status'), 'data-value': cur },
      chip('', t('Alle'), base.length), nf, h('span', { class: 'chsep' }), h('div', { class: 'chscroll' }, list.map(st => chip(st.key, lbl(st), base.filter(i => i.type === st.key).length, statusHex(st.key), st.label))));
  }
  const UI_COMPACT_KEY = 'mo_ui_compact_v1';
  const UI_PIN_KEY = 'mo_ui_pins_v1';
  const UI_WIDTH_KEY = 'mo_ui_width_v1';
  const pinned = id => lsGet(UI_PIN_KEY, []).includes(id);
  function togglePin(id) { const ids = lsGet(UI_PIN_KEY, []).filter(x => x !== id); if (!pinned(id)) ids.push(id); lsSet(UI_PIN_KEY, ids); render(); }
  function compactToggle() { const compact = lsGet(UI_COMPACT_KEY, false); return h('div', { class: 'view-switch', role: 'group', 'aria-label': 'Weergave' },
    h('button', { type: 'button', class: 'view-switch-btn' + (!compact ? ' on' : ''), title: 'Normale weergave', 'aria-label': 'Normale weergave', 'aria-pressed': String(!compact), onclick: () => { lsSet(UI_COMPACT_KEY, false); render(); } }, '☷'),
    h('button', { type: 'button', class: 'view-switch-btn' + (compact ? ' on' : ''), title: 'Compacte weergave', 'aria-label': 'Compacte weergave', 'aria-pressed': String(compact), onclick: () => { lsSet(UI_COMPACT_KEY, true); render(); } }, '≡')); }
  function quickStatus(it) { return h('select', { class: 'quick-status', title: 'Status direct wijzigen', 'aria-label': 'Status direct wijzigen', value: it.status === 'afgerond' ? 'done' : it.type,
    onclick: e => e.stopPropagation(), onkeydown: e => e.stopPropagation(), onchange: e => { e.stopPropagation(); const v = e.target.value; if (v === 'done') Act.done(it); else if (it.status === 'afgerond') { Act.reopen(it); setTimeout(() => { const fresh = Store.get(it.id); if (fresh && v !== fresh.type) Act.setType(fresh, v); }, 50); } else Act.setType(it, v); } },
    [...visibleStatuses().map(st => h('option', { value: st.key }, st.label)), h('option', { value: 'done' }, 'Afgerond')]); }
  function resizeHandle() { return h('div', { class: 'split-handle', role: 'separator', tabindex: 0, title: 'Sleep om de breedte van de lijst aan te passen', 'aria-label': 'Breedte maillijst', 'aria-orientation': 'vertical',
    onpointerdown: e => { e.preventDefault(); const handle = e.currentTarget, split = handle.parentElement; handle.setPointerCapture(e.pointerId); const move = ev => { const box = split.getBoundingClientRect(); const pct = Math.max(22, Math.min(65, (ev.clientX - box.left) / box.width * 100)); split.style.setProperty('--list-width', pct + '%'); }; const end = () => { const pct = parseFloat(split.style.getPropertyValue('--list-width')); if (Number.isFinite(pct)) lsSet(UI_WIDTH_KEY, pct); handle.removeEventListener('pointermove', move); handle.removeEventListener('pointerup', end); handle.removeEventListener('pointercancel', end); }; handle.addEventListener('pointermove', move); handle.addEventListener('pointerup', end); handle.addEventListener('pointercancel', end); },
    onkeydown: e => { if (!['ArrowLeft','ArrowRight'].includes(e.key)) return; e.preventDefault(); const split = e.currentTarget.parentElement; const next = Math.max(22, Math.min(65, lsGet(UI_WIDTH_KEY, 34) + (e.key === 'ArrowRight' ? 2 : -2))); lsSet(UI_WIDTH_KEY, next); split.style.setProperty('--list-width', next + '%'); } }); }
  let closeItemMenu = null;
  function showItemContextMenu(e, it) {
    if (MODE === 'compose') return;
    e.preventDefault(); e.stopPropagation();
    closeItemMenu?.();
    const menu = h('div', { class: 'item-context-menu', role: 'menu', 'aria-label': 'Acties voor e-mail' });
    const add = (label, fn, disabled) => menu.appendChild(h('button', { type: 'button', role: 'menuitem', disabled: !!disabled, onclick: ev => { ev.stopPropagation(); close(); fn(); } }, label));
    let outside, key, scroll;
    const close = () => { closeItemMenu = null; menu.remove(); document.removeEventListener('pointerdown', outside, true); document.removeEventListener('keydown', key, true); document.removeEventListener('scroll', scroll, true); };
    add(pinned(it.id) ? '★ Losmaken' : '☆ Vastzetten', () => togglePin(it.id));
    menu.appendChild(h('div', { class: 'context-divider', role: 'separator' }));
    visibleStatuses().forEach(st => add((it.status !== 'afgerond' && it.type === st.key ? '✓ ' : '') + st.label, () => {
      if (it.status === 'afgerond') Act.reopen(it, st.key);
      else if (it.type !== st.key) Act.setType(it, st.key);
    }));
    menu.appendChild(h('div', { class: 'context-divider', role: 'separator' }));
    add(it.status === 'afgerond' ? 'Heropenen' : '✓ Afgerond', () => it.status === 'afgerond' ? Act.reopen(it) : Act.done(it));
    if (it.status !== 'afgerond') {
      add('+1 werkdag', () => Act.postpone(it, 1, true));
      add('+1 week', () => Act.postpone(it, 7, false));
    }
    closeItemMenu = close;
    document.body.appendChild(menu);
    const rect = menu.getBoundingClientRect();
    menu.style.left = Math.max(6, Math.min(e.clientX, window.innerWidth - rect.width - 6)) + 'px';
    menu.style.top = Math.max(6, Math.min(e.clientY, window.innerHeight - rect.height - 6)) + 'px';
    outside = ev => { if (!menu.contains(ev.target)) close(); };
    key = ev => { if (ev.key === 'Escape') close(); };
    scroll = ev => { if (!menu.contains(ev.target)) close(); };
    document.addEventListener('pointerdown', outside, true);
    document.addEventListener('keydown', key, true);
    document.addEventListener('scroll', scroll, true);
    menu.querySelector('button')?.focus();
  }
  function overviewList() {
    const all = Store.items();
    const wide = state.wide;
    const doneHint = state.filter === 'afgerond' && !lsGet(KEEP_DONE_KEY, false) ? h('div', { class: 'hint', style: 'padding:10px 14px 0' },
      t('Afgeronde mails gaan uit de add-in zodra de categorie Afgerond op de mail staat; in Outlook blijven ze die categorie houden. Staat hier nog een mail, open hem dan één keer met het paneel.')) : null;
    const base = all.filter(i => matchFilter(i, state.filter, true) && matchSearch(i, state.search));
    const byRecv = lsGet(SORT_KEY, 'deadline') === 'ontvangen';
    const picked = base.filter(i => (!state.statusFilter || i.type === state.statusFilter) && (!state.noteFilter || hasNote(i)));
    const sortedBase = byRecv ? sortReceived(picked) : sortItems(picked);
    const shown = sortedBase.slice().sort((a,b) => Number(pinned(b.id)) - Number(pinned(a.id)));
    const groups = shown.some(i => pinned(i.id)) ? [['pinned', 'Vastgezet', shown.filter(i => pinned(i.id))], ...(byRecv ? [['recv', null, shown.filter(i => !pinned(i.id))]] : BUCKETS.map(([k, label]) => [k, label, shown.filter(i => !pinned(i.id) && bucket(i) === k)]).filter(g => g[2].length))] : byRecv ? (shown.length ? [['recv', null, shown]] : []) : BUCKETS.map(([k, label]) => [k, label, shown.filter(i => bucket(i) === k)]).filter(g => g[2].length);
    return h('div', { class: 'ovl' + (lsGet(UI_COMPACT_KEY, false) ? ' compact' : ''), style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('div', { class: 'ovtools' + (wide ? ' wide' : '') },
        wide ? null : searchBox(false),
        folderSegs(),
        sortBar(),
        statusBar(base)),
      h('div', { class: 'scroll' }, doneHint,
        groups.length ? groups.map(([k, label, list]) => [
          label ? h('div', { class: 'grp' + (k === 'telaat' ? ' late' : '') }, t(label), h('span', { class: 'n' }, String(list.length))) : null,
          list.map(it => listRow(it))])
        : h('div', { class: 'empty' },
            all.length ? t('Niets gevonden.') :
            [t('Je overzicht is nog leeg.'), h('br'), t('Selecteer een mail en klik op een status.')])),
      MODE !== 'dialog' ? h('div', { class: 'foot' },
        Store.data.lastBackup ? t('Laatste back-up: {t}', { t: fmtTs(Store.data.lastBackup) }) : t('Laatste back-up: nooit'),
        h('span', { style: 'flex:1' }),
        h('button', { class: 'b sub' + (backupDue() ? ' due' : ''), type: 'button', title: t('Back-up en herstel'), onclick: () => { state.view = 'backup'; render(); } }, t('Back-up maken'))) : null);
  }
  function listRow(it) {
    const sel = state.selectedId === it.id && state.wide;
    const note = noteText(it);
    let who = contactShort(it);
    if (it.delegatedTo && (!state.wide || note)) who += ' → ' + it.delegatedTo;
    if (it.replyReceived && (S(it.type).waits || it.replyPending) && it.status === 'open') who += ' · ' + t('antwoord ontvangen');
    const qb = (label, title, fn, cls) => h('button', { class: 'qab' + (cls ? ' ' + cls : ''), type: 'button', title, 'aria-label': title, onclick: e => { e.stopPropagation(); fn(); }, onkeydown: e => e.stopPropagation() }, label);
    const qa = it.status === 'afgerond' ? null : h('div', { class: 'qa' },
      qb('+1d', t('1 werkdag uitstellen'), () => Act.postpone(it, 1, true)),
      qb('+1w', t('1 week uitstellen'), () => Act.postpone(it, 7, false)),
      qb(icon('check'), t('Afgerond'), () => { Act.done(it); toast(t('Afgerond'), false, [t('Ongedaan maken'), () => Act.reopen(it)]); }, 'ok'));
    return h('div', { class: 'it' + (sel ? ' sel' : ''), role: 'button', tabindex: 0, title: it.subject, oncontextmenu: e => showItemContextMenu(e, it),
      onclick: () => {
        state.selectedId = it.id; state.view = 'detail'; state.editingNote = null; render();
        if (MODE === 'read' && !state.wide && lsGet(OPEN_CLICK_KEY, false)) { const mid = it.mainItemId || it.replyItemId; if (mid) openMail(mid); }
      },
      onkeydown: e => { if (e.key === 'Enter') e.currentTarget.click(); } },
      h('span', { class: 'bar4', style: `background:${statusHex(itemKey(it))}`, title: itemLabel(it) }),
      h('div', { class: 'mid' },
        h('div', { class: 's' }, listSubj(it.subject)),
        h('div', { class: 'c' }, who),
        note && (state.wide || lsGet(NOTE_LIST_KEY, true)) ? h('div', { class: 'ln' }, icon('pen', 'sm'), h('span', { class: 'lnt' }, note))
          : state.wide && it.delegatedTo ? h('div', { class: 'ln' }, '→ ', t('gedelegeerd aan {n}', { n: it.delegatedTo })) : null),
      h('div', { class: 'right' }, dueBlock(it)));
  }
  function overviewView() {
    if (state.view === 'backup') return backupView();
    if (state.view === 'statuses') return statusesView();
    const sel = state.selectedId && Store.get(state.selectedId);
    if (state.wide) {
      return h('div', { class: 'split resizable', style: '--list-width:' + Math.max(22, Math.min(65, Number(lsGet(UI_WIDTH_KEY, 34)) || 34)) + '%' },
        h('div', { class: 'listcol' }, overviewList()),
        resizeHandle(),
        h('div', { class: 'detcol' }, sel ? detailWide(sel) : h('div', { class: 'empty' }, t('Kies links een mail.'))));
    }
    if (state.view === 'detail' && sel) {
      return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
        h('button', { class: 'back', type: 'button', onclick: () => { state.view = 'list'; render(); } }, icon('back'), t('Overzicht')),
        h('div', { class: 'scroll' }, h('div', { class: 'pad' }, detailView(sel, { showOpen: true }))));
    }
    return overviewList();
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Back-up en herstel                                        */
  /* ------------------------------------------------------------------ */
  /* ------------------------------------------------------------------ */
  /* Weergave: Statussen beheren                                         */
  /* ------------------------------------------------------------------ */
  const PALETTE = [0, 1, 3, 4, 5, 7, 8, 9, 10, 12];
  function saveStatuses(msg) { Store.data.statusesUpdated = new Date().toISOString(); rebuildStatus(); if (Store.save() && msg) toast(msg); render(); }
  function statusRow(st, idx, list) {
    const known = Object.keys(lsGet(COLOR_KEY, {}));
    const exists = known.includes(st.cat);
    const used = Store.items().filter(i => (st.key === 'done' ? i.status === 'afgerond' : i.type === st.key)).length;
    const setCat = name => {
      name = (name || '').trim(); if (!name || name === st.cat) return;
      const cur = lsGet(COLOR_KEY, {})[st.cat];                          // neem je huidige kleur mee naar een nieuwe categorie
      if (cur && /\d+/.test(cur) && !known.includes(name)) st.color = 'Preset' + cur.match(/\d+/)[0];
      st.oldCats = [...new Set([...(st.oldCats || []), st.cat])].filter(c => c !== name);
      st.cat = name;
    };
    const nameInp = h('input', { class: 'inp', value: st.label, 'aria-label': t('Naam'), onchange: e => {
      const v = e.target.value.trim(); if (!v) { e.target.value = st.label; return; }
      const follow = st.cat === st.label || !known.includes(st.cat);     // categorie loopt mee met de naam
      const old = st.cat; st.label = v;
      if (follow && v !== st.cat) {
        setCat(v);
        if (exists) { ensureCategory(st.cat, st.color).then(() => { saveStatuses(); toast(t('Categorie "{c}" aangemaakt in Outlook (zelfde kleur). De oude categorie "{o}" staat nog in Outlook; verwijder hem daar als je hem niet meer gebruikt.', { c: st.cat, o: old })); }); return; }
      }
      saveStatuses(t('Opgeslagen — geldt voor alle mails met deze status'));
    } });
    const catOpts = [...new Set([...known, st.cat])].sort((a, b) => a.localeCompare(b));
    const usedBy = c => (Store.data.statuses || []).find(x => x !== st && x.cat === c);
    const colorMap = lsGet(COLOR_KEY, {});
    const catSel = dropdown({ label: t('Outlook-categorie'), value: st.cat, cls: 'wide', onChange: v => {
        if (v === '__new__') v = st.label;
        if (st.label === st.cat) st.label = v;          /* naam liep gelijk met de categorie: loopt mee */
        setCat(v);
        saveStatuses(t('Categorie gewijzigd. Mails krijgen de nieuwe categorie zodra je ze opent met het paneel.'));
      }, options: [...catOpts.map(c => ({ value: c, label: c, hex: known.includes(c) ? catHex(c) : PRESET_HEX[parseInt(String(st.color).replace(/\D/g, ''), 10) || 12],
        hint: !known.includes(c) ? t('nieuw, nog niet in Outlook') : usedBy(c) ? t('ook bij {s}', { s: usedBy(c).label }) : null })),
        ...(!known.includes(st.label) && st.cat !== st.label ? [{ value: '__new__', label: t('Nieuwe categorie "{s}"', { s: st.label }) }] : [])] });
    void colorMap;
    const daysSel = dropdown({ label: t('Standaard deadline'), value: st.days || 0, onChange: v => { st.days = v; saveStatuses(t('Opgeslagen — geldt voor nieuwe markeringen')); },
      options: [0, 1, 2, 3, 5, 10].map(n => ({ value: n, label: n ? tn(n, '{n} werkdag', '{n} werkdagen') : t('Geen deadline') })) });
    const move = d => { const j = idx + d; if (j < 0 || j >= list.length || list[j].key === 'done') return; [list[idx], list[j]] = [list[j], list[idx]]; saveStatuses(); };
    const open = state.editStatus === st.key;
    const summary = [!exists ? t('categorie wordt aangemaakt') : st.cat !== st.label ? t('categorie {c}', { c: st.cat }) : null, st.key !== 'done' && autoDeadline() ? (st.days ? tn(st.days, '{n} werkdag', '{n} werkdagen') : t('geen deadline')) : null,
      st.hidden ? t('verborgen') : null, used ? tn(used, '{n} mail', '{n} mails') : null].filter(Boolean).join(' · ');
    if (!open) return h('div', { class: 'strow compact' + (st.hidden ? ' hid' : '') },
      h('div', { class: 'row', style: 'flex-wrap:nowrap' }, swatch(statusHex(st.key)),
        h('div', { style: 'flex:1;min-width:0' }, h('div', { class: 'stname' }, st.label), h('div', { class: 'meta' }, summary)),
        st.key !== 'done' ? [
          h('button', { class: 'iconbtn', type: 'button', title: t('Omhoog'), 'aria-label': t('Omhoog'), disabled: idx === 0, onclick: () => move(-1) }, icon('up')),
          h('button', { class: 'iconbtn', type: 'button', title: t('Omlaag'), 'aria-label': t('Omlaag'), onclick: () => move(1) }, icon('down'))] : null,
        h('button', { class: 'iconbtn', type: 'button', title: t('Bewerken'), 'aria-label': t('Bewerken'), onclick: () => { state.editStatus = st.key; render(); } }, icon('pen'))));
    return h('div', { class: 'strow' + (st.hidden ? ' hid' : '') },
      h('div', { class: 'row', style: 'flex-wrap:nowrap' },
        swatch(statusHex(st.key)), nameInp,
        st.key !== 'done' ? [
          h('button', { class: 'iconbtn', type: 'button', title: st.hidden ? t('Weer tonen') : t('Verbergen'), 'aria-label': st.hidden ? t('Weer tonen') : t('Verbergen'),
            onclick: () => { st.hidden = !st.hidden; saveStatuses(st.hidden ? t('Verborgen — bestaande mails houden deze status') : t('Weer zichtbaar')); } }, icon(st.hidden ? 'eyeoff' : 'eye')),
          h('button', { class: 'iconbtn', type: 'button', title: used ? t('In gebruik bij {n} mail(s); verberg hem in plaats van verwijderen', { n: used }) : t('Verwijderen'), 'aria-label': t('Verwijderen'), disabled: !!used,
            onclick: async () => { if (!(await ask(t('Status "{s}" verwijderen?', { s: st.label }), { ok: t('Verwijderen'), danger: true }))) return; list.splice(idx, 1); state.editStatus = null; saveStatuses(t('Verwijderd')); } }, icon('trash'))] : null),
      h('div', { class: 'stset' },
        h('label', null, h('span', { class: 'lbl' }, t('Outlook-categorie')), catSel),
        st.key !== 'done' && autoDeadline() ? h('label', null, h('span', { class: 'lbl' }, t('Standaard deadline')), daysSel) : null,
        h('label', { class: 'palf' }, h('span', { class: 'lbl' }, t('Kleur')), h('div', { class: 'pal', role: 'radiogroup', 'aria-label': t('Kleur') }, PRESET_HEX.map((hex, n) => {
          const curN = exists ? parseInt(String(lsGet(COLOR_KEY, {})[st.cat] || '').replace(/\D/g, ''), 10) : parseInt(String(st.color).replace(/\D/g, ''), 10);
          return h('button', { type: 'button', class: 'pc' + (curN === n ? ' on' : ''), style: `background:${hex}`, title: t('Kleur'), 'aria-label': t('Kleur') + ' ' + n, 'data-preset': n,
            onclick: async () => {
              st.color = 'Preset' + n;
              if (!exists) { saveStatuses(); return; }
              const ok = await recolorCategory(st.cat, 'Preset' + n);
              saveStatuses(ok ? t('Kleur van "{c}" aangepast in Outlook', { c: st.cat }) : null);
              if (!ok) toast(t('Kon de kleur niet aanpassen. Wijzig hem in Outlook (Categoriseren → Categorieën beheren).'), true);
            } });
        })))),
      !exists ? h('div', { class: 'hint' }, t('Categorie "{c}" bestaat nog niet. Kies een kleur; klik op Klaar en hij wordt aangemaakt in Outlook. Hij blijft daar staan, ook als je de add-in verwijdert.', { c: st.cat })) : null,
      st.key !== 'done' ? h('div', { class: 'row', style: 'gap:16px' },
        h('label', { class: 'cb' }, h('input', { type: 'checkbox', checked: !!st.waits, onchange: e => { st.waits = e.target.checked; saveStatuses(); } }), t('Wacht op reactie (antwoord herkennen)')),
        h('label', { class: 'cb' }, h('input', { type: 'checkbox', checked: !!st.delegate, onchange: e => { st.delegate = e.target.checked; saveStatuses(); } }), t('Veld "aan wie"'))) : null,
      h('div', { class: 'row', style: 'justify-content:space-between' },
        h('span', { class: 'meta' }, used ? tn(used, '{n} mail met deze status', '{n} mails met deze status') : t('Nog niet in gebruik')),
        h('button', { class: 'b sm' + (exists ? '' : ' p'), type: 'button', onclick: async () => {
          if (!exists) { const ok = await ensureCategory(st.cat, st.color); toast(ok ? t('Categorie "{c}" aangemaakt in Outlook', { c: st.cat }) : t('Kon de categorie niet aanmaken. Hij wordt opnieuw geprobeerd bij het eerste gebruik.'), !ok); }
          state.editStatus = null; render(); } }, t('Klaar'))));
  }
  function statusesView() {
    const list = Store.data.statuses;
    if (!state.catsFresh) { state.catsFresh = true; loadCategoryColors().then(l => { if (l) render(); }).catch(() => {}); }  /* nieuwe categorieën uit Outlook ophalen */
    const doneIdx = list.findIndex(x => x.key === 'done');
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('button', { class: 'back', type: 'button', onclick: () => { state.view = 'list'; state.editStatus = null; state.catsFresh = false; render(); } }, icon('back'), t('Terug naar overzicht')),
      h('div', { class: 'scroll' }, h('div', { class: 'pad stack', style: (state.wide ? 'max-width:760px;' : '') + 'gap:8px' },
        h('h3', { style: 'margin:0;font-size:15px' }, t('Statussen beheren')),
        h('div', { class: 'hint' }, t('Elke status is een Outlook-categorie. Maak je hier een nieuwe status, dan maakt de add-in de categorie in Outlook. Die blijft staan, ook als je de add-in verwijdert. Je kunt ook een bestaande categorie kiezen.')),
        h('div', { class: 'hint' }, t('Een nieuwe naam of categorie geldt meteen voor alle mails met die status. De categorie op de mail zelf wordt bijgewerkt zodra je de mail opent met het paneel.')),
        list.map((st, i) => st.key === 'done' ? null : statusRow(st, i, list)),
        h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => {
          const usedC = new Set(list.map(x => x.color)); const knownC = Object.values(lsGet(COLOR_KEY, {})).map(String);
          const n = PALETTE.find(k => !usedC.has('Preset' + k) && !knownC.some(c => c.replace(/\D/g, '') === String(k))) ?? PALETTE.find(k => !usedC.has('Preset' + k)) ?? 12;
          let name = t('Nieuwe status'); for (let i = 2; list.some(x => x.label === name || x.cat === name); i++) name = t('Nieuwe status') + ' ' + i;
          list.splice(doneIdx < 0 ? list.length : doneIdx, 0, { key: 'st_' + uid(), label: name, cat: name, color: 'Preset' + n, days: 3 });
          state.editStatus = list[doneIdx < 0 ? list.length - 1 : doneIdx].key;
          saveStatuses(t('Status toegevoegd — geef hem een naam en kleur'));
          setTimeout(() => { const el = document.querySelector('.strow:not(.compact) input.inp'); if (el) { el.focus(); el.select(); } }, 0);
        } }, t('+ Status toevoegen'))),
        h('div', { class: 'divider' }),
        h('div', { class: 'hint' }, t('Afgerond (vast, kan niet verborgen of verwijderd worden):')),
        doneIdx >= 0 ? statusRow(list[doneIdx], doneIdx, list) : null)));
  }

  /* ------------------------------------------------------------------ */
  /* Weergave: Instellingen                                              */
  /* ------------------------------------------------------------------ */
  function settingsHelp() {
    const rows = [
      [t('Standaard deadline bij een nieuwe status'), t('Kies je een status met een termijn, dan vult de add-in zelf een deadline in (aantal werkdagen vanaf vandaag). Uit: je kiest de deadline altijd zelf.')],
      [t('Na een antwoord status naar "{s}"', { s: S(replyTarget()).label }), t('Komt er antwoord op een mail waarop je wacht, dan springt de status vanzelf naar deze status, omdat de bal weer bij jou ligt. Standaard uit: een status verandert dan alleen als je er zelf op klikt.')]]
    if (MODE === 'read') rows.push(
      [t('Mail met een status-categorie vanzelf toevoegen'), t('Geef je een mail in Outlook zelf een categorie die bij een status hoort, dan komt hij ook vanzelf in je overzicht. Uit: alleen via de knoppen in deze add-in.')],
      [t('Opmerking tonen in de lijst van het zijpaneel'), t('Toont onder elke mail in de lijst je opmerking in een geel kaartje. Uit: de lijst wordt korter en past meer mails; de opmerking staat nog wel bij het detail.')],
      [t('Mailvoorbeeld tonen in het zijpaneel'), t('Toont onder een mail in het overzicht een voorbeeld van de inhoud. Externe afbeeldingen worden nooit geladen.')],
      [t('Klik op een mail in het overzicht opent hem ook in Outlook'), t('Een klik op een mail in je overzicht opent die mail ook in een apart Outlook-venster.')],
      [t('Afgeronde mails bewaren'), t('Uit: een mail die je afrondt verdwijnt na korte tijd uit je overzicht, met opmerking en logboek. Aan: hij blijft staan onder Afgerond (kost wel opslagruimte).')]);
    if (Sync.available()) rows.push([t('Synchroniseren via je mailbox'), t('Bewaart een compacte kopie van je gegevens (maximaal 32 kB) in je eigen mailbox, zodat je overzicht ook op een andere computer of in Outlook op het web klopt. Er gaat niets naar een externe server.')]);
    return h('div', { class: 'helpbox', role: 'note' }, rows.map(r => h('div', { class: 'hr' }, h('b', null, r[0]), h('span', null, r[1]))));
  }

  function settingsView() {
    const lang = lsGet(LANG_KEY, 'auto'), theme = lsGet(THEME_KEY, 'auto');
    const go = (tab, view) => { state.tab = tab; state.view = view; render(); };
    const link = (ic, title, fn) => h('button', { class: 'setlink', type: 'button', onclick: fn }, icon(ic), h('span', { class: 'm' }, h('b', null, title)), icon('down', 'sm chev'));
    const opt = (key, def, text, onSet) => h('label', { class: 'cb' }, h('input', { type: 'checkbox', checked: lsGet(key, def), 'aria-label': text,
      onchange: e => { lsSet(key, e.target.checked); if (onSet) onSet(e.target.checked); render(); } }), text);
    const syncNote = Sync.enabled() && Sync.info.error ? t('Synchroniseren mislukt: {e}', { e: Sync.info.error })
      : Sync.enabled() && Sync.info.last ? t('Laatst opgeslagen in je mailbox: {t} · {k} kB van 32 kB', { t: fmtTs(Sync.info.last), k: Math.round(Sync.info.size / 1024 * 10) / 10 }) : null;
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('button', { class: 'back', type: 'button', onclick: () => { state.view = state.prevView && state.prevView !== 'settings' ? state.prevView : 'list'; render(); } }, icon('back'), t('Terug')),
      h('div', { class: 'scroll' }, h('div', { class: 'pad stack', style: state.wide ? 'max-width:560px' : '' },
        h('h3', { style: 'margin:0;font-size:15px' }, t('Instellingen')),
        h('div', { class: 'grid2' },
          h('div', { class: 'field' }, h('span', { class: 'lbl' }, t('Taal')),
            dropdown({ label: t('Taal'), value: lang, cls: 'wide', options: [{ value: 'auto', label: t('Automatisch') }, { value: 'nl', label: 'Nederlands' }, { value: 'en', label: 'English' }],
              onChange: v => { transition(() => { lsSet(LANG_KEY, v); detectLang(); document.documentElement.lang = LANG; lastKey = screenKey(); renderNow(); }); } })),
          h('div', { class: 'field' }, h('span', { class: 'lbl' }, t('Thema')),
            dropdown({ label: t('Thema'), value: theme, cls: 'wide', options: [{ value: 'auto', label: t('Automatisch') }, { value: 'light', label: t('Licht') }, { value: 'dark', label: t('Donker') }],
              onChange: v => { transition(() => { lsSet(THEME_KEY, v); applyTheme(); lastKey = screenKey(); renderNow(); }); } }))),
        h('div', { class: 'field setopts' }, h('span', { class: 'lbl helplbl' }, t('Opties'),
            h('button', { class: 'helpbtn' + (state.helpOpen ? ' on' : ''), type: 'button', title: t('Uitleg bij de opties'), 'aria-label': t('Uitleg bij de opties'), 'aria-expanded': state.helpOpen ? 'true' : 'false',
              onclick: () => { state.helpOpen = !state.helpOpen; render(); } }, '?')),
          state.helpOpen ? settingsHelp() : null,
          opt(AUTO_DL_KEY, false, t('Standaard deadline bij een nieuwe status')),
          opt(REPLY_ACT_KEY, false, t('Na een antwoord status naar "{s}"', { s: S(replyTarget()).label })),
          MODE === 'read' ? opt(AUTO_CAT_KEY, false, t('Mail met een status-categorie vanzelf toevoegen')) : null,
          MODE === 'read' ? opt(NOTE_LIST_KEY, true, t('Opmerking tonen in de lijst van het zijpaneel')) : null,
          MODE === 'read' ? opt(PANE_PREVIEW_KEY, true, t('Mailvoorbeeld tonen in het zijpaneel')) : null,
          MODE === 'read' ? opt(OPEN_CLICK_KEY, false, t('Klik op een mail in het overzicht opent hem ook in Outlook')) : null,
          MODE === 'read' ? opt(KEEP_DONE_KEY, false, t('Afgeronde mails bewaren'), on => { if (!on) schedulePurge(500); }) : null,
          Sync.available() ? opt(SYNC_PREF, true, t('Synchroniseren via je mailbox'), on => { if (on) Sync.pull().then(() => { Sync.push().then(() => render()); }); }) : null,
          syncNote ? h('span', { class: 'hint' }, syncNote) : null),
        MODE === 'read' && MULTI.state !== 'ok' && MULTI.state !== 'onbekend' ? h('div', { class: 'hint' },
          t('Meerdere mails tegelijk werkt nog niet ({r}). Installeer de add-in opnieuw met de nieuwste manifest.xml.', { r: MULTI.state })) : null,
        MODE === 'read' ? h('div', { class: 'setlinks' },
          link('tag', t('Statussen beheren'), () => go('overzicht', 'statuses')),
          link('shield', t('Back-up en herstel'), () => go('overzicht', 'backup'))) : null,
        h('div', { class: 'meta' }, t('Versie {v}', { v: VERSION })))));
  }

  function backupView() {
    const snaps = Store.snapshots().slice().reverse();
    const sum = Backup.summary(Store.data);
    const r = state.restore;
    const fileInput = h('input', { type: 'file', accept: '.json,application/json,text/plain', style: 'display:none', onchange: e => {
      const f = e.target.files && e.target.files[0]; if (!f) return;
      const rd = new FileReader(); rd.onload = () => checkRestore(String(rd.result), f.name); rd.readAsText(f);
    } });
    const pasteTa = h('textarea', { class: 'ta', placeholder: t('Of plak hier de tekst van een back-up…'), style: 'min-height:56px' });
    return h('div', { style: 'display:flex;flex-direction:column;min-height:0;flex:1' },
      h('button', { class: 'back', type: 'button', onclick: () => { state.view = state.selectedId && !state.wide ? 'detail' : 'list'; state.restore = null; render(); } }, icon('back'), t('Terug naar overzicht')),
      h('div', { class: 'scroll' }, h('div', { class: 'pad stack', style: state.wide ? 'max-width:760px' : '' },
        h('div', { class: 'card' },
          h('h3', null, t('Back-up maken')),
          h('div', { class: 'meta' }, t('{a} mails · {b} open · {c} opmerkingen · {k} kB', { a: sum.items, b: sum.open, c: sum.notes, k: Store.sizeKB() })),
          h('div', { class: 'meta' }, t('Laatste back-up: '), Store.data.lastBackup ? fmtTs(Store.data.lastBackup) : t('nog nooit')),
          h('div', { class: 'row' },
            h('button', { class: 'b p', type: 'button', onclick: async () => {
              if (!(await confirmSensitive(t('Back-up downloaden')))) return;
              if (download(Backup.fileName(), Backup.build(), 'application/json')) { Backup.markDone(); toast('Back-up gedownload. Bewaar hem in je OneDrive-map.'); render(); }
              else toast('Downloaden lukt niet. Gebruik "Kopiëren".', true);
            } }, icon('save'), t('Back-up downloaden')),
            h('button', { class: 'b', type: 'button', onclick: async () => {
              if (!(await confirmSensitive(t('Kopiëren')))) return;
              if (await copyText(Backup.build())) { Backup.markDone(); toast('Back-up gekopieerd. Plak hem alleen in je werkmail aan jezelf of een document op je werk-OneDrive.'); render(); }
              else toast('Kopiëren lukt niet in deze versie van Outlook.', true);
            } }, icon('copy'), t('Kopiëren'))),
          h('div', { class: 'hint' }, t('Bewaar het bestand alleen in je werk-OneDrive, dan staat het veilig binnen je bedrijf. Lukt downloaden niet, kies dan "Kopiëren" en plak de tekst in een mail aan je eigen werkadres.'))),
        h('div', { class: 'card' },
          h('h3', null, t('Herstellen')),
          r ? restorePreview(r) : [
            h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => fileInput.click() }, t('Back-upbestand kiezen…')), fileInput),
            pasteTa,
            h('div', { class: 'row' }, h('button', { class: 'b', type: 'button', onclick: () => checkRestore(pasteTa.value, t('geplakte tekst')) }, t('Controleren'))),
            h('div', { class: 'hint' }, t('Je ziet eerst wat er in de back-up staat. Pas daarna kies je Vervangen of Samenvoegen.'))]),
        h('div', { class: 'card' },
          h('h3', null, t('Automatische momentopnamen')),
          h('div', { class: 'hint' }, t('Elke dag bewaart de add-in automatisch een kopie (laatste 7 dagen), en vlak voor elk herstel of elke update. Hiermee draai je een vergissing terug. Let op: deze kopieën staan op deze pc; maak voor een nieuwe pc een back-up hierboven.')),
          snaps.length ? snaps.map(s => { const ss = Backup.summary(s.data); return h('div', { class: 'snap' },
            h('div', { class: 'm' }, `${fmtTs(s.ts)} — ${t(s.reason)}`, h('small', null, t('{a} mails · {c} opmerkingen', { a: ss.items, c: ss.notes }))),
            h('button', { class: 'b sm', type: 'button', onclick: () => { state.restore = { data: migrate(clone(s.data)), source: t('momentopname van {t}', { t: fmtTs(s.ts) }), summary: ss }; render(); } }, t('Terugzetten…'))); })
            : h('div', { class: 'meta' }, t('Nog geen momentopnamen. De eerste wordt morgen gemaakt.'))))));
  }
  function checkRestore(text, source) {
    try { const o = Backup.parse(text); state.restore = { data: o.data, source: o.exported ? t('{s} (gemaakt {t})', { s: t(source), t: fmtTs(o.exported) }) : t(source), summary: Backup.summary(o.data) }; render();
      if (o.dropped) toast(t('{n} onderdeel/onderdelen uit de back-up overgeslagen, omdat ze niet klopten.', { n: o.dropped }), true); }
    catch (e) { toast(e.message, true); }
  }
  function restorePreview(r) {
    const cur = Backup.summary(Store.data);
    return [
      h('div', { class: 'preview' }, h('b', null, t('In de back-up: ')), t('{a} mails, {b} open, {c} opmerkingen', { a: r.summary.items, b: r.summary.open, c: r.summary.notes }), h('br'),
        h('span', { class: 'meta' }, t('Bron: {s}', { s: r.source })), h('br'),
        h('b', null, t('Nu in je overzicht: ')), t('{a} mails, {c} opmerkingen', { a: cur.items, c: cur.notes })),
      h('div', { class: 'hint' }, h('b', null, t('Vervangen')), t(': je huidige gegevens worden vervangen door de back-up. '), h('b', null, t('Samenvoegen')), t(': wat ontbreekt wordt aangevuld, niets wordt verwijderd. In beide gevallen wordt eerst automatisch een momentopname gemaakt, zodat je dit kunt terugdraaien.')),
      h('div', { class: 'row' },
        h('button', { class: 'b p', type: 'button', onclick: async () => { if (await ask(t('Je huidige gegevens worden vervangen door deze back-up. Er wordt eerst automatisch een momentopname gemaakt.'), { title: t('Back-up terugzetten'), ok: t('Vervangen') })) { if (Backup.replace(r.data)) { state.restore = null; toast('Hersteld'); state.view = 'list'; render(); } } } }, t('Vervangen')),
        h('button', { class: 'b', type: 'button', onclick: () => { if (Backup.merge(r.data)) { state.restore = null; toast('Samengevoegd ✓'); state.view = 'list'; render(); } } }, t('Samenvoegen')),
        h('button', { class: 'b sub', type: 'button', onclick: () => { state.restore = null; render(); } }, t('Annuleren')))];
  }

  /* ------------------------------------------------------------------ */
  /* Hoofdweergave                                                       */
  /* ------------------------------------------------------------------ */
  /* Wisselen van scherm: oude inhoud fade uit, nieuwe fade in (View Transitions, anders CSS) */
  let lastKey = null;
  const screenKey = () => [LANG, state.tab, state.view, state.selectedId, state.filter, state.statusFilter, state.noteFilter, state.folder, state.editStatus, state.ctx && state.ctx.itemId, !!state.restore, document.documentElement.dataset.theme].join('|');
  function transition(fn) {
    if (reducedMotion() || !document.startViewTransition || document.hidden) { fn(); return; }
    try { document.startViewTransition(fn); } catch (e) { fn(); }
  }
  function render() {
    closeItemMenu?.();
    closePop();
    const key = screenKey(); const changed = lastKey !== null && key !== lastKey; lastKey = key;
    if (changed) transition(renderNow); else renderNow();
  }
  function renderNow() {
    const app = document.getElementById('app'); if (!app) return;    /* lintopdracht: geen scherm */
    const scrollEl = app.querySelector('.scroll'); const scrollTop = scrollEl ? scrollEl.scrollTop : 0;
    app.innerHTML = '';
    let nav, body;
    if (MODE === 'compose') {
      nav = h('div', { class: 'topnav' }, h('span', { class: 'title' }, t('Opvolgen')));
      body = state.view === 'settings' ? settingsView() : composeView();
    } else if (MODE === 'dialog') {
      nav = h('div', { class: 'topnav dlgnav' }, h('span', { class: 'title' }, t('Mijn opvolging')),
        state.view === 'list' || state.view === 'detail' ? [kpiBar(true), h('span', { style: 'flex:1' }), searchBox(true)] : null);
      body = overviewView();
    } else {
      const tab = (k, l) => h('button', { class: 'tab' + (state.tab === k ? ' on' : ''), type: 'button', role: 'tab', onclick: () => {
        if (k === 'overzicht' && state.tab !== 'overzicht') state.folder = folderOfCtx(state.ctx);
        state.tab = k; state.editingNote = null; if (k === 'overzicht' || state.view === 'settings') state.view = 'list';
        try { localStorage.setItem(TAB_KEY, k); } catch (e) { /* */ } render(); } }, l);
      const late = Store.items().filter(i => bucket(i) === 'telaat').length;
      nav = h('div', { class: 'topnav', role: 'tablist' }, tab('mail', t('Deze mail')),
        tab('overzicht', [t('Overzicht'), late ? h('span', { class: 'latecnt', title: tn(late, '{n} mail over de deadline', '{n} mails over de deadline') }, ' · ' + t('{n} te laat', { n: late })) : null]));
      body = state.view === 'settings' ? settingsView() : state.tab === 'mail' ? mailView() : overviewView();
    }
    const pref = lsGet(THEME_KEY, 'auto');
    void pref;
    nav.append(...[MODE !== 'dialog' ? h('span', { style: 'flex:1' }) : null,
      MODE === 'read' && state.view !== 'settings' ? h('button', { class: 'iconbtn', title: t('Groot venster'), 'aria-label': t('Open in groot venster'), type: 'button', onclick: () => openDialog() }, icon('expand')) : null,
      MODE !== 'dialog' ? h('button', { class: 'iconbtn' + (state.view === 'settings' ? ' on' : ''), type: 'button', title: t('Instellingen'), 'aria-label': t('Instellingen'),
        onclick: () => { if (state.view === 'settings') { state.view = state.prevView || 'list'; } else { state.prevView = state.view; state.view = 'settings'; } render(); } }, icon('gear')) : null].filter(Boolean));
    const ub = updBanner();
    app.append(...[nav, ub, body].filter(Boolean));
    const ns = app.querySelector('.scroll'); if (ns && scrollTop) ns.scrollTop = scrollTop;
  }

  async function refreshContext(ev) {
    if (ev && MODE === 'read' && state.tab !== 'mail') { state.tab = 'mail'; state.view = 'list'; }
    try { state.ctx = await readContext(); } catch (e) { console.error(e); state.ctx = null; }
    state.compose = null; state.form = null; state.editingNote = null;
    try { await processMail(); } catch (e) { console.error(e); }
    render();
  }

  /* Lintknop "Groot overzicht": opent het grote venster zonder het zijpaneel */
  function startCommand() {
    const run = async event => {
      let finished = false; const done = () => { if (finished) return; finished = true; try { event.completed(); } catch (e) { /* */ } };
      try {
        Store.load(); rebuildStatus(); applyTheme();
        try { const m = mb(); if (m && Office.EventType.OfficeThemeChanged) m.addHandlerAsync(Office.EventType.OfficeThemeChanged, e => applyTheme(e && e.officeTheme)); } catch (e) { /* */ }
        if (Sync.enabled()) { try { await Sync.pull(); } catch (e) { console.warn(e); } }
        try { state.ctx = await readContext(); } catch (e) { state.ctx = null; }
        await loadCategoryColors().catch(() => null);
        openDialog(async () => { try { await Sync.push(); } catch (e) { /* */ } done(); });
      } catch (e) { console.warn('groot overzicht', e); done(); }
    };
    try { Office.actions.associate('openOverview', run); } catch (e) { console.warn(e); }
    window.openOverview = run;      /* oudere manier van koppelen */
  }
  /* ------------------------------------------------------------------ */
  /* Nieuwe versie: version.json van dezelfde site (geen mailgegevens)    */
  /* ------------------------------------------------------------------ */
  const UPD_LATEST = 'mijnOpvolging.updLatest', UPD_DISMISS = 'mijnOpvolging.updDismiss', UPD_TIME = 'mijnOpvolging.updTime';
  const verParts = v => String(v || '').split('.').map(n => parseInt(n, 10) || 0);
  const isNewer = (a, b) => { const x = verParts(a), y = verParts(b); for (let i = 0; i < 3; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0); return false; };
  const Upd = {
    latest() { const v = lsGet(UPD_LATEST, null); return typeof v === 'string' && /^\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(v) ? v : null; },
    available() { const v = this.latest(); return !!v && isNewer(v, VERSION) && lsGet(UPD_DISMISS, '') !== v; },
    text() { return t('Nieuwe versie {v} beschikbaar (jij hebt {c}). Sluit Outlook helemaal af en open het opnieuw om te updaten.', { v: this.latest(), c: VERSION }); },
    async check(force) {
      if (MODE !== 'read' || typeof fetch !== 'function') return;
      if (!force && Date.now() - lsGet(UPD_TIME, 0) < 3600000) { this.notify(); return; }
      try {
        const r = await fetch('version.json?_=' + Date.now(), { cache: 'no-store', credentials: 'omit' });
        if (!r.ok) return;
        const j = await r.json();
        if (j && typeof j.version === 'string' && /^\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(j.version)) { lsSet(UPD_LATEST, j.version); lsSet(UPD_TIME, Date.now()); }
      } catch (e) { return; }
      if (this.available()) { this.notify(); render(); }
    },
    notify() {
      const m = mb(); const item = m && m.item;
      if (!this.available() || !item || !item.notificationMessages || !(Office.MailboxEnums && Office.MailboxEnums.ItemNotificationMessageType)) return;
      try {
        item.notificationMessages.replaceAsync('mijnOpvolgingUpdate', { type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
          message: this.text().slice(0, 150), icon: 'Icon.16', persistent: false }, () => {});
      } catch (e) { /* niet ondersteund */ }
    },
    dismiss() {
      lsSet(UPD_DISMISS, this.latest());
      const m = mb(); const item = m && m.item;
      try { if (item && item.notificationMessages) item.notificationMessages.removeAsync('mijnOpvolgingUpdate', () => {}); } catch (e) { /* */ }
      render();
    }
  };
  const updBanner = () => MODE === 'read' && Upd.available()
    ? h('div', { class: 'updbar', role: 'status' }, h('span', null, Upd.text()),
        h('button', { class: 'iconbtn', type: 'button', title: t('Sluiten'), 'aria-label': t('Sluiten'), onclick: () => Upd.dismiss() }, '✕')) : null;

  function start() {
    if (MODE === 'command') { detectLang(); startCommand(); return; }
    detectLang(); document.documentElement.lang = LANG; document.documentElement.setAttribute('data-ui', MODE);
    applyTheme();
    Store.load(); Store.dailySnapshot();
    window.addEventListener('storage', e => { if (e.key === STORE_KEY) { Store.load(); render(); } });
    if (window.matchMedia) { const mq = window.matchMedia('(prefers-color-scheme: dark)'); if (mq.addEventListener) mq.addEventListener('change', () => applyTheme()); }
    const m = mb();
    if (MODE !== 'dialog' && Sync.enabled()) {
      Sync.pull().then(n => { if (n) { render(); } }).catch(e => console.warn(e));
    }
    if (MODE !== 'dialog' && m) {
      try { if (Office.EventType.OfficeThemeChanged) m.addHandlerAsync(Office.EventType.OfficeThemeChanged, e => applyTheme(e && e.officeTheme)); } catch (e) { /* niet ondersteund */ }
      const canMulti = () => MODE === 'read' && typeof m.getSelectedItemsAsync === 'function';
      if (m.addHandlerAsync && Office.EventType.ItemChanged && MODE === 'read') m.addHandlerAsync(Office.EventType.ItemChanged, async ev => {
        if (canMulti()) { await onSelection(); if (state.multi) return; }
        refreshContext(ev); Upd.notify();
      });
      if (!canMulti()) MULTI.state = 'geen';
      else if (!m.addHandlerAsync || !Office.EventType.SelectedItemsChanged) MULTI.state = 'geen-event';
      else {
        try { m.addHandlerAsync(Office.EventType.SelectedItemsChanged, () => onSelection(), r => { MULTI.state = r && r.status === Office.AsyncResultStatus.Failed ? 'event-geweigerd: ' + ((r.error && r.error.message) || '') : 'ok'; }); }
        catch (e) { MULTI.state = 'event-fout: ' + e.message; }
        onSelection();
      }
      loadCategoryColors().then(() => render()).catch(() => {});
      if (MODE === 'read') setInterval(async () => {
        if (!document.hidden && !state.busy && (!state.ctx || state.multi) && canMulti()) { await onSelection(); return; }   /* reservecontrole als Outlook geen seintje geeft */
        if (document.hidden || !state.ctx || state.ctx.compose || POP || document.querySelector('.overlay')) return;
        const cats = await currentCats();
        if (cats.join('|') === (state.ctxCats || []).join('|')) return;
        const a = document.activeElement; if (a && (a.tagName === 'TEXTAREA' || a.tagName === 'INPUT') && a.value) return;
        try { await processMail(); } catch (e) { console.warn(e); } render();
      }, 3000);
      if (MODE === 'read') { schedulePurge(5000); setTimeout(() => Upd.check(), 3000); setInterval(() => Upd.check(), 4 * 3600000); }
      if (MODE === 'read') setTimeout(() => repairItems().catch(e => console.warn('herstel', e)), 2500);
      if (MODE === 'compose') {
        /* onderwerp/ontvangers kunnen na het eerste opslaan nog ingevuld worden: dan opnieuw opslaan */
        const sig = x => x ? (x.subject || '') + '|' + (x.to || []).map(c => c.emailAddress || c.displayName).join(',') : '';
        setInterval(async () => {
          const c = state.compose; if (!c || !c.savedAt || document.hidden) return;
          let x; try { x = await readContext(); } catch (e) { return; }
          if (c.sig == null) c.sig = sig(state.ctx);
          if (sig(x) !== c.sig) { c.sig = sig(x); scheduleCompose(0); }
        }, 2000);
        try { if (m.item && Office.EventType.RecipientsChanged) m.item.addHandlerAsync(Office.EventType.RecipientsChanged, () => { if (state.compose && state.compose.savedAt) scheduleCompose(300); }); } catch (e) { /* niet ondersteund */ }
      }
      refreshContext().then(() => {
        if (state.tab === 'overzicht') { state.folder = folderOfCtx(state.ctx); render(); }
        if (MODE === 'read' && params.get('open') === 'dialog') setTimeout(() => { try { openDialog(); } catch (e) { console.warn(e); } }, 200);
      });
    } else if (MODE === 'dialog') startDialog();
    else render();
  }
  /* Groot venster: vraag de gegevens op bij het paneel. */
  function startDialog() {
    let got = false;
    Store.data = Store.empty();
    const app = document.getElementById('app');
    app.innerHTML = ''; app.append(h('div', { class: 'empty' }, t('Gegevens ophalen uit het paneel…')));
    const onMsg = msg => {
      if ((msg.type === 'data' || msg.type === 'colors') && msg.colors && typeof msg.colors === 'object') lsSet(COLOR_KEY, msg.colors);
      if (msg.type === 'colors') render();
      if (msg.type === 'data' && msg.data) { got = true; Store.data = migrate(msg.data); rebuildStatus(); render(); }
      if (msg.type === 'body' && msg.itemId) { BODIES[msg.itemId] = msg.body || { error: 'leeg' }; render(); }
      if (msg.type === 'theme' && (msg.theme === 'dark' || msg.theme === 'light')) { document.documentElement.dataset.theme = msg.theme; render(); }
    };
    try {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, a => ownOrigin(a) && receiveChunked(a.message, onMsg), () => {
        Office.context.ui.messageParent(JSON.stringify({ type: 'hello' }));
      });
    } catch (e) { console.warn(e); }
    setTimeout(() => {
      if (got) return;
      app.innerHTML = '';
      app.append(h('div', { class: 'empty' }, h('div', { class: 'big' }, '⚠️'), t('Het grote venster kon je gegevens niet ophalen.'), h('br'), t('Sluit dit venster en gebruik het overzicht in het paneel.')));
    }, 5000);
  }

  window.MijnOpvolging = { Store, Backup, state, render, _test: { Sync, bulkMark, isoWeek, normSubj, addWorkdays, deadlineInfo, bucket, migrate, statusFromCats } };

  if (window.Office && Office.onReady) Office.onReady(start);
  else document.addEventListener('DOMContentLoaded', start);
})();
