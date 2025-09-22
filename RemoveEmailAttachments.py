import sys
import os
from datetime import datetime, timedelta
import time
import json
from inspect import getsourcefile
from pathlib import Path
import platform
import imaplib
import re
from typing import List
import imap_tools
import email
from email import policy
from email import message_from_bytes, utils 
from email.utils import parsedate_to_datetime, getaddresses, formataddr
from email.header import decode_header
from email.parser import BytesParser
from email.message import EmailMessage, Message
import html as _html
import mimetypes

from dataclasses import dataclass

@dataclass
class SimpleAttachment:
	def __init__(self, filename: str, payload: bytes, size: int):
		self.filename = filename
		self.payload = payload
		self.size = size

@dataclass
class SimpleMailMessage:
	uid: str
	subject: str
	date: datetime
	from_: str
	to: str
	text: str
	attachments: list[SimpleAttachment]
	size_rfc822: int  # zodat je je logregel kunt behouden
	raw_bytes: bytes


def _inline_placeholder(match, inline_map):
	"""Genereer een HTML-placeholder voor een inline attachment."""
	tag = match.group(0)
	cid_match = re.search(r'cid:([^"\']+)', tag, re.IGNORECASE)
	cid = cid_match.group(1) if cid_match else None
	safe_name = inline_map.get(cid, f"inline-{cid or 'unknown'}")
	return (
		"<div style='border:1px solid #aaa; background:#ffffe0; "
		"padding:4px; margin:4px 0; font-size:smaller; font-family:Arial,sans-serif;'>"
		f"Inline attachment stripped → saved as {safe_name}"
		"</div>"
	)


def _inline_placeholder_text(match, inline_map):
	"""Genereer een plain-text placeholder voor een inline attachment."""
	cid = match.group(1)
	safe_name = inline_map.get(cid, f"inline-{cid or 'unknown'}")
	return f"[Inline attachment stripped → saved as {safe_name}]"


def decode_mime_header(header_value):
	"""Decodes MIME-coded headers like =?UTF-8?...?="""
	decoded_parts = decode_header(header_value)
	return ''.join([
		part.decode(encoding or 'utf-8') if isinstance(part, bytes) else part
		for part, encoding in decoded_parts
	])


def to_mailmessage(uid: str, msg: Message, raw_bytes: bytes, flags: List[str] = None, logger=None) -> SimpleMailMessage:
	subject = msg.get("Subject", "") or ""
	date = parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
	from_ = msg.get("From", "") or ""

	# 'To' as list of recipients
	to_list: List[str] = []
	for hdr in msg.get_all("To", []):
		for name, addr in getaddresses([hdr]):
			to_list.append(formataddr((name, addr)) if addr else name)

	text = ""
	attachments: List[SimpleAttachment] = []
	size_rfc822 = len(raw_bytes) if raw_bytes else 0

	# 1) Normale attachments en plain text verzamelen
	if msg.is_multipart():
		for part in msg.walk():
			cdisp = str(part.get_content_disposition() or "")
			ctype = part.get_content_type()
			fname = part.get_filename()

			# Brede detectie: ook inline-afbeeldingen en parts met filename meenemen
			# Gmail markeert deze als bijlage (\HasAttachment) maar gebruikt inline disposition.
			is_attachment_like = (
				fname                                  # elke part met bestandsnaam
				or cdisp in ("attachment", "inline")   # expliciete bijlage of inline
				or ctype.startswith("image/")          # images zonder filename/disposition
			)

			if is_attachment_like:
				data = part.get_payload(decode=True) or b""
				filename = fname or f"inline-{ctype.split('/')[-1]}"
				attachments.append(SimpleAttachment(
					filename=filename,
					payload=data,
					size=len(data),
				))
				if logger:
					logger.debug(f"UID {uid}: Attachment-achtig part -> {filename} ({ctype})")

			elif ctype == "text/plain" and not cdisp:
				# Plain text zonder disposition → toevoegen aan tekst
				try:
					text += part.get_content()
				except Exception:
					text += (part.get_payload(decode=True) or b"").decode(errors="replace")
	else:
		# Niet-multipart: alleen tekst
		if msg.get_content_type() == "text/plain":
			try:
				text = msg.get_content()
			except Exception:
				text = (msg.get_payload(decode=True) or b"").decode(errors="replace")

	# 2) Fallback: Outlook/Exchange header X-MS-Has-Attach
	if not attachments and msg.get('X-MS-Has-Attach', '').lower() == 'yes':
		mime = msg.get_content_type() or "application/octet-stream"
		filename = None

		if msg.is_multipart():
			for part in msg.walk():
				ctype = part.get_content_type()
				cdisp = part.get_content_disposition()
				fname = part.get_filename()
				if fname:
					filename, mime = fname, ctype
					break
				elif ctype == "application/ms-tnef":
					filename, mime = "winmail.dat", ctype
					break
				elif ctype.startswith("image/") or ctype in ("application/pdf", "message/rfc822"):
					mime = ctype
					break

		if not filename:
			if mime == "application/ms-tnef":
				filename = "winmail.dat"
			else:
				ext = mimetypes.guess_extension(mime) or ".bin"
				filename = f"Outlook-embedded{ext}"

		attachments.append(SimpleAttachment(filename=filename, payload=b"", size=0))
		if logger:
			logger.debug(
				f"UID {uid}: Fallback -> X-MS-Has-Attach aanwezig, virtuele attachment: {filename} ({mime})"
			)

	# 3) Fallback: Gmail IMAP flag \HasAttachment
	if not attachments and flags and '\\HasAttachment' in flags:
		mime = msg.get_content_type() or "application/octet-stream"
		ext = mimetypes.guess_extension(mime) or ".bin"
		filename = f"Gmail-embedded{ext}"

		attachments.append(SimpleAttachment(filename=filename, payload=b"", size=0))
		if logger:
			logger.debug(
				f"UID {uid}: Fallback -> Gmail flag \\HasAttachment aanwezig, virtuele attachment: {filename} ({mime})"
			)

	return SimpleMailMessage(
		uid=uid,
		subject=subject,
		date=date,
		from_=from_,
		to=to_list,
		text=text,
		attachments=attachments,
		size_rfc822=size_rfc822,
		raw_bytes=raw_bytes,
	)


def get_thread_id(uid, imap_conn):
	"""Geef de X-GM-THRID terug van een bericht met een gegeven UID (str)."""
	if not isinstance(uid, str):
		uid = str(uid)

	try:
		typ, data = imap_conn.uid('fetch', uid, '(X-GM-THRID UID)')
	except Exception as ex:
		logger.exception(f'UID FETCH for thread id failed for UID {uid}: {ex}')
		return None

	if typ != 'OK' or not data:
		logger.warning(f'Could not fetch thread id for UID {uid}: typ={typ}, data={data!r}')
		return None

	# data kan bestaan uit bytes of tuples; beide varianten afvangen.
	for item in data:
		text = None
		if isinstance(item, (bytes, bytearray)):
			# vb: b'628 (X-GM-THRID 1714512621908301111 UID 628)'
			text = item.decode('utf-8', 'ignore')
		elif isinstance(item, tuple):
			# Bij tuple: het eerste element bevat doorgaans de fetch-regel
			# Combineer eventuele byte-onderdelen defensief.
			try:
				parts = []
				for el in item:
					if isinstance(el, (bytes, bytearray)):
						parts.append(el)
				if parts:
					text = b' '.join(parts).decode('utf-8', 'ignore')
			except Exception:
				text = None

		if not text:
			continue

		m = re.search(r'X-GM-THRID\s+(\d+)', text)
		if m:
			return m.group(1)

	logger.debug(f'No X-GM-THRID found in fetch response for UID {uid}: {data!r}')
	return None


def get_messages_by_thread_id(thread_id, imap_conn):
	try:
		typ, data = imap_conn.uid('search', None, f'X-GM-THRID {thread_id}')
	except Exception as ex:
		logger.exception(f'UID SEARCH failed for thread {thread_id}: {ex}')
		return []

	if typ != 'OK' or not data or not data[0]:
		logger.debug(f'No messages found for thread {thread_id}. typ={typ}, data={data!r}')
		return []

	try:
		uid_list = data[0].decode().split()
	except Exception:
		uid_list = []
		if isinstance(data[0], (bytes, bytearray)):
			uid_list = [u.decode() for u in data[0].split()]

	messages = []
	for u in uid_list:
		try:
			typ, msg_data = imap_conn.uid('fetch', u, '(RFC822)')
		except Exception as ex:
			logger.warning(f'Fetch failed for UID {u}: {ex}')
			continue

		if typ != 'OK' or not msg_data:
			continue

		raw_bytes = None
		first = msg_data[0]

		# msg_data[0] kan een tuple of bytes zijn
		if isinstance(first, tuple) and len(first) > 1 and isinstance(first[1], (bytes, bytearray)):
			raw_bytes = first[1]
		elif isinstance(first, (bytes, bytearray)):
			raw_bytes = first

		if not raw_bytes:
			logger.debug(f'No RFC822 bytes found for UID {u}, msg_data={msg_data!r}')
			continue

		try:
			# Heel belangrijk: parse raw_bytes naar een email.message.Message object
			msg = message_from_bytes(raw_bytes)   # nu echt een email.message.Message
			messages.append((u, msg, raw_bytes))
		except Exception as ex:
			logger.warning(f'Error parsing RFC822 for UID {u}: {ex}')

	return messages


def SaveAttachment(pFilePath, pAtt, pDate, pNotify):

	Success = False
	try:
		with open(pFilePath, 'wb') as f:
			f.write(pAtt.payload)
		os.utime(pFilePath, (datetime.timestamp(pDate), datetime.timestamp(pDate)))
	
	except Exception as Ex:
			logger.exception ('Exception during saving attachment ' + pFilePath + ', exception: {}'.format(Ex))

	else:
		Success = True
		if pNotify:
			logger.info('SaveAttachment: %s written to %s' % (pAtt.filename, pFilePath))
		else:
			logger.debug('SaveAttachment: %s written to %s' % (pAtt.filename, pFilePath))
		
	return Success


def Check(pFile, pTempFile, pMsg, pMailbox, pAtt, pStr, pFoldername, pRemoveLog, pIteratie = 0, pSuccess = True):

	try:
		raw_sender_name, sender_email = email.utils.parseaddr(pMsg.from_)
		sender_name = decode_mime_header(raw_sender_name)

		logger.debug('Check : Iteratie %d' % pIteratie)

		# Fallback voor lege bestandsnaam (voorkomt <<>> in de melding)
		att_name = pAtt.filename or "<unnamed attachment>"

		if not os.path.isfile(pFile):
			# file bestaat nog niet → direct opslaan
			logger.debug('Saving file %s' % pFile)
			if SaveAttachment(pFile, pAtt, pMsg.date, True):
				pStr += f'Attachment {att_name} is saved as {pFile}\n'
				_log_saved_file(pMsg, sender_name, sender_email, pFoldername, att_name, pFile, pAtt.size, pRemoveLog)
			else:
				pSuccess = False

		else:
			# file bestaat al → gebruik temp-bestand voor vergelijking
			if not SaveAttachment(pTempFile, pAtt, pMsg.date, False):
				pSuccess = False
			else:
				try:
					if filecmp.cmp(pFile, pTempFile, shallow=False):
						# bestanden zijn identiek
						os.remove(pTempFile)
						logger.info(f"Check: {att_name} already exists and is identical ({pFile})")
						pStr += f"Attachment {att_name} already existed at {pFile}, identical not overwritten\n"
					else:
						# bestanden verschillen → zoek nieuwe naam
						base, ext = os.path.splitext(pFile)
						counter = 1
						newFile = f"{base}_{counter}{ext}"
						while os.path.isfile(newFile):
							counter += 1
							newFile = f"{base}_{counter}{ext}"

						os.rename(pTempFile, newFile)
						logger.info(f"Check: {att_name} already existed, different content saved as {newFile}")
						pStr += f"Attachment {att_name} was different, saved as {newFile}\n"
						_log_saved_file(pMsg, sender_name, sender_email, pFoldername, att_name, newFile, pAtt.size, pRemoveLog)
				except Exception as ex:
					logger.exception(f'Comparison failed for {pFile} vs {pTempFile}: {ex}')
					pSuccess = False

	except FileNotFoundError:
		logger.exception(f'Attachment file not found during Check(): {pTempFile}')
	except Exception as ex:
		logger.exception(f'Unhandled exception in Check(): {ex}')
	finally:
		return pStr, pSuccess


def _log_saved_file(pMsg, sender_name, sender_email, pFoldername, att_name, pFile, size, pRemoveLog):

	"""Hulpje: schrijft de logregel(s) voor opgeslagen bijlage"""
	try:
		with open(pRemoveLog, 'a') as f:
			FirstLine = True
			for recipient in pMsg.to:
				raw_recipient_name, recipient_email = email.utils.parseaddr(recipient)
				recipient_name = decode_mime_header(raw_recipient_name)

				if FirstLine:
					f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % (
						pMsg.uid,
						sender_name,
						sender_email,
						recipient_name,
						recipient_email,
						pMsg.subject.replace('\r\n',''),
						pMsg.date.strftime("%d-%m-%Y %H:%M:%S"),
						pFoldername,
						att_name.replace('\r\n',''),
						pFile.replace('\r\n',''),
						str(size / 1e3),
						''
					))		
					FirstLine = False
				else:
					f.write('%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;%s;kB;%s\r' % (
						'', '', '', recipient_name, recipient_email, '', '', '', '', '', '', ''
					))
	except Exception as ex:
		logger.exception(f'Exception during logging the saved file, exception: {ex}')


def StripMessage(pMsg: SimpleMailMessage, pMailbox, pFolder: str, pString: str) -> None:
	"""
	Verplaatst het originele bericht naar 'Save' en zet in dezelfde map een nieuw bericht zonder bijlagen terug.
	- Subject blijft identiek (thread consistent).
	- Behoudt Message-ID, In-Reply-To, References, Date, Reply-To, From/To/Cc/Bcc.
	- Verwijdert alle attachments, incl. inline images/parts.
	- Zet een melding bovenaan (lichtgele box in HTML, platte tekst in fallback).
	- Verwijdert X-MS-Has-Attach header en Gmail-flag \HasAttachment uit de nieuwe mail.
	- Plaatst op de plaats van inline attachments een placeholder met de bestandsnaam waaronder deze is opgeslagen.
	"""
	try:
		# 1) Origineel ophalen/parsen
		it = pMailbox.fetch(criteria=f'UID {pMsg.uid}', mark_seen=False, bulk=True)
		try:
			msg = next(it)
		except StopIteration:
			raise RuntimeError(f"StripMessage: geen bericht gevonden voor UID {pMsg.uid}")

		raw_bytes = getattr(msg, 'raw_email', None) or msg.obj.as_bytes()
		parsed = BytesParser(policy=policy.default).parsebytes(raw_bytes)

		# 2) Tekst/HTML verzamelen, attachments strippen
		attachment_removed = False
		text_parts, html_parts = [], []

		# We verzamelen attachment-like parts in een lijst (met content-id + orig filename)
		attachments_info = []

		if parsed.is_multipart():
			logger.debug('Message is multi-part')
			for part in parsed.walk():
				logger.debug(
					f"MIME part: type={part.get_content_type()}, "
					f"disp={part.get_content_disposition()}, "
					f"filename={part.get_filename()}"
				)

				ctype = part.get_content_type()
				cdisp = part.get_content_disposition()
				raw_cdisp = part.get('Content-Disposition')
				filename = part.get_filename()

				# Sommige clients zetten de naam in Content-Type als 'name=' parameter
				if not filename:
					try:
						fn = part.get_param('name')
						if fn:
							filename = fn
					except Exception:
						pass

				logger.debug(
					f"Type = {ctype}, content_disposition = {cdisp}, raw_disp={raw_cdisp}, filename = {filename}"
				)

				# Uitgebreide check: filename, disposition, images, ingesloten berichten,
				# raw header met filename, ingesloten berichten of winmail.dat
				is_attachment_like = False
				if filename \
				   or (cdisp in ('attachment', 'inline')) \
				   or ctype.startswith('image/') \
				   or ctype == 'message/rfc822' \
				   or (raw_cdisp and 'filename=' in raw_cdisp.lower()) \
				   or ctype == 'application/ms-tnef':
					is_attachment_like = True

				if is_attachment_like:
					attachment_removed = True

					# Sla info op (we bouwen de mapping pas later, nadat we pString hebben geparsed)
					content_id = part.get('Content-ID')
					cid_clean = None
					if content_id:
						cid_clean = content_id.strip('<>')
					attachments_info.append({
						'cid': cid_clean,
						'orig_filename': filename or f"inline-{ctype.split('/')[-1]}",
						'ctype': ctype,
					})

					# part wordt niet toegevoegd aan body (we strippen 'm)
					continue

				if ctype == "text/plain" and cdisp is None:
					text_parts.append(part.get_content())
				elif ctype == "text/html" and cdisp is None:
					html_parts.append(part.get_content())

			# 2b) Fallback: Outlook/Gmail header
			if not attachment_removed and parsed.get('X-MS-Has-Attach', '').lower() == 'yes':
				logger.debug("Fallback: X-MS-Has-Attach header aanwezig, markeer als attachment_removed")
				attachment_removed = True
		else:
			logger.debug('Message is geen multi-part')
			if parsed.get_content_type().startswith("text/"):
				if parsed.get_content_type() == "text/plain":
					text_parts.append(parsed.get_content())
				elif parsed.get_content_type() == "text/html":
					html_parts.append(parsed.get_content())
			else:
				attachment_removed = True

		# 3) Meldingskop voorbereiden
		header_text = (pString or "").strip()
		add_notice = bool(attachment_removed and header_text)

		# Voor HTML notice
		html_notice = ""
		if add_notice:
			lines = header_text.splitlines()
			html_list = "".join(f"<li>{_html.escape(line)}</li>" for line in lines if line.strip())
			html_notice = (
				"<div style='border:1px solid #aaa; background:#ffffe0; "
				"padding:8px; margin-bottom:10px; font-family:Arial,sans-serif;'>"
				"<strong>This message contained the following attachments that have been stripped out:</strong><ul>"
				f"{html_list}</ul></div>"
			)

		# Voor plain notice (fallback only)
		plain_notice = ""
		if add_notice:
			plain_notice = (
				"\n*** This message contained the following attachments that have been stripped out: ***\n"
				f"{header_text}\n"
				+ "=" * 60 + "\n\n"
			)

		# Parse pString (header_text) om per attachment de 'final saved name' te extraheren
		# (regels van Check(): "is saved as", "already existed at", "was different, saved as", ...)
		attachment_entries = []  # list van dicts: {'orig': ..., 'final': ...}
		for line in header_text.splitlines():
			line = line.strip()
			if not line:
				continue

			# indexregel: "Attachment N; Filename <name>; Size: ..."
			m_idx = re.match(r'^Attachment\s+\d+;\s*Filename\s+(.+?);\s*Size:', line)
			if m_idx:
				attachment_entries.append({'orig': m_idx.group(1).strip(), 'final': None})
				continue

			# "Attachment <name> is saved as <path>"
			m_saved = re.search(r'is saved as\s+(.+)$', line)
			if m_saved and attachment_entries:
				path = m_saved.group(1).strip().rstrip('.,')
				attachment_entries[-1]['final'] = os.path.basename(path)
				continue

			# "Attachment <name> already existed at <path>, identical not overwritten"
			m_exist = re.search(r'already existed at\s+(.+?)(,|$)', line)
			if m_exist and attachment_entries:
				path = m_exist.group(1).strip().rstrip('.,')
				attachment_entries[-1]['final'] = os.path.basename(path)
				continue

			# "Attachment <name> was different, saved as <path>"
			m_diff = re.search(r'was different, saved as\s+(.+)$', line)
			if m_diff and attachment_entries:
				path = m_diff.group(1).strip().rstrip('.,')
				attachment_entries[-1]['final'] = os.path.basename(path)
				continue

		# Als sommige entries geen 'final' bevatten: gebruik orig als fallback
		for e in attachment_entries:
			if not e.get('final'):
				e['final'] = e['orig']

		# Bouw nu inline_map op basis van volgorde: attachments_info (MIME-orde) ↔ attachment_entries (opsla-volgorde)
		inline_map = {}
		for idx, info in enumerate(attachments_info):
			cid = info.get('cid')
			orig = info.get('orig_filename')
			final_name = None
			if idx < len(attachment_entries):
				final_name = attachment_entries[idx].get('final') or attachment_entries[idx].get('orig') or orig
			else:
				final_name = orig
			if cid:
				inline_map[cid] = final_name

		# 4) Nieuw bericht opbouwen met headers
		logger.debug(f"html_parts collected: {html_parts}")
		logger.debug(f"text_parts collected: {text_parts}")

		new_msg = EmailMessage()
		for h in ("Subject", "From", "To", "Cc", "Bcc", "Reply-To",
				  "Message-ID", "In-Reply-To", "References"):
			if h in parsed:
				new_msg[h] = parsed[h]

		# Date
		append_date = None
		if "Date" in parsed:
			try:
				from email.utils import parsedate_to_datetime
				append_date = parsedate_to_datetime(parsed["Date"])
				new_msg["Date"] = parsed["Date"]
			except Exception:
				pass
		if append_date is None:
			from datetime import datetime, timezone
			append_date = datetime.now(timezone.utc)

		# 5) Body plaatsen: HTML heeft voorrang
		html_body = "\n".join(html_parts).strip()
		plain_body = "\n".join(text_parts).strip()

		# Vervang <img src="cid:..."> door placeholder (gebruik inline_map met final naam)
		html_body = re.sub(
			r'<img\b[^>]*src=["\']cid:[^"\']*["\'][^>]*>',
			lambda m: _inline_placeholder(m, inline_map),
			html_body,
			flags=re.IGNORECASE
		)

		# Plain text: cid verwijzingen vervangen door tekstmelding
		if plain_body:
			plain_body = re.sub(
				r'cid:([\w.@-]+)',
				lambda m: _inline_placeholder_text(m, inline_map),
				plain_body
			)

		if html_body:
			# HTML aanwezig → melding + originele HTML
			new_msg.set_content((html_notice + html_body) if add_notice else html_body, subtype="html")
			logger.debug('Writing html content to new message (HTML priority)')
		elif plain_body:
			# Geen HTML → plain fallback
			new_msg.set_content((plain_notice + plain_body) if add_notice else plain_body)
			logger.debug('Writing plain content to new message (fallback)')
		else:
			# Helemaal geen body → alleen melding opnemen
			if add_notice:
				new_msg.set_content(plain_notice)
			else:
				new_msg.set_content("")

		# 6) Cleanup headers: X-MS-Has-Attach verwijderen
		if 'X-MS-Has-Attach' in new_msg:
			del new_msg['X-MS-Has-Attach']
			logger.debug(f"UID {pMsg.uid}: Header X-MS-Has-Attach verwijderd uit nieuw bericht")

		# 7) Origineel bericht naar Save verplaatsen
		pMailbox.move(pMsg.uid, "Save")
		logger.debug("Original message moved to Save")

		# 8) Nieuwe mail append’en
		pMailbox.append(
			new_msg.as_bytes(),
			pFolder,
			append_date,
			('\\Seen',)
		)

		# 9) Nieuwe UID achterhalen
		new_uid = None
		try:
			typ, data = pMailbox.client.uid('search', None, 'ALL')
			if typ == 'OK' and data and len(data) > 0:
				all_uids = data[0].split()
				new_uid = all_uids[-1].decode()
				logger.info(f"Stripped message re-appended in folder '{pFolder}' (UID {new_uid}).")
			else:
				logger.info(f"Stripped message re-appended in folder '{pFolder}', UID onbekend.")
		except Exception as ex:
			logger.warning(f"Kon nieuwe UID niet bepalen: {ex}")

		# 10) Klaar
		logger.debug(f"Finished StripMessage for UID {pMsg.uid}")

	except Exception as ex:
		logger.exception(f"Error in StripMessage for UID {pMsg.uid}: {ex}")


# ************ Init program ********************************
# *                                                        *
# * Date: 16-07-2023                                       *
# *                                                        *
# * ConfigFileName is generated (x.py -> xConf.json )      *
# * where x.py = program name                              *
# *                                                        *
# * Disable imports/sections when not used                 *
# *                                                        *
# * 09-01-2024 AvtH: Added import of MyUtils.GetTimeStamp  *
# * 17-01-2024 AvtH: Added start delay and startup mail    *
# * 14-02-2024 AvtH: Added access to sun and moon info     *
# *                  Added exception handling for import   *
# *                  of non standard libraries             *
# *                                                        *
# **********************************************************

def AddPathToSysPath (PathToAdd):

	# Add a path to sys.path, so we can find our own standard modules

	current_path = os.path.abspath(getsourcefile(lambda:0))
	current_dir = os.path.dirname(current_path)
	parent_dir = current_dir[:current_dir.rfind(os.path.sep)]
	parent_dir = parent_dir + PathToAdd
	try:
		sys.path.insert(0, parent_dir)
	except:
		print ('Error adding path to syspath, aborting')
		time.sleep (30) # time to see the message
		sys.exit ('Error adding path to syspath')	
	return parent_dir

FileName = sys.argv[0]
ConfigFileName = Path(FileName).stem + 'Conf.json'

# Getting location of running program
pathname = os.path.dirname(sys.argv[0])
AbsolutePath = os.path.abspath(pathname)
print ('AbsolutePath = ' + AbsolutePath)

# Get the path to the config-file
AbsConfigFile = os.path.join(AbsolutePath, ConfigFileName)

if not os.path.exists(AbsConfigFile):
	raise Exception('Path to config file not found: %s' % AbsConfigFile)
	
# try to open the config-file
try:
	ConfigFile = open(AbsConfigFile,"r")
	conf = json.load(ConfigFile)
	ConfigFile.close()

except Exception as ex:
	print ('\n\nError loading configuration ' + AbsConfigFile + '\nException: \n\n'.format(ex))
	time.sleep(10) # time to see the message
	raise
	
# add the path to MyUtils to sys.path
parent_dir = AddPathToSysPath ('/MyUtils')

# and import MyLog
try:
	import MyLog
except: 
	print ('Error during import of MyLog from %s ' % parent_dir)
	sys.path.pop(0)
	time.sleep(30) # time to see the message
	sys.exit ('Error importing MyLog from %s ' % parent_dir )	

# Define where to store the logfiles
LogFilePath = conf["LogFilePath"]
# print 'LogFilePath uit config = ' + LogFilePath
if LogFilePath[:1] == '.':
	LogFilePath = os.path.join(AbsolutePath,LogFilePath[2:])
	# print '1. LogFilePath = ' + LogFilePath
else:
	if LogFilePath.lower() == 'current':
		LogFilePath = AbsolutePath
	
if not os.path.exists(LogFilePath):
	print ('Path to logfile does not exist: ' + LogFilePath + ' Changing path to ' + AbsolutePath)
	LogFilePath = AbsolutePath
	
LogFile = os.path.join(LogFilePath, conf["LogFileName"])
	
# first initialize logging of upper level before importing modules
# default levels are DEBUG for file and INFO for screen
# default behaviour is Timed Turn around. When TurnAroundInterval = 0, turn around is logfile size based on MaxBytes.
logger, ProgramName, FileDate = MyLog.InitLog(conf["AppName"], LogFile, conf["LogLevelFile"], conf["LogLevelScreen"], conf["TurnAroundInterval"], conf["TurnAroundMagnitude"], conf["BackupCount"], conf["MaxBytes"], conf["Mode"]) 
ConfigInfo = 'using configuration from ' + AbsConfigFile + ', created on ' + MyLog.ModificationDate(AbsConfigFile)
logger.info(ConfigInfo)

LogFileInfo = 'logging to ' + LogFile
logger.info(LogFileInfo)

# ***********************************************
# * comment out the following lines if not used *
# ***********************************************

try:
	from MyUtils import CreatePath
	from MyUtils import GetSysInfo
	from MyUtils import GetTimeStamp
	from MyUtils import ZipLogFiles
	from MyUtils import DeleteFile

except Exception as Ex: 
	logger.exception ('Exception during import of MyUtils from ' + parent_dir + ', exception: {}'.format(Ex))
	MyLog.StopLogging(logger)
	time.sleep(30) # time to see the message
	sys.exit ('Exception importing modules of MyUtils from % s' % parent_dir)

try:
	import MySendmail
	
except Exception as Ex: 
	logger.exception ('Error during import of MySendmail from ' + parent_dir + ', exception: {}'.format(Ex))
	MyLog.StopLogging(logger)
	time.sleep(30) # time to see the message
	sys.exit ('Error importing modules of MySendmail from % s' % parent_dir)

PowerBI_url = conf["PowerBI_url"]

# Parameter to delay the start to prevent all programs will start simultanuous after reboot or after waiting for the next day
StartDelay = conf["StartDelay"]

if not isinstance(StartDelay,int):
	StartDelay = 15
	logger.warning ('Type of StartDelay = ' + str(type(StartDelay)) + ' not int. Setting StartDelay to 15' )

OneShot = False
LoopType = conf["LoopType"]
if not isinstance(LoopType,int):
	logger.warning ('Type of LoopType = ' + str(type(LoopType)) + ' not int. Setting OneShot to False' )
else:
	if LoopType == 1:
		OneShot = True
		logger.debug ('Loop is only run once' )
	else:
		logger.debug ('Loop is run infinitely' )
		
CycleType = conf["CycleType"]
if CycleType != 'Absolute' and CycleType != 'Relative':
	logger.warning('CycleType parameter not correct, setting CycleType to Absolute')
	CycleType = 'Absolute'

logger.debug ('Giving the system %d seconds to start' % StartDelay)
time.sleep(StartDelay)
logger.debug ('And running!')

# getting system info
HostName, MyIPAddress = GetSysInfo()

# Getting timestamp
timestamp = datetime.now()
ts = timestamp.strftime("%d %b %Y %H:%M:%S")

if conf["StartupMail"] == 'True':
	# Creating and sending startup message
	logger.info('Sending startup mail')
	emailSubject = conf["AppName"] + ': [' + ts + '] ' + ProgramName + ' started on ' + HostName
	emailMessage = 'On ' + ts + ' programfile ' + ProgramName + ' with creation date ' + FileDate + ' is started on ' + HostName + ' (IP-addres ' + MyIPAddress + '), running on ' + platform.system() + ', '
	emailMessage = emailMessage + '\n' + ConfigInfo + ',\n' + LogFileInfo 

	MySendmail.SendMail(emailSubject, emailMessage)

LoopInfinitely = True

logger.debug ('End init')
# ************ End Init *********************************	

########################################
# import non standard modules          #
########################################
try:
	logger.debug('Importing non-standard modules')
	import filecmp
	
except: 
	logger.exception ('Error during import of non standard module')

	try:
		# try sending the last logfiles
		print ("Trying to send the logfiles")
		MyLog.StopLogging(logger)
		print ("Logger stopped, zipping logfiles")
		Success, Result, ZipFileName = ZipLogFiles(conf["LogFileName"], LogFilePath)
		print (Result)
		
		if Success == True:
			TSEpoch, TSStr, TSDT, TSUTC = GetTimeStamp()	
			emailSubject = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception'
			emailMessage = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception, sending zipfile ' + ZipFileName 

			try:
				MySendmail.SendMail(emailSubject, emailMessage, ZipFileName)
			except Exception as ex:
				print ('Exception raised while sending the zipfile with logfiles, exception {}'.format(ex))
			else:
				print ('Logfiles successfully sent')
			
			Success, Result = DeleteFile(ZipFileName)
			print (Result)

	except Exception as ex:
		print ('Exception raised while sending zipfile, exception: {}'.format(ex))
		pass
	
	time.sleep(30) # time to see the message
	raise


########################################
# initialize local variables           #
########################################


########################################
# start loop				           #
########################################

try:
	while LoopInfinitely:
		logger.info ('')
		
		# if OneShot, then only run once
		if OneShot == True:
			LoopInfinitely = False
		else:
			logger.info ('****** Start loop **************************************')
			logger.info ('')
		
		# Get start time of this loop
		StartLoopEpoch, StartLoopStr, StartLoopDT, StartLoopUTC = GetTimeStamp()

		# Adjust local variables according to config changes
		# Parameter for the time to wait for the next run
		TimeToWait = conf["WaitingTime"]
		if isinstance(TimeToWait, int):
			logger.debug('Time to wait = %d' % TimeToWait)
		else:
			logger.debug ('Type of TimeToWait = ' + str(type(TimeToWait)) + ' not int. Setting TimeToWait to 600')
			TimeToWait = 600

		#############################################
		# Read other parameters from config-file    #
		#############################################
		
		mailserver   = conf["Mailserver"] 
		user         = conf["E-mailAddress"]
		password     = conf["Password"]
		SaveLocation = conf["SaveLocation"]
		RemoveLog    = conf["RemoveLog"]

		#############################################
		# Do something                              #
		#############################################

		with imap_tools.MailBox(mailserver).login(user, password) as mailbox:
			logger.debug('Getting folderlist')
			folder_list = mailbox.folder.list()

			for f in folder_list:
				foldername = str(f).split('FolderInfo(name=')[1].split(',')[0]
				foldername = foldername.replace("'", "")
				logger.debug('----------- Foldername = %s' % foldername)
				if foldername.find('[Gmail]') == -1 and foldername != 'INBOX':
					mailbox.folder.set(foldername)
					logger.debug ('Fetch messages from folder %s' % foldername)

					# Open raw IMAP-verbinding voor toegang tot X-GM-THRID
					imap_conn = imaplib.IMAP4_SSL(mailserver)
					imap_conn.login(user, password)
					# imap_utf7 = imapclient.imap_utf7.encode(foldername)
					# imap_conn.select(f'"{imap_utf7}"')
					imap_conn.select(f'"{foldername}"')

					TryToFetch = True
					FetchNr = 0

					while TryToFetch:
						TryToFetch = False
						FetchNr += 1
						logger.debug('FetchNr = %d' % FetchNr)

						msgs = mailbox.fetch(imap_tools.A(seen=False), limit=1)
						for msg in msgs:
							TryToFetch = True
							logger.debug(f'Processing message UID {msg.uid} from thread')

							try:
								thread_id = get_thread_id(msg.uid, imap_conn)
							except Exception as ex:
								logger.warning(f'Unable to get thread ID for UID {msg.uid}: {ex}')
								continue

							if not thread_id:
								logger.debug(f'No thread ID found for UID {msg.uid}, processing only this message')
								msgs_to_process = [msg]
							else:
								logger.debug(f'Fetching all messages for thread ID {thread_id}')
								msgs_to_process = []

								if thread_id:
									logger.debug(f'Fetching all messages for thread ID {thread_id}')
									thread_msgs_raw = get_messages_by_thread_id(thread_id, imap_conn)

									for uid_str, raw_msg, raw_bytes in thread_msgs_raw:
										try:
											# Haal flags op
											typ, data = imap_conn.uid('fetch', uid_str, '(FLAGS)')
											flags = []
											if typ == 'OK' and data and len(data) > 0:
												flags_part = data[0].decode()
												start = flags_part.find("(FLAGS") + 6
												end = flags_part.find(")", start)
												flags_str = flags_part[start:end].strip()
												flags = flags_str.split() if flags_str else []

											# msg_obj = MailMessage.from_email_message(raw_msg)
											# msgs_to_process.append(msg_obj)
											msg_obj = to_mailmessage(uid_str, raw_msg, raw_bytes, flags=flags, logger=logger)
											msgs_to_process.append(msg_obj)
										except Exception as ex:
											logger.warning(f'Error converting raw email to MailMessage for UID {uid_str}: {ex}')

									logger.debug(f"Thread {thread_id}: {len(msgs_to_process)} messages to process")
								else:
									# fallback: verwerk alleen de oorspronkelijke mail
									msgs_to_process = [msg]
									logger.debug(f"No thread ID found for UID {msg.uid}, processing only this message")

							for thread_msg in msgs_to_process:
								AttachmentFound = False
								logger.debug('UID = ' + thread_msg.uid + ', Subject = ' + thread_msg.subject + ', Date = ' + str(thread_msg.date) + ', Size =  {:.2f} MB'.format(thread_msg.size_rfc822 / 1e6))

								Str = ""
								AttachmentNr = 0
								for att in thread_msg.attachments:

									AttachmentNr += 1
									if att.filename != '':
										AttachmentFound = True
										Str += "Attachment " + str(AttachmentNr) + "; Filename " + att.filename + "; Size: " + str(att.size / 1e3) + " kB; Date: " + thread_msg.date.strftime("%d-%m-%Y %H:%M:%S") + "\n"
										logger.debug('MessageID %s, AttachmentNr %d, Filename = %s' % (thread_msg.uid, AttachmentNr, att.filename))

										FilePathAttachment = os.path.join(SaveLocation, foldername, att.filename)

										if CreatePath(os.path.join(SaveLocation, foldername)):
											logger.debug('Storing attachments to %s' % FilePathAttachment)
										else: 
											logger.warning('Error creating path to %s, storing attachments to current folder' % FilePathAttachment)
											FilePathAttachment = os.path.join('.', att.filename)

										TempFile = os.path.join('.', 'temp.txt')
										SaveAttachment(TempFile, att, thread_msg.date, False)

										Str, Success = Check(FilePathAttachment, TempFile, thread_msg, mailbox, att, Str, foldername, RemoveLog)

										if os.path.exists(TempFile):
											try: 
												logger.debug(f'Deleting {TempFile}')
												os.remove(TempFile)
											except FileNotFoundError:
												logger.exception (f'Trying to delete {TempFile}, but file was not found')
											except Exception as ex:
												logger.exception(f'Unhandled exception occurred while deleting temporary file {TempFile}, Caught exception {ex}')
											else:
												logger.debug(f'{TempFile} successfully deleted')

								if AttachmentFound or foldername.lower() in ("sent", "[gmail]/sent mail", "verstuurd","[gmail]/verzonden berichten"):
									logger.debug(f"Calling StripMessage for UID {thread_msg.uid} in folder {foldername}")
									StripMessage(thread_msg, mailbox, foldername, Str)
									logger.debug(f"Finished StripMessage for UID {thread_msg.uid}")
								else:
									logger.debug('No attachment found in message with UID %s, or failed to save attachment. Leaving message as it was' % thread_msg.uid)

					imap_conn.logout()


		#############################################
		# Finish loop or program                    #
		#############################################
		
		if LoopInfinitely:

			# Determine how long the loop lasted and how long to wait
			EndLoopEpoch, EndLoopStr, EndLoopDT, EndLoopUTC = GetTimeStamp()
			WaitTime = TimeToWait - (EndLoopEpoch - StartLoopEpoch)

			if TimeToWait == 0:
				logger.debug('Loop lasted %d seconds' % (EndLoopEpoch - StartLoopEpoch))
				logger.debug('Starting again immediately')
			
			else:
				if CycleType == 'Absolute':
					logger.debug('TimeToWait = %d, but compensated for loop time it is %d' % (TimeToWait,WaitTime))
					logger.debug('WaitTime       = %d' % WaitTime)
					
					if WaitTime > 0:
						logger.info ("waiting until " + str(datetime.fromtimestamp(StartLoopEpoch + TimeToWait).strftime('%d-%m-%Y %H:%M:%S')) + '\n')

					else:
						logger.warning ('Loop lasted longer than WaitTime. Wait a second and restart loop')
						emailSubject = conf["AppName"] + ': Loop lasted too long'
						emailMessage = 'Loop lasted longer than or equal to %d seconds. It lasted %d seconds' % (TimeToWait, TimeToWait - WaitTime)
						MySendmail.SendMail(emailSubject, emailMessage)
						WaitTime = 1
				else:
					WaitTime = TimeToWait
					logger.info ("waiting until " + str(datetime.fromtimestamp(EndLoopEpoch + TimeToWait).strftime('%d-%m-%Y %H:%M:%S')) + '\n')
				
				time.sleep(WaitTime)
			
			logger.debug('Start again')

			# Read the configfile again to be able to change parameters (NOT the file-locations!)
			try:
				logger.debug('Read configfile again')
				ConfigFile = open(AbsConfigFile,"r")
				conf = json.load(ConfigFile)
				ConfigFile.close()
				logger.info ('Config file read again')

			except:
				logger.exception ('\n\nError loading configuration %s \n\n\n' % AbsConfigFile )

		else:
			logger.info ('Finished successfully')

# ************ End Program *********************************
			
#############################################
# Handling keyboard interrupt	            #
#############################################

except KeyboardInterrupt:
	logger.info (conf["AppName"] + ' ended manually')
	try:
		sys.exit(130)
	except SystemExit:
		os._exit(130)

#############################################
# Last resort exception handling            #
#############################################

except Exception as ex:		
	try:
		logger.exception("Caught exception {} at outermost level".format(ex))
	except:
		pass

	try:
		print ("trying to send an email")
		emailMessage = "Caught exception {}".format(ex)
		if conf["AutoReboot"]:
			emailSubject = conf["AppName"] + ': Unhandled exception occurred, rebooting in 1 minute'
		else:
			emailSubject = conf["AppName"] + ': Unhandled exception occurred'

		MySendmail.SendMail(emailSubject, emailMessage)

	except Exception as ex:
		# sending an email went wrong. Could be because of conf being unknown
		try:
			print ("Trying to send an email again, without AppName")
			emailSubject = 'Unhandled exception occurred'
			emailMessage = "Caught exception {}".format(ex)
			MySendmail.SendMail(emailSubject, emailMessage)
			
		except:
			# sending message failed. Still try to finish program properly
			pass

	try:
		# try sending the last logfiles
		print ("Trying to send the logfiles")
		MyLog.StopLogging(logger)
		print ("Logger stopped, zipping logfiles")
		Success, Result, ZipFileName = ZipLogFiles(conf["LogFileName"], LogFilePath)
		print (Result)
		
		if Success == True:
			TSEpoch, TSStr, TSDT, TSUTC = GetTimeStamp()	
			emailSubject = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception'
			emailMessage = conf["AppName"] + ': [' + TSStr + '] ' + ProgramName + ' encountered an exception, sending zipfile ' + ZipFileName 

			try:
				MySendmail.SendMail(emailSubject, emailMessage, ZipFileName)
			except Exception as ex:
				print ('Exception raised while sending the zipfile with logfiles, exception {}'.format(ex))
			else:
				print ('Logfiles successfully sent')
			
			Success, Result = DeleteFile(ZipFileName)
			print (Result)

	except Exception as ex:
		print ('Exception raised while sending zipfile, exception: {}'.format(ex))
		pass
		
	time.sleep(30)
	if conf["AutoReboot"]:
		os.system("sudo reboot")
	else:
		raise
