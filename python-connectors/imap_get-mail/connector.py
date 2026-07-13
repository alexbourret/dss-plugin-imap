import email
import email.policy
import imaplib
import shlex

from dataiku.connector import Connector


def _decode_header_value(value):
    if not value:
        return None

    decoded_parts = email.header.decode_header(value)
    rendered_parts = []
    for part, encoding in decoded_parts:
        if isinstance(part, bytes):
            rendered_parts.append(part.decode(encoding or "utf-8", errors="replace"))
        else:
            rendered_parts.append(part)
    return "".join(rendered_parts)


def _extract_body_parts(message):
    text_parts = []
    html_parts = []

    if message.is_multipart():
        for part in message.walk():
            if part.get_content_maintype() == "multipart":
                continue
            if part.get("Content-Disposition", "").lower().startswith("attachment"):
                continue

            payload = part.get_payload(decode=True)
            if payload is None:
                continue

            charset = part.get_content_charset() or "utf-8"
            content = payload.decode(charset, errors="replace")
            content_type = part.get_content_type()
            if content_type == "text/plain":
                text_parts.append(content)
            elif content_type == "text/html":
                html_parts.append(content)
    else:
        payload = message.get_payload(decode=True)
        if payload is not None:
            charset = message.get_content_charset() or "utf-8"
            content = payload.decode(charset, errors="replace")
            if message.get_content_type() == "text/html":
                html_parts.append(content)
            else:
                text_parts.append(content)

    return "\n".join(text_parts) or None, "\n".join(html_parts) or None


def _extract_address_values(message, header_name):
    values = message.get_all(header_name, [])
    if not values:
        return None

    addresses = email.utils.getaddresses(values)
    rendered = []
    for display_name, address in addresses:
        name = _decode_header_value(display_name)
        if name:
            rendered.append("{} <{}>".format(name, address))
        else:
            rendered.append(address)
    return ", ".join(rendered) or None


class IMAPConnectorError(Exception):
    pass


class IMAPMailboxReader(object):
    def __init__(self, config):
        self.config = config
        self.connection = None

        preset = config.get("connection", {}) or {}
        self.host = (preset.get("host") or "").strip()
        self.port = preset.get("port")
        self.username = preset.get("username")
        self.password = preset.get("password")
        self.use_ssl = bool(preset.get("use_ssl", True))

        self.mailbox = (config.get("mailbox") or "INBOX").strip()
        self.search_criterion = (config.get("search_criterion") or "ALL").strip()
        self.fetch_body = bool(config.get("fetch_body", True))

        self._validate()

    def _validate(self):
        if not self.host:
            raise IMAPConnectorError("The IMAP preset must define a host.")
        if not self.username:
            raise IMAPConnectorError("The IMAP preset must define a username.")
        if not self.password:
            raise IMAPConnectorError("The IMAP preset must define a password.")

        if self.port in (None, ""):
            self.port = 993 if self.use_ssl else 143
        else:
            self.port = int(self.port)

        if not self.mailbox:
            raise IMAPConnectorError("Mailbox cannot be empty.")
        if not self.search_criterion:
            raise IMAPConnectorError("Search criterion cannot be empty.")

    def __enter__(self):
        if self.use_ssl:
            self.connection = imaplib.IMAP4_SSL(self.host, self.port)
        else:
            self.connection = imaplib.IMAP4(self.host, self.port)

        login_status, login_data = self.connection.login(self.username, self.password)
        self._check_status(login_status, login_data, "Unable to log in to the IMAP server")

        select_status, select_data = self.connection.select(self.mailbox, readonly=True)
        self._check_status(select_status, select_data, "Unable to open mailbox '{}'".format(self.mailbox))

        return self

    def __exit__(self, exc_type, exc_value, traceback):
        if self.connection is None:
            return

        try:
            self.connection.close()
        except Exception:
            pass

        try:
            self.connection.logout()
        except Exception:
            pass

    @staticmethod
    def _check_status(status, data, message):
        if status != "OK":
            details = ""
            if data:
                details = " ({})".format(" ".join([
                    item.decode("utf-8", errors="replace") if isinstance(item, bytes) else str(item)
                    for item in data if item is not None
                ]))
            raise IMAPConnectorError("{}{}".format(message, details))

    def search_message_ids(self):
        try:
            search_terms = shlex.split(self.search_criterion)
        except ValueError as error:
            raise IMAPConnectorError("Invalid IMAP search criterion: {}".format(error))

        if not search_terms:
            raise IMAPConnectorError("Search criterion cannot be empty.")

        status, data = self.connection.search(None, *search_terms)
        self._check_status(status, data, "Unable to search the mailbox")
        raw_ids = data[0] if data else b""
        if not raw_ids:
            return []
        return [message_id for message_id in raw_ids.split() if message_id]

    def fetch_message_row(self, message_id):
        fetch_parts = "(UID FLAGS BODY.PEEK[HEADER])"
        if self.fetch_body:
            fetch_parts = "(UID FLAGS RFC822)"

        status, data = self.connection.fetch(message_id, fetch_parts)
        self._check_status(status, data, "Unable to fetch message {}".format(message_id.decode("utf-8", errors="replace")))

        uid = None
        flags = None
        raw_message = None

        for item in data:
            if not isinstance(item, tuple):
                continue
            metadata, payload = item
            metadata_text = metadata.decode("utf-8", errors="replace")
            if "UID " in metadata_text:
                uid = metadata_text.split("UID ", 1)[1].split(" ", 1)[0]
            if "FLAGS (" in metadata_text:
                flags = metadata_text.split("FLAGS (", 1)[1].split(")", 1)[0]
            raw_message = payload

        if raw_message is None:
            raise IMAPConnectorError("No message payload returned for message {}".format(message_id.decode("utf-8", errors="replace")))

        parsed = email.message_from_bytes(raw_message, policy=email.policy.default)
        body_text, body_html = (None, None)
        if self.fetch_body:
            body_text, body_html = _extract_body_parts(parsed)

        return {
            "message_sequence_id": message_id.decode("utf-8", errors="replace"),
            "uid": uid,
            "mailbox": self.mailbox,
            "message_id": _decode_header_value(parsed.get("Message-ID")),
            "subject": _decode_header_value(parsed.get("Subject")),
            "from": _extract_address_values(parsed, "From"),
            "to": _extract_address_values(parsed, "To"),
            "cc": _extract_address_values(parsed, "Cc"),
            "bcc": _extract_address_values(parsed, "Bcc"),
            "reply_to": _extract_address_values(parsed, "Reply-To"),
            "date": _decode_header_value(parsed.get("Date")),
            "flags": flags,
            "has_attachments": any(
                part.get("Content-Disposition", "").lower().startswith("attachment")
                for part in parsed.walk()
            ),
            "body_text": body_text,
            "body_html": body_html,
        }


class IMAPConnector(Connector):
    def __init__(self, config, plugin_config):
        Connector.__init__(self, config, plugin_config)

    def get_read_schema(self):
        return {
            "columns": [
                {"name": "message_sequence_id", "type": "string"},
                {"name": "uid", "type": "string"},
                {"name": "mailbox", "type": "string"},
                {"name": "message_id", "type": "string"},
                {"name": "subject", "type": "string"},
                {"name": "from", "type": "string"},
                {"name": "to", "type": "string"},
                {"name": "cc", "type": "string"},
                {"name": "bcc", "type": "string"},
                {"name": "reply_to", "type": "string"},
                {"name": "date", "type": "string"},
                {"name": "flags", "type": "string"},
                {"name": "has_attachments", "type": "boolean"},
                {"name": "body_text", "type": "string"},
                {"name": "body_html", "type": "string"},
            ]
        }

    def generate_rows(self, dataset_schema=None, dataset_partitioning=None,
                      partition_id=None, records_limit=-1):
        with IMAPMailboxReader(self.config) as reader:
            message_ids = reader.search_message_ids()

            # Most users expect the newest messages first.
            message_ids.reverse()

            emitted = 0
            for message_id in message_ids:
                if records_limit >= 0 and emitted >= records_limit:
                    break
                yield reader.fetch_message_row(message_id)
                emitted += 1

    def get_writer(self, dataset_schema=None, dataset_partitioning=None,
                   partition_id=None, write_mode="OVERWRITE"):
        raise NotImplementedError

    def get_partitioning(self):
        raise NotImplementedError

    def list_partitions(self, partitioning):
        return []

    def partition_exists(self, partitioning, partition_id):
        raise NotImplementedError

    def get_records_count(self, partitioning=None, partition_id=None):
        with IMAPMailboxReader(self.config) as reader:
            return len(reader.search_message_ids())
