from src.email.outlook_sender import OutlookEmailSender
from src.email.smtp_sender import SmtpEmailSender


def get_email_sender(config):
    provider = config.get("email_provider", "outlook")
    if provider == "smtp":
        return SmtpEmailSender(
            host=config["smtp_host"],
            port=int(config["smtp_port"]),
            username=config["smtp_username"],
            password=config["smtp_password"],
            use_tls=config.get("smtp_use_tls", True),
            from_address=config.get("smtp_from_address") or config["smtp_username"],
            max_workers=int(config.get("smtp_max_workers", 3)),
            rate_per_minute=float(config.get("smtp_rate_per_minute", 30)),
        )
    return OutlookEmailSender()
