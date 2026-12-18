# Responsible use

This tool collects information that veterinary hospitals have chosen to publish on their own websites. Being public does not mean anything goes. Please:

- **Respect robots.txt and rate limits.** The defaults do (robots.txt on, 1 second between requests to the same site, 20 sites in parallel). Don't use `--ignore-robots` outside local testing, and don't lower `--delay` much. These are small businesses with small servers.
- **Have a legitimate purpose** such as recruiting, partnerships or research, and follow the laws that apply to you: CAN-SPAM and state marketing/privacy rules in the US, GDPR/UK GDPR for people in Europe, CASL in Canada. Cold-emailing people can be regulated even when their email is public.
- **Honor opt-outs.** If someone asks to be removed from your list, remove them.
- **Prefer hospital contacts.** `--hospital-contact-only` outputs only each hospital's general email and phone, never a person's direct contact details.
- **Don't republish personal data.** Don't post rosters with named individuals and personal emails on a public website or dataset.
- **Check the sources.** Output is machine-extracted and will contain mistakes. Verify before you act on it, and never present it as authoritative.

The maintainers aren't responsible for how the tool is used. See the LICENSE.
