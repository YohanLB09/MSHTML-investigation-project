# MSHTML Investigation Project

## Challenge Description

This LetsDefend challenge is based on the Microsoft MSHTML zero-day vulnerability that was found in 2021. According to Microsoft, this vulnerability involved a hacker tricking someone into opening a dangerous Office document, like a Word file, which secretly contained web-like features powered by Microsoft’s built-in browser engine (MSHTML). When opened, the file activates a hidden tool called an ActiveX control, a small executable piece of code, which could then take control of the computer and do harmful things like installing malware or stealing data, often without the user even noticing.

For this challenge, we have to analyze four Word documents, and answer each questions one at a time.

The challenge can be found [here](https://app.letsdefend.io/challenge/mshtml).

--------
## Tools available

- XLMMacroDeobfuscator-master.zip
- numbers-to-string.py
- Tools/oledump_V0_0_60.zip
- oletools-master.zip
- re-search.py
- reextra.py
- reextra.pyc
- xmldump.py
- zipdump.py

--------- 
## Challenge Walkthrough




---------------------
## Mitigation

- These mitigations work by blocking ActiveX controls 
- Disable document preview in Windows Explorer. 
- Download the following Microsoft security update (find it).
- Educate users about phishing attacks, to ensure that they remain vigilant about opening any type of files or links.
-----
## References

[Cheat Sheet for Analyzing Malicious Documents | SANS Institute](https://www.sans.org/posters/cheat-sheet-for-analyzing-malicious-documents)

[Microsoft shares temp fix for ongoing Office 365 zero-day attacks](https://www.bleepingcomputer.com/news/security/microsoft-shares-temp-fix-for-ongoing-office-365-zero-day-attacks/)

[Office Open XML - What is OOXML?](http://officeopenxml.com/index.php)

[Windows MSHTML zero-day exploits shared on hacking forums](https://www.bleepingcomputer.com/news/microsoft/windows-mshtml-zero-day-exploits-shared-on-hacking-forums/)

[Didier Stevens | (blog 'DidierStevens)](https://blog.didierstevens.com/)

[DidierStevensSuite/zipdump.py at master · DidierStevens/DidierStevensSuite · GitHub](https://github.com/DidierStevens/DidierStevensSuite/blob/master/zipdump.py)

[LetsDefend — MSHTML Challenge Walkthrough | by Drew Arpino | Medium](https://stumblesec.medium.com/letsdefend-mshtml-challenge-walkthrough-f17c58f537fa) 

[MSHTML - LetsDefend | CVE-2021-40444 challenge | Medium](https://ritamdey.medium.com/mshtml-letsdefend-ff675dcce180)
