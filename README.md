# MSHTML-investigation-project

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

### Question 1: Examining the Employees_Contact_Audit_Oct_2021.docx file, what is the malicious IP in the docx file?

A Docx file, being a type of Office Open XML (OOXML) format, is essentially a compressed ZIP archive. This archive typically contains various XML files that define the document's structure, content, and properties, and may also include other media files like images or videos. To begin our analysis, we will use the `zipdump.py` tool which will allow us to examine the internal structure and content of this ZIP archive, specifically looking for embedded objects, analyzing the XML structures, and identifying any potentially suspicious files or anomalies that might warrant further investigation.

The following command reports the content of the specified ZIP file:
```
python3 zipdump.py ~/Desktop/ChallengeFiles/Employees_Contact_Audit_Oct_2021.docx
```
![[Q1-1.png]]


The `zipdump.py` output for `Employees_Contact_Audit_Oct_2021.docx` appears standard for a docx document, lacking immediate malicious indicators like VBA macros (`vbaProject.bin`or `word/vbaData.bin`), embedded executables  (`.exe`, `.dll`), script files (`.ps1`, `.bat`, `.vbs`, `.js`), or unusually named files. 
However, this doesn't preclude hidden malicious external links or objects. Therefore, our next step is to analyze the document's XML files for such links, focusing on `word/_rels/document.xml.rels` as it's designed to define external relationships.

We will use the following command which extracts the raw content of the ninth stream (index 9); `word/_rels/document.xml.rels`, from the compressed `.docx` file and then pipes that XML content to `xmldump.py` for pretty-printed (indented and human-readable) display:
```
python3 zipdump.py -s 9 -d ~/Desktop/ChallengeFiles/Employees_Contact_Audit_Oct_2021.docx | python3 xmldump.py pretty
```

![[Q1-2.png]]

This XML output from `word/_rels/document.xml.rels`which represents the document's relationships, indicates a highly suspicious external link via `Relationship Id="rId5"`. Its `Type` is `oleObject`and its `Target` is an `mhtml` URI pointing to an IP address (`175.24.190.249`) attempting to retrieve `note.html`. This strongly suggests an attempt to exploit a vulnerability to fetch and potentially execute content from a remote server.

Additionally, the following XML output from the word/document.xml (index 10) confirms the previous observation; linked OLE object (Object Linking and Embedding)  of type `htmlfile` with `r:id="rId5"`which strongly indicates a potential external connection or exploit attempt.
The other relationships don't indicate malicious activity for the `.docx` file.

![[Q1-3.png]]

To confirm our observation and verify the reputation of this suspicious IP address , we'll consult Threat Intelligence platforms such as [VirusTotal](https://www.virustotal.com/gui/home/upload) and [AbuseIPDB](https://www.abuseipdb.com/). We'll use both for a more complete analysis.

![[Vendor's analysis_Q1.png]]

![[Relationship tab on VT_Q1.png]]

As shown by the security vendors' analysis in Virustotal, the IP address `175.24.190.249` is flagged as "Malicious" which indicates that their own intelligence and detection engines have identified it as a threat. Additionally, if we take a look at the "RELATIONS" tab, we can also see that this IP address communicates with the Employees_Contact_Audit_Oct_2021.docx file, which confirms that this file is infected with an embedded link leading to the IP address. 

We'll also take a look at [AbuseIPDB](https://www.abuseipdb.com/):

![[AbuseIPDB_Q1.png]]

Despite malicious activity confirmed in our previous analysis and VirusTotal, the IP's absence from AbuseIPDB strongly suggests its activity was targeted or specialized, rather than generating the broad "abuse" traffic AbuseIPDB collects. This aligns with the nature of a zero-day vulnerability, which is typically exploited discreetly to avoid detection. Additionally, the suspicious finding that the IP originates from China, despite being linked to an English-language document, further strengthens the assessment of malicious intent and likely foreign adversary involvement.

**Answer to the question:**
175.24.190.249

### Question 2: Examining the Employee_W2_Form.docx file, what is the malicious domain in the docx file?

Since this file is also a `.docx` file, we need to extract its content to see which XML files it contains. We will use the same command to achieve this.

```
python3 zipdump.py ~/Desktop/ChallengeFiles/Employee_W2_Form.docx
```

![[Q2-1.png]]

Again, the  `zipdump.py` output for `Employee_W2_Form.docx` appears standard for a docx document. Looking at the XML file names, there are no indication of VBA macros, embedded executables, script files, or unusually named files. 

However, just like with the previous  file, this doesn't preclude hidden malicious external links or objects. Since we are looking for a domain name, our next step will be to analyze the document's XML files for such information. We will focus on `word/_rels/document.xml.rels` as it's designed to define external links.

The following command extracts the raw content of the thirteenth stream (index 13), which is `word/_rels/document.xml.rels`, from the compressed `.docx` file and then pipes that XML content to `re-search.py` to search that content for any common web addresses, domain names, or IP addresses:

```
python3 zipdump.py -s 13 -d ~/Desktop/ChallengeFiles/Employee_W2_Form.docx | python3 re-search.py "(http[s]?://[^\s\"']+|[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+|(?:\d{1,3}\.){3}\d{1,3})"
```

![[Q2-2.png]]

Here, the suspicious element is the domain `arsenal.30cm.tw` appearing twice in relation to `oleObject` and `word.html`. This suggests a potential OLE exploit attempting to load content from an external, non-standard domain within a Word document, which is a common tactic for malware delivery or command and control. The domain `arsenal.30cm.tw` should be further investigated with [Virustotal]([VirusTotal - Home](https://www.virustotal.com/gui/home/upload))and [ANY.RUN]([Interactive Online Malware Analysis Sandbox - ANY.RUN](https://app.any.run/#register)).

![[Q2-4 1.png]]

![[Q2-5 1.png]]

The domain `arsenal.30cm.tw` is flagged as "Malicious" by multiple security vendors on VirusTotal. Furthermore, examining the "RELATIONS" tab reveals its presence in various other files, some of which attempt to connect to or embed the domain upon opening or execution. These strongly indicate the malicious nature of `arsenal.30cm.tw`. As best practice, we will further investigate this domain using a sandboxed environment like ANY.RUN. This will provide the crucial behavioral context that static analysis tools like VirusTotal might miss, offering a comprehensive view of how the domain interacts within a live system.

![[Q2-6.png]]

The lack of activity in ANY.RUN is attributed to the domain being unreachable/offline at the time of dynamic analysis, which does not negate its past or potential malicious nature. 
While our existing evidence found in Virustotal is strong, it's always good practice in cybersecurity to gather as much intelligence as possible. We'll take a look at another Threat Intelligence platform called [OTX ]([LevelBlue - Open Threat Exchange](https://otx.alienvault.com/)).

![[Screenshot 2025-07-31 061913 1.png]]

![[Screenshot 2025-07-31 061941 1.png]]

This OTX output definitively confirms `arsenal.30cm.tw` is malicious because it explicitly states the domain "hosted" and "communicated" with "1 malicious files," one of which is specifically identified as "SLF:MamacseMacro.A" and confirmed to be a Trojan via its SHA-256 hash. Additionally, the presence of an "Open directory" highlights a severe vulnerability exploited to distribute malware, and the Passive DNS records link the domain to IP addresses known for malicious activity on a cloud hosting provider frequently abused by threat actors.

**Answer to the question:**
arsenal.30cm.tw


### Question 3: Examining the Work_From_Home_Survey.doc file, what is the malicious domain in the doc file?

In this case, we're analyzing a `.doc` file which, unlike a `.docx`, is a binary, uncompressed Word document based on the OLE (Object Linking and Embedding) format. To identify any embedded malicious domains, we’ll use OLE analysis tools such as `oleid.py` and `oleobj.py` from the `oletools` suite. These tools help detect macros, auto-execution triggers, and external object references that may reveal links to malicious domains.

The following command performs a quick analysis of the `.doc` file to detect **macros**, **external relationships**, and other **suspicious features** like OLE objects or auto-execution:

```
python3 oleid.py ~/Desktop/ChallengeFiles/Work_From_Home_Survey.doc
```

![[Q3-1.png]]

The output from the `oleid` tool indicates the presence of 1 external relationship, which is suspicious because `.doc` files typically don't use external relationships like `.docx` files do. If `oleid` flags one, it may suggest an embedded object or link crafted to connect to a remote server, a common tactic in phishing or malware delivery.

To investigate further, we’ll use the `oleobj` tool to extract and analyze any embedded OLE objects that might be responsible for this external relationship.
The following command will attempt to extract embedded objects and reveal any URLs or remote references, helping us determine if the file is malicious:

```
python3 olobj.py ~/Desktop/ChallengeFiles/Work_From_Home_Survey.doc
```

![[Q3-2.png]]

The output of the `oleobj` command reveals a suspicious URL pointing to the domain `trendparlye.com`, which raises red flags due to its unusual name and potential use in phishing or malware delivery. The output also indicate that the suspicious URL is potentially used as an exploit for CVE-2021-40444. To investigate further, we’ll check this domain on [VirusTotal](https://www.virustotal.com/). This will help us confirm that `trendparlye.com` has been flagged as malicious, linked to known malware campaigns, or found embedded in other suspicious files or URLs.


![[Q3-3.png]]

![[Q3-4.png]]

Multiple trusted security vendors classify the domain `trendparlye.com` as malicious or malware-related, reinforcing its threat profile. Additionally, in the "RELATIONS" tab, This domain is flagged as malicious, with 9 out of 94 engines detecting it as suspicious. Passive DNS records show it resolved to IP `99.83.154.118` in 2022 with detections, while an earlier resolution to `127.0.0.1` likely reflects sandbox behavior or malware redirection. It has been linked to five malicious files, including RAR, ZIP, and Office Documents such as the one we are currently analyzing, confirming its malicious nature, and suggesting its use in phishing or malware distribution campaigns involving fake surveys and criminal-themed lures.

**Answer to the question:**
trendparlye.com

### Question 4: Examining the income_tax_and_benefit_return_2021.docx file, what is the malicious domain in the docx file?

Here, just like for Question #2, we are dealing with a `.docx` file and looking for a malicious domain. To do so, we need to extract the content of the `income_tax_and_benefit_return_2021.docx` file to see which XML objects it contains. 

We will use the same commands to achieve this:

```
python3 zipdump.py ~/Desktop/ChallengeFiles/income_tax_and_benefit_return_2021.docx 
```

![[Q4-1 2.png]]

Again, the  `zipdump.py` output for `income_tax_and_benefit_return_2021.docx` appears standard for a docx document. However, just like previously, we will focus on `word/_rels/document.xml.rels` (index 19) as it's designed to define external links.

We'll use the same command as question #2; to search the content of the `.docx` file for any common web addresses, domain names, or IP addresses:

```
python3 zipdump.py -s 19 -d ~/Desktop/ChallengeFiles/income_tax_and_benefit_return_2021.docx | python3 re-search.py "(http[s]?://[^\s\"']+|[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+|(?:\d{1,3}\.){3}\d{1,3})"
```

![[Q4-2 1.png]]

The output indicates that the `.docx` file contains an embedded external relationship pointing to the domain `hidusi.com`, specifically to the URL `http://hidusi.com/e8c76295a5f9acb7/side.html`. Again, this is suspicious because such external links in Office documents are often used to load malicious content or track user activity. For a more in-depth analysis, we will investigate the domain further with [Virustotal]([VirusTotal - Home](https://www.virustotal.com/gui/home/upload))and [ANY.RUN]([Interactive Online Malware Analysis Sandbox - ANY.RUN](https://app.any.run/#register))


![[Q4-3.png]]

![[Q4-4.png]]

The Virustotal output from the "DETECTION" tab indicates that the domain `hidusi.com` is classified as malicious by multiple trusted security vendors. Additionally, in the "RELATIONS" tab, This domain is also flagged with 15 out of 94 engines detecting it as suspicious. Passive DNS records show it has resolved to multiple IP addresses with a history of detections. The domain is associated with numerous malicious files, including Office Open XML documents and executables with high detection rates (e.g., `bpekybwytq.exe` at 44/67). Some of these files use names associated with known exploits, indicating the domain is likely used for distributing malware via phishing attacks.


![[Q4-5 1.png]]

The IoCs from the ANY.RUN analysis indicate that the domain `hidusi.com` is highly suspicious. The analysis shows that visiting this URL leads to the dropping of multiple files with suspicious SHA256 hashes into temporary and browser data directories, specifically within folders related to an unpacker process. This activity is strongly indicative of a malicious browser extension being installed.
The domain also makes numerous requests for images, stylesheets, and other files, which is a common tactic used to mimic a legitimate website. Additionally, there are DNS requests to other domains, suggesting potential communication with other services. The overall behavior points to a compromised session resulting from visiting the domain.

**Answer to the question:**
hidusi.com

### Question 5: What is the vulnerability the above files exploited?

To answer this question, we will retrieve the hash value from each file and verify which vulnerability they are related to with Virustotal and another . 

Specify the command to find the SHA256 file hash for each documents and then check the Virustotal results of the hash for each documents. Go one at a time. 
tal results of the hash for each documents. Go one at a time. 
md5sum filename
or
sha256 filename 

root@ip-172-31-0-33:~/Desktop/ChallengeFiles# md5sum Employees_Contact_Audit_Oct_2021.docx 
d5742309ba8146be9eab4396fde77e4e  Employees_Contact_Audit_Oct_2021.docx

root@ip-172-31-0-33:~/Desktop/ChallengeFiles# md5sum 
Employee_W2_Form.docx 
45e7d6562bfddb816d45649dd667abde  Employee_W2_Form.docx

root@ip-172-31-0-33:~/Desktop/ChallengeFiles# md5sum 
Work_From_Home_Survey.doc
41dacae2a33ee717abcc8011b705f2cb  Work_From_Home_Survey.doc


root@ip-172-31-0-33:~/Desktop/ChallengeFiles# md5sum income_tax_and_benefit_return_2021.docx
55998cb43459159a5ed4511f00ff3fc8  income_tax_and_benefit_return_2021.docx

**Answer to the question:**
cve-2021-40444



Questions to answer:

Examing the Employees_Contact_Audit_Oct_2021.docx file, what is the malicious IP in the docx file?
175.24.190.249

Examining the Employee_W2_Form.docx file, what is the malicious domain in the docx file?
arsenal.30cm.tw

Examing the Work_From_Home_Survey.doc file, what is the malicious domain in the doc file?
trendparlye.com

Examing the income_tax_and_benefit_return_2021.docx, what is the malicious domain in the docx file?
hidusi.com

What is the vulnerability the above files exploited?
cve-2021-40444


---------------------
## Mitigation

- These mitigations work by blocking ActiveX controls 
- Disable document preview in Windows Explorer. 
- Download the following Microsoft security update (find it).
- Educate users about phishing attacks, to ensure that they remain vigilant about opening any type of files or links.

--------------




## Glossary:

- **MSHTML:** This is the part of Microsoft Windows that helps display web content. Sometimes, malware in Word documents tries to use MSHTML to run malicious code, as if it were a web page.
    
- **ActiveX:** These are small programs that can add extra features to applications, including Word. Essentially, ActiveX is a legacy component program object developed by Microsoft to allow application to reuse the same functionality without extra development work. But, it included security flaws as ActiveX controls could sometimes malfunction  or give you content that you don't want. In some cases, these apps might be used to collect info from your PC, damage info on your PC, install software on your PC without your agreement or let someone else control your PC remotely. Malware can hide in ActiveX controls to run harmful code when a document is opened.
    
- **RTF Attachments:** RTF stands for "Rich Text Format." These are basic text documents, but they can sometimes be crafted to exploit vulnerabilities and deliver malware when opened, even though they look simple.
    
- **OOXML Document:** This refers to the newer file formats for Microsoft Office documents, like `.docx`, `.xlsx`, and `.pptx`. They are essentially collections of XML files and other data, and malware often embeds itself within these components.
    
- **CAB Files:** These are compressed archive files, like a `.zip` file. Malware can be hidden inside CAB files, which might then be extracted and run by a malicious Word document.
    
- **HTA Files:** HTA stands for "HTML Application." These are programs written using web technologies (HTML, CSS, JavaScript) but designed to run as standalone applications. A malicious Word document might drop and run an HTA file to execute malware.
    
- **DLL:** DLL stands for "Dynamic Link Library." These are shared pieces of code that many programs use. Malware often uses or creates its own DLLs to perform malicious actions, which can be loaded by a compromised Word document or a program it launches.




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
