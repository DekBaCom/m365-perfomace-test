# คู่มือการใช้งาน M365 Performance Test

PowerShell tool สำหรับ Microsoft 365 Implementer ใช้ตรวจหาสาเหตุเมื่อผู้ใช้แจ้งว่า "Office / Microsoft 365 ช้า"
วัดตั้งแต่เครือข่าย, บริการ M365 หลัง sign in, การเปิดแอป Office ไปจนถึงสภาพเครื่อง แล้วสรุปเป็นรายงาน HTML
พร้อม **Findings** ที่บอกว่าน่าจะช้าเพราะอะไรและควรแก้อย่างไร

| ไฟล์ | ใช้ทำอะไร |
|---|---|
| [`Test-M365Latency.ps1`](../Test-M365Latency.ps1) | สคริปต์หลัก มี GUI เลือกเทสได้, โหมด headless, รายงาน HTML, history, alert, support bundle |
| [`Intune-Detect-M365Latency.ps1`](../Intune-Detect-M365Latency.ps1) | สคริปต์แบบเบาสำหรับ Intune Remediations ใช้ดูภาพรวมทั้งองค์กร ส่งเข้า Log Analytics ได้ |
| [`samples/sample-report.html`](../samples/sample-report.html) | ตัวอย่างรายงาน (ข้อมูลจำลอง) |

---

## สถานะการทดสอบ (อ่านก่อนใช้งาน)

| ส่วน | สถานะ |
|---|---|
| Syntax ทั้งสองไฟล์ | ✅ ผ่าน PowerShell 7 parser |
| การวัด HTTPS ผ่าน proxy, background runspace, Findings, รายงาน HTML, history, support bundle | ✅ ทดสอบบน PowerShell 7 (Linux) ด้วยข้อมูลจริงบางส่วนและข้อมูลจำลอง |
| GUI (WinForms), เปิดแอป Office / safe mode, registry, CIM, netsh, Get-NetAdapter, Resolve-DnsName | ⚠️ **ยังไม่ได้ทดสอบบน Windows** |
| Sign in และ Microsoft Graph (inbox, OneDrive, SharePoint, Teams, service health), Teams UDP/STUN | ⚠️ **ยังไม่ได้ทดสอบกับ tenant จริง** |

ให้ทดสอบบนเครื่องทดสอบก่อนใช้งานจริง ดูขั้นตอนใน [การทดสอบก่อนใช้งานจริง](#การทดสอบก่อนใช้งานจริง)

> **เกี่ยวกับรูปในคู่มือนี้**
> - รูปหน้าต่าง GUI เป็น **ภาพจำลองที่วาดตามโค้ด** (layout, ปุ่ม, คอลัมน์ และข้อความตรงกับสคริปต์) **ไม่ใช่ภาพหน้าจอจริง** เพราะยังไม่ได้รันบน Windows
> - รูปรายงาน HTML เป็น **ภาพจริงของรายงานที่สคริปต์สร้าง** แต่ใช้ข้อมูลจำลอง ตัวเลขจึงไม่ใช่ผลวัดจริง
> - ไดอะแกรมวาดขึ้นเพื่ออธิบายการทำงาน

---

## สารบัญ

1. [ความสามารถ](#ความสามารถ)
2. [ความต้องการของระบบ](#ความต้องการของระบบ)
3. [ติดตั้ง](#ติดตั้ง)
4. [ใช้งานแบบ GUI](#ใช้งานแบบ-gui)
5. [ขั้นตอนหาสาเหตุเมื่อ Microsoft 365 ช้า](#ขั้นตอนหาสาเหตุเมื่อ-microsoft-365-ช้า)
6. [ใช้งานแบบ headless และตั้งเวลา](#ใช้งานแบบ-headless-และตั้งเวลา)
7. [รายการเทสทั้งหมด](#รายการเทสทั้งหมด)
8. [Sign in และสิทธิ์ Microsoft Graph](#sign-in-และสิทธิ์-microsoft-graph)
9. [อ่านรายงาน](#อ่านรายงาน)
10. [Alert ผ่าน Teams และอีเมล](#alert-ผ่าน-teams-และอีเมล)
11. [Support bundle](#support-bundle)
12. [Deploy ผ่าน Intune และ Log Analytics](#deploy-ผ่าน-intune-และ-log-analytics)
13. [พารามิเตอร์ทั้งหมด](#พารามิเตอร์ทั้งหมด)
14. [การทดสอบก่อนใช้งานจริง](#การทดสอบก่อนใช้งานจริง)
15. [แก้ปัญหาที่พบบ่อย](#แก้ปัญหาที่พบบ่อย)
16. [ข้อจำกัด](#ข้อจำกัด)

---

## ความสามารถ

- **เมนูเลือกเทส** แยกกลุ่ม Network / Service / App / Diagnostics และมีปุ่มลัดเลือกเป็นชุด
- **Network**: วัด DNS, TCP 443 และ HTTPS time-to-first-byte ไปยัง endpoint หลักของ M365 ผ่าน proxy ของเครื่อง (แบบเดียวกับที่ Office ใช้) และทดสอบ **Teams media ผ่าน UDP 3478**
- **Service (sign in)**: วัดประสิทธิภาพงานจริงผ่าน Microsoft Graph เช่น อ่าน inbox, เปิด SharePoint, ดึงรายชื่อ Teams, **อัปโหลด/ดาวน์โหลด OneDrive เป็น Mbps** และอ่าน **Service health / active issues**
- **App**: วัดเวลาเปิด Outlook, Word, Excel, PowerPoint, OneNote และ new Teams จนหน้าต่างหลักขึ้น และ **เทียบกับ safe mode** เพื่อดูผลของ add-in
- **Diagnostics**:
  - Office: version, update channel, add-in ที่โหลดตอนเปิด, add-in ที่ Office ปิดเอง และขนาด OST
  - Network path: proxy ที่ใช้กับแต่ละ endpoint, WinHTTP proxy, VPN, DNS, gateway, front door (CNAME) และหมวด **Optimize / Allow / Default** จาก Microsoft 365 endpoint web service
  - เครื่อง: CPU, RAM, ดิสก์, uptime, สัญญาณ Wi-Fi และ process ที่ใช้ CPU สูงสุด
- **Findings อัตโนมัติ** พร้อมคำแนะนำ
- **Traceroute** เฉพาะ endpoint ที่ช้า (latency และ loss ราย hop)
- **History / baseline / trend** ต่อเครื่อง
- **Alert** ผ่าน Teams Workflows webhook และอีเมล (Graph)
- **Support bundle** (zip) สำหรับแนบ ticket
- GUI ทำงานใน background runspace จึง **ไม่ค้าง** และกด **Cancel** ได้

### การทำงานภายใน

![สถาปัตยกรรมของสคริปต์](images/diagram-arch.png)

GUI กับงานทดสอบทำงานแยก thread กัน ตัวทดสอบรันใน background runspace แล้วส่งผลกลับผ่าน queue หน้าต่างจึงไม่ค้าง การ sign in เกิดที่ GUI thread แล้วส่งเฉพาะ access token ให้ worker

## ความต้องการของระบบ

| รายการ | รายละเอียด |
|---|---|
| OS | Windows 10 / 11 (หรือ Windows Server ที่มี Desktop Experience สำหรับ GUI) |
| PowerShell | Windows PowerShell 5.1 หรือ PowerShell 7.x บน Windows |
| สิทธิ์เครื่อง | ไม่ต้องเป็น local admin ควรรันเป็น **ผู้ใช้ที่มีปัญหาเอง** เพื่อให้ได้ proxy และ profile ของผู้ใช้คนนั้น |
| Module (เฉพาะเมื่อ sign in) | `Microsoft.Graph.Authentication` |
| เครือข่าย | ออก HTTPS ได้ และถ้าต้องการผลหมวดเครือข่ายให้เข้าถึง `endpoints.office.com` ได้ |

## ติดตั้ง

1. ดาวน์โหลด repository นี้ (Code > Download ZIP) แล้วแตกไฟล์ เช่นไว้ที่ `C:\Tools\m365-performance-test`
2. ปลดบล็อกไฟล์ที่ดาวน์โหลดมาจากอินเทอร์เน็ต:
   ```powershell
   Get-ChildItem C:\Tools\m365-performance-test -Recurse -Filter *.ps1 | Unblock-File
   ```
3. ถ้า execution policy ไม่อนุญาต ให้รันแบบชั่วคราวเฉพาะ process นี้:
   ```powershell
   powershell.exe -ExecutionPolicy Bypass -File .\Test-M365Latency.ps1
   ```
4. (ถ้าจะใช้เทสกลุ่ม Service) ติดตั้ง module:
   ```powershell
   Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
   ```

รายงาน, `history.csv`, cache ของ endpoint list และ support bundle จะอยู่ใน `Documents\M365LatencyReports` (เปลี่ยนได้ด้วย `-OutputPath`)

## ใช้งานแบบ GUI

เปิดโปรแกรม:

```powershell
.\Test-M365Latency.ps1 -TenantName contoso
```

### ส่วนต่างๆ ของหน้าต่าง

![หน้าต่างหลัก (ภาพจำลอง)](images/gui-results.png)

| # | ส่วน | ใช้ทำอะไร |
|---|---|---|
| 1 | **Tenant / Samples** | ชื่อสั้นของ tenant (เช่น `contoso` จาก `contoso.sharepoint.com`) เพื่อเปิดเทส SharePoint/OneDrive และจำนวนครั้งที่วัดต่อเทส |
| 2 | **Sign in** | เข้าสู่ระบบ Microsoft 365 เพื่อเปิดเทสกลุ่ม Service หลัง sign in ปุ่มจะเปลี่ยนเป็น *Signed in* |
| 3 | **Run test / Cancel** | เริ่มเทส และหยุดหลังขั้นตอนปัจจุบัน (ได้รายงานบางส่วน) |
| 4 | **Open report / Support bundle / Open folder** | เปิดรายงาน HTML ล่าสุด, สร้าง zip สำหรับแนบ ticket, เปิดโฟลเดอร์ผลลัพธ์ |
| 5 | **ตัวเลือก** | *Compare Office safe mode*, *Traceroute slow endpoints*, *Send alerts* (ใช้ได้เมื่อรันพร้อม `-TeamsWebhookUrl` หรือ `-AlertEmail`) |
| 6 | **เมนูเลือกเทส** | ติ๊กเทสที่ต้องการ ชื่อขึ้นต้นด้วยกลุ่ม `[Network]` `[Service]` `[App]` `[Diagnostics]` |
| 7 | **ปุ่มลัด** | **All**, **None**, **Network** (= Network + Diagnostics), **Office apps** (= App + Diagnostics), **+ Service** (เพิ่มกลุ่ม Service) |
| 8 | **แท็บ** | **Results** ผลทุกเทส, **Findings** สาเหตุและคำแนะนำ, **Service health** สถานะจาก Microsoft, **Client / network / machine** รายละเอียดแบบข้อความ |
| 9 | **Status** | สีบอกสถานะ: เขียว OK, เหลือง WARN, ชมพู CRIT, แดง DOWN, เทา SKIPPED |
| 10 | **แถบสถานะ** | ขั้นตอนที่กำลังทำ, ตำแหน่งไฟล์รายงาน และ progress bar |

### ขั้นตอนใช้งาน

**ขั้นที่ 1: ตั้งค่าเบื้องต้น**
ใส่ชื่อ tenant ในช่อง Tenant (1) และปรับ Samples ถ้าต้องการ ค่า 3 เหมาะกับการตรวจทั่วไป ถ้าจะเทสแอป Office แนะนำให้ใช้ 1 เพราะเปิดปิดแอปซ้ำหลายรอบใช้เวลานาน

**ขั้นที่ 2: เลือกเทส**
เริ่มจากกดปุ่มลัด **Network** (7) เพื่อเลือกกลุ่ม Network และ Diagnostics ซึ่งไม่ต้อง sign in และไม่เปิดแอป

**ขั้นที่ 3: Sign in (ถ้าต้องการวัดงานจริงหลัง sign in)**
กด **Sign in** (2) แล้วเข้าสู่ระบบในหน้าต่างหรือ browser ที่เปิดขึ้น เทสกลุ่ม Service จะถูกติ๊กให้อัตโนมัติ
ครั้งแรกอาจต้องให้ admin consent ดู [Sign in และสิทธิ์ Microsoft Graph](#sign-in-และสิทธิ์-microsoft-graph)

**ขั้นที่ 4: เลือกตัวเลือกเพิ่มเติม** (5)
- ติ๊ก **Traceroute slow endpoints** เพื่อดูว่าช้าที่ hop ไหน
- ถ้าจะเทสแอป Office ให้ติ๊กแอปในเมนูและติ๊ก **Compare Office safe mode**

> **ก่อนเทสแอป Office** ให้บันทึกงานและปิดแอปนั้นก่อน สคริปต์จะข้ามแอปที่เปิดอยู่ และปิดแอปด้วย `CloseMainWindow` ไม่ใช้การ kill
> new Teams มักทำงานอยู่ใน tray ต้องคลิกขวาที่ไอคอนแล้วเลือก **Quit** ก่อน

**ขั้นที่ 5: กด Run test** (3)
ผลจะขึ้นทีละแถวในแท็บ Results ระหว่างนี้ยังเลื่อนดูหน้าต่างได้ตามปกติ กด **Cancel** ได้ทุกเมื่อ

![ระหว่างรันเทส (ภาพจำลอง)](images/gui-running.png)

**ขั้นที่ 6: อ่านผล**
เมื่อเสร็จ ถ้ามีสิ่งที่ต้องตรวจ โปรแกรมจะสลับไปที่แท็บ **Findings** ให้เอง ผลเรียงจาก CRIT > WARN > INFO แต่ละแถวบอกสิ่งที่พบและคำแนะนำ

![แท็บ Findings (ภาพจำลอง)](images/gui-findings.png)

**ขั้นที่ 7: เก็บผล**
กด **Open report** (4) เพื่อเปิดรายงาน HTML หรือ **Support bundle** เพื่อสร้าง zip สำหรับส่งต่อ

## ขั้นตอนหาสาเหตุเมื่อ Microsoft 365 ช้า

![ขั้นตอนหาสาเหตุ](images/diagram-flow.png)

| ผลที่เห็น | น่าจะเป็นปัญหาที่ |
|---|---|
| Service health ไม่ปกติ หรือเทส Service ช้าแต่ endpoint สาธารณะเร็ว | ฝั่ง Microsoft / tenant |
| Endpoint ผ่าน proxy ช้า, VPN ทำงาน, DNS ช้า, UDP ไม่ตอบ, traceroute มี hop ช้า | เครือข่าย |
| แอปเปิดช้ากว่า safe mode มาก, มี add-in ถูกปิด, OST ใหญ่ | Office client |
| CPU / RAM / ดิสก์ / Wi-Fi มีปัญหา | ตัวเครื่อง |
| ทุกอย่าง OK แต่ผู้ใช้ยังบอกว่าช้า | งานเฉพาะ เช่น mailbox ใหญ่, shared mailbox, SharePoint site บางที่ |

## ใช้งานแบบ headless และตั้งเวลา

```powershell
# ดูชื่อเทสทั้งหมด
.\Test-M365Latency.ps1 -ListTests

# Network + Diagnostics พร้อม traceroute และ support bundle
.\Test-M365Latency.ps1 -TenantName contoso -NoGui -TraceSlow -SupportBundle

# รวมเทสที่ต้อง sign in (ใช้ device code เมื่อไม่มี browser)
.\Test-M365Latency.ps1 -TenantName contoso -NoGui -SignIn -UseDeviceCode

# เฉพาะ Outlook เทียบ safe mode + ข้อมูล Office
.\Test-M365Latency.ps1 -NoGui -Samples 1 -CompareSafeMode -Include 'Outlook*','Office client*'
```

ค่าเริ่มต้นของ headless (เมื่อไม่ใส่ `-Include`) คือกลุ่ม Network และ Diagnostics และรวมกลุ่ม Service เมื่อใช้ `-SignIn` เทสแอปจะรันเฉพาะเมื่อระบุใน `-Include`

**Exit code**: `0` = ปกติ, `1` = มี WARN, `2` = มี CRIT หรือ DOWN

**ตั้งเวลาด้วย Task Scheduler** (รันทุกชั่วโมงในฐานะผู้ใช้ที่ล็อกอินอยู่ ใช้เฉพาะเทสที่ไม่ต้อง sign in):

```powershell
$action  = New-ScheduledTaskAction -Execute 'powershell.exe' `
           -Argument '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "C:\Tools\m365-performance-test\Test-M365Latency.ps1" -TenantName contoso -NoGui -Samples 2'
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Hours 1)
Register-ScheduledTask -TaskName 'M365 Latency Monitor' -Action $action -Trigger $trigger -Description 'Hourly Microsoft 365 latency check'
```

การรันตามเวลาช่วยสร้าง baseline ใน `history.csv` ทำให้เห็นว่า "ช้ากว่าปกติ" เมื่อไหร่

## รายการเทสทั้งหมด

| กลุ่ม | เทส | วัดอะไร | ต้อง sign in |
|---|---|---|---|
| Network | Exchange Online, Teams, Entra ID, Graph, Office.com, SharePoint, OneDrive, Intune admin center, Defender portal, Office CDN | DNS, TCP 443 (direct), HTTPS TTFB ผ่าน proxy | ไม่ |
| Network | Teams media (UDP 3478) | STUN round trip ไปยัง `worldaz.tr.teams.microsoft.com` และ TCP 443 fallback | ไม่ |
| Service | Graph API (signed-in) | `GET /organization` | ใช่ |
| Service | Entra ID - read profile | `GET /me` | ใช่ |
| Service | Exchange Online - read inbox | `GET /me/mailFolders/inbox/messages?$top=10` | ใช่ |
| Service | SharePoint Online - root site / list files | `GET /sites/root`, `GET /sites/root/drive/root/children` | ใช่ |
| Service | Teams - joined teams | `GET /me/joinedTeams` | ใช่ |
| Service | OneDrive - upload/download | อัปโหลด/ดาวน์โหลดไฟล์ขนาด `-TransferSizeMB` แล้วลบ วัด Mbps | ใช่ |
| Service | Service health | health overview และ issue ที่ยังไม่ resolve | ใช่ + role |
| App | Outlook, Word, Excel, PowerPoint, OneNote, Teams (new) | เวลาจนหน้าต่างหลัก (มี title) ขึ้น และ safe mode (ถ้าเลือก) | ไม่ |
| Diagnostics | Office client and add-ins | Click-to-Run, channel, add-in, disabled items, OST, new Teams/Outlook | ไม่ |
| Diagnostics | Network path | proxy ต่อ endpoint, VPN, DNS, gateway, CNAME, หมวด Optimize/Allow | ไม่ |
| Diagnostics | Machine health | CPU, RAM, ดิสก์, uptime, Wi-Fi, top process | ไม่ |

## Sign in และสิทธิ์ Microsoft Graph

สคริปต์ใช้ `Connect-MgGraph` แบบ **delegated** (ทำงานในนามผู้ใช้ที่ sign in) แล้วใช้ access token เรียก Graph โดยตรง เพื่อไม่ให้ overhead ของ SDK ปนในตัวเลขที่วัด

| Scope | ใช้กับ | ต้องมี admin consent |
|---|---|---|
| `User.Read` | อ่านโปรไฟล์ | ไม่ |
| `Organization.Read.All` | Graph API (signed-in) | ใช่ |
| `ServiceHealth.Read.All` | Service health | ใช่ |
| `Mail.ReadBasic` | อ่าน inbox (เฉพาะหัวเรื่อง ไม่อ่านเนื้อหา) | ไม่ |
| `Files.ReadWrite` | OneDrive upload/download | ไม่ |
| `Sites.Read.All` | SharePoint | ไม่ |
| `Team.ReadBasic.All` | Teams | ไม่ |
| `Mail.Send` | ขอเฉพาะเมื่อใช้ `-AlertEmail` | ไม่ |

- **Service health** ต้องมี role เช่น Global Reader, Service Support Administrator หรือ Message Center Reader
- ครั้งแรกอาจต้องให้ Global Admin / Privileged Role Admin กด consent ให้ "Microsoft Graph Command Line Tools"
- ถ้าไม่มีสิทธิ์บางตัว เทสนั้นจะขึ้น **SKIPPED** พร้อมเหตุผล ไม่ทำให้ทั้งการรันล้ม
- เทส OneDrive สร้างไฟล์ชั่วคราวในโฟลเดอร์ `M365LatencyProbe` แล้วลบทิ้ง ไฟล์ที่ลบจะไปอยู่ใน Recycle bin ของผู้ใช้ และโฟลเดอร์ว่างจะยังอยู่

## อ่านรายงาน

### สถานะ

| สถานะ | ความหมาย |
|---|---|
| OK | ปกติ |
| WARN | เกินเกณฑ์ WARN หรือมีบาง sample ล้มเหลว |
| CRIT | เกินเกณฑ์ CRIT |
| DOWN | วัดไม่ได้เลย |
| SKIPPED | ไม่ได้รัน (ไม่ได้ sign in, ไม่มีสิทธิ์, ไม่ได้ติดตั้งแอป, ไม่ได้ใส่ tenant ฯลฯ) |

### เกณฑ์เริ่มต้น

| ประเภท | WARN | CRIT | พารามิเตอร์ |
|---|---|---|---|
| Network (HTTPS TTFB) | ≥ 300 ms | ≥ 800 ms | `-WarnMs`, `-CritMs` |
| Service (Graph) | ≥ 1000 ms | ≥ 3000 ms | `-PerfWarnMs`, `-PerfCritMs` |
| App launch | ≥ 3000 ms | ≥ 8000 ms | `-AppWarnMs`, `-AppCritMs` |
| OneDrive throughput | < 5 Mbps | < 1 Mbps | `-MinMbpsWarn`, `-MinMbpsCrit` |
| Teams media UDP RTT | ≥ 100 ms | ≥ 200 ms | (ค่าคงที่ในสคริปต์) |
| DNS (ใช้ใน Findings) | ≥ 100 ms | - | (ค่าคงที่ในสคริปต์) |

### ส่วนต่างๆ ของรายงาน

![ส่วนบนของรายงาน: การ์ดสรุปและ Findings](images/report-overview.png)

1. **การ์ดสรุป**: จำนวนแต่ละสถานะ และจำนวน Findings
2. **Findings and recommendations**: สิ่งที่ควรตรวจ เรียงจาก CRIT > WARN > INFO
3. **Results**: ผลทุกเทส พร้อม **Baseline** (median ของ 20 ครั้งล่าสุดบนเครื่องนี้), **vs baseline** (%) และ **Trend** (กราฟเล็ก)
4. **Service health**, **Office client and add-ins**, **Network path**, **Machine health**, **Traceroute** (พับ/ขยายได้)

![ตาราง Results พร้อม baseline และ trend](images/report-results.png)

คอลัมน์ **Baseline** และ **Trend** จะมีค่าเมื่อเครื่องนั้นเคยรันมาแล้ว (อ่านจาก `history.csv`) ตัวอย่างนี้ Exchange Online ปกติอยู่ที่ประมาณ 165 ms แต่ครั้งนี้ 520 ms (+215%)

![ส่วน Office client and add-ins](images/report-client.png)

![ส่วน Network path](images/report-network.png)

ในส่วน Network path ให้ดูคอลัมน์ **Category** คู่กับ **Proxy** ถ้า endpoint หมวด *Optimize* ไม่ได้เป็น `DIRECT` แปลว่ายังวิ่งผ่าน proxy

ดูรายงานตัวอย่างฉบับเต็มได้ที่ [`samples/sample-report.html`](../samples/sample-report.html) (ดาวน์โหลดแล้วเปิดใน browser)

### ตัวอย่าง Findings ที่ระบบตรวจ

| พบ | แนะนำ |
|---|---|
| Optimize endpoint วิ่งผ่าน proxy | ให้ bypass proxy / SSL inspection ตามหลักการ network connectivity ของ Microsoft |
| VPN ทำงานอยู่ | ตรวจ split tunnel สำหรับ Optimize endpoint |
| DNS ช้า | ใช้ resolver ที่อยู่ใกล้ผู้ใช้ (มีผลต่อการเลือก front door) |
| UDP 3478 ไม่ตอบ | เปิด UDP 3478-3481 ไปยังช่วง IP ของ Teams media |
| แอปเปิดช้ากว่า safe mode มาก | ไล่ปิด add-in ที่โหลดตอนเปิด (แสดงรายชื่อ) |
| OST ≥ 20 GB / ≥ 50 GB | ลดช่วง "Mail to keep offline" หรือ archive |
| CPU สูง, RAM เหลือน้อย, ดิสก์เต็ม, Wi-Fi อ่อน, ไม่ได้รีสตาร์ทนาน | แก้ที่เครื่องก่อนสรุปว่าเป็นปัญหาเครือข่าย |
| Microsoft รายงาน incident | ปัญหาอาจอยู่ฝั่ง Microsoft ดู issue ก่อนแก้ฝั่ง client |
| ช้ากว่าค่าปกติของเครื่องเกิน 2 เท่า | มีบางอย่างเปลี่ยน (เครือข่าย, VPN, proxy, สถานที่) |
| Graph หลัง sign in ช้า แต่ endpoint สาธารณะเร็ว | ปัญหาน่าจะอยู่ฝั่ง service/tenant |

## Alert ผ่าน Teams และอีเมล

### Teams (Workflows webhook)

1. ใน Teams ไปที่ channel ที่ต้องการ > **...** > **Workflows**
2. เลือก template **"Send webhook alerts to a channel"** (หรือ "Post to a channel when a webhook request is received")
3. ตั้งชื่อ เลือก team/channel แล้วคัดลอก **URL** ที่ได้
4. รันพร้อม URL:
   ```powershell
   .\Test-M365Latency.ps1 -NoGui -TeamsWebhookUrl 'https://...' -AlertLevel CRIT
   ```

สคริปต์ส่ง Adaptive Card ที่มีรายการเทสที่มีปัญหาและ Findings 5 ข้อแรก

### อีเมล

```powershell
.\Test-M365Latency.ps1 -NoGui -SignIn -AlertEmail 'it-support@contoso.com'
```

ส่งผ่าน Graph `sendMail` ในนามผู้ใช้ที่ sign in (ขอ scope `Mail.Send` เพิ่ม) และแนบรายงาน HTML ถ้าไฟล์เล็กกว่า 3 MB

`-AlertLevel CRIT` (ค่าเริ่มต้น) ส่งเมื่อมี CRIT/DOWN ส่วน `-AlertLevel WARN` ส่งเมื่อมีตั้งแต่ WARN ขึ้นไป

## Support bundle

ไฟล์ `M365-SupportBundle-<COMPUTER>-<เวลา>.zip` ประกอบด้วย:

- รายงาน HTML
- `results.json` และ `findings.json`
- `office-client.json`, `machine.json`, `network.json` และ `service-health.json`
- `traceroute.json`
- `ipconfig-all.txt` และ `winhttp-proxy.txt`
- `history.csv`

**ข้อมูลส่วนตัว**: ไฟล์มีชื่อเครื่อง, ชื่อผู้ใช้, IP, ค่า proxy, ชื่อ add-in และชื่อไฟล์ OST (อีเมลผู้ใช้) **ไม่มี** เนื้อหาอีเมล ไฟล์ หรือ access token ตรวจก่อนส่งออกนอกองค์กร

## Deploy ผ่าน Intune และ Log Analytics

`Intune-Detect-M365Latency.ps1` เป็นเวอร์ชันเบา (เฉพาะ Network + proxy/VPN) สำหรับดูภาพรวมหลายเครื่อง

![การ deploy ผ่าน Intune](images/diagram-intune.png)

### ตั้งค่าใน Intune

1. แก้ค่าที่หัวสคริปต์: `$TenantName`, เกณฑ์ และ `$LogAnalytics` (ถ้าใช้)
2. Intune admin center > **Devices** > **Scripts and remediations** > **Create**
3. **Detection script file**: `Intune-Detect-M365Latency.ps1` ไม่ต้องใส่ Remediation script
4. **Run this script using the logged-on credentials**: **Yes** (เพื่อใช้ proxy ของผู้ใช้)
5. **Run script in 64-bit PowerShell**: **Yes**
6. Assign ไปยังกลุ่มอุปกรณ์ และตั้ง schedule เช่น ทุก 1 หรือ 4 ชั่วโมง
7. ดูผลที่ **Device status** คอลัมน์ **Pre-remediation detection output** จะเป็น JSON บรรทัดเดียว เช่น
   ```json
   {"worst":"WARN","vpn":true,"la":"sent","r":["Exchange Online=WARN:412.3@proxy","Microsoft Teams=OK:120.5"]}
   ```
   เครื่องที่มี CRIT/DOWN จะขึ้นสถานะ **With issues** (exit code 1)

### ส่งเข้า Log Analytics (ไม่บังคับ)

1. สร้าง custom table (DCR-based) ชื่อ `M365Latency_CL` ใน Log Analytics workspace คอลัมน์:
   `TimeGenerated` (datetime), `Computer` (string), `UserName` (string), `Service` (string), `Host` (string),
   `AvgMs` (real), `Failures` (int), `Status` (string), `Proxy` (string), `Vpn` (boolean)
2. สร้าง **Data Collection Endpoint** และ **Data Collection Rule** ที่มี stream `Custom-M365Latency_CL`
3. สร้าง **App registration** พร้อม client secret แล้วให้ role **Monitoring Metrics Publisher** บน DCR
4. ใส่ค่า `TenantId`, `AppId`, `AppSecret`, `DceUri`, `DcrImmutableId` และตั้ง `Enabled = $true`

> **ความปลอดภัย**: client secret จะอ่านได้บนทุกเครื่องที่รันสคริปต์ ให้ app นี้มีเพียง role บน DCR เดียว และหมุนเวียน secret สม่ำเสมอ

ตัวอย่าง KQL:

```kusto
M365Latency_CL
| where TimeGenerated > ago(24h)
| summarize AvgMs = avg(AvgMs), Bad = countif(Status in ('CRIT','DOWN')) by Service, bin(TimeGenerated, 1h)
| render timechart
```

## พารามิเตอร์ทั้งหมด

| พารามิเตอร์ | ค่าเริ่มต้น | คำอธิบาย |
|---|---|---|
| `-TenantName` | (ว่าง) | ชื่อสั้นของ tenant สำหรับ SharePoint/OneDrive |
| `-Samples` | 3 | จำนวนครั้งต่อเทส (1-20) OneDrive ใช้ไม่เกิน 3 และ new Teams ใช้ 1 เสมอ |
| `-TimeoutSec` | 10 | timeout ต่อขั้นตอนเครือข่าย |
| `-WarnMs` / `-CritMs` | 300 / 800 | เกณฑ์ Network |
| `-PerfWarnMs` / `-PerfCritMs` | 1000 / 3000 | เกณฑ์ Service |
| `-AppWarnMs` / `-AppCritMs` | 3000 / 8000 | เกณฑ์เปิดแอป |
| `-AppTimeoutSec` | 60 | รอหน้าต่างแอปสูงสุด |
| `-TransferSizeMB` | 4 | ขนาดไฟล์ทดสอบ OneDrive (1-50) |
| `-MinMbpsWarn` / `-MinMbpsCrit` | 5 / 1 | เกณฑ์ throughput OneDrive |
| `-OutputPath` | `Documents\M365LatencyReports` | โฟลเดอร์ผลลัพธ์ |
| `-NoGui` | - | โหมด headless |
| `-SignIn` | - | sign in ในโหมด headless |
| `-UseDeviceCode` | - | sign in แบบ device code |
| `-Include` | - | ชื่อเทส (รองรับ wildcard) |
| `-ListTests` | - | แสดงชื่อเทสแล้วจบ |
| `-CompareSafeMode` | - | เทียบเวลาเปิดแอปกับ `/safe` |
| `-TraceSlow` | - | traceroute endpoint ที่ช้า |
| `-SupportBundle` | - | สร้าง zip (headless) |
| `-TeamsWebhookUrl` | - | URL ของ Teams Workflows webhook |
| `-AlertEmail` | - | อีเมลผู้รับ (คั่นด้วย `;` หรือ `,`) |
| `-AlertLevel` | CRIT | `CRIT` หรือ `WARN` |

## การทดสอบก่อนใช้งานจริง

ทดสอบบนเครื่องทดสอบตามลำดับนี้ แล้วเก็บผลหรือ support bundle ไว้ตรวจ

```powershell
# 1) ตรวจว่าสคริปต์โหลดได้
.\Test-M365Latency.ps1 -ListTests

# 2) Network + Diagnostics (ไม่ sign in, ไม่เปิดแอป)
.\Test-M365Latency.ps1 -TenantName <tenant> -NoGui -Samples 2 -TraceSlow -SupportBundle

# 3) เทสหลัง sign in
.\Test-M365Latency.ps1 -TenantName <tenant> -NoGui -SignIn -Include '*signed-in*','Exchange*','OneDrive -*','Service health'

# 4) GUI: ติ๊กแอป Office หนึ่งตัว + Compare Office safe mode แล้วกด Run test
.\Test-M365Latency.ps1 -TenantName <tenant>

# 5) Intune script บนเครื่องโดยตรง ก่อน deploy
.\Intune-Detect-M365Latency.ps1; "exit code: $LASTEXITCODE"
```

ตรวจว่า:

- ไม่มีแถวที่ขึ้น `Test error:`
- แท็บ Findings แสดงผลถูกต้องตามสภาพเครือข่ายจริง
- แอป Office ถูกปิดหลังเทส
- โฟลเดอร์ `M365LatencyProbe` ใน OneDrive ไม่มีไฟล์ค้าง

## แก้ปัญหาที่พบบ่อย

| อาการ | สาเหตุ / วิธีแก้ |
|---|---|
| `cannot be loaded because running scripts is disabled` | ใช้ `-ExecutionPolicy Bypass` ตอนรัน หรือ `Unblock-File` |
| `Module Microsoft.Graph.Authentication is missing` | `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser` |
| Sign-in ขึ้น `AADSTS65001` / need admin approval | ให้ admin consent สำหรับ scope ที่ต้องใช้ |
| Service health เป็น SKIPPED (`403 Forbidden`) | บัญชีไม่มี role ที่อ่าน service health ได้ |
| Exchange read inbox เป็น SKIPPED (`MailboxNotEnabledForRESTAPI`) | ผู้ใช้ไม่มี mailbox บน Exchange Online |
| ทุก endpoint ขึ้น `direct TCP 443 blocked` | ปกติในเครือข่ายที่บังคับใช้ proxy ให้ดูค่า HTTPS (Avg) เป็นหลัก |
| Teams media ขึ้น WARN ทั้งที่โทรได้ปกติ | relay อาจไม่ตอบ STUN ที่ไม่ยืนยันตัวตน ให้ยืนยันด้วย Microsoft Teams Network Assessment Tool |
| แอปขึ้น SKIPPED "Already running" | ปิดแอป (new Teams ให้ Quit จาก tray) แล้วรันใหม่ |
| Outlook ใช้เวลานานผิดปกติ | อาจมีหน้าต่างเลือก profile หรือ sign-in ขึ้นก่อนหน้าต่างหลัก |
| Traceroute มี `*` ช่วงท้าย | Microsoft edge มักบล็อก ICMP ให้ดู hop ก่อนหน้าแทน |
| Network path ขึ้น `unknown (endpoint list not available)` | เครื่องเข้าถึง `endpoints.office.com` ไม่ได้ |

## ข้อจำกัด

- ตัวเลขสะท้อน **เส้นทางของเครื่องที่รัน** (ISP, VPN, proxy, DNS) ไม่ใช่ SLA ของ Microsoft
- เวลาเปิดแอปวัดถึงตอนหน้าต่างหลักที่มี title ขึ้น ไม่ได้วัดถึงตอนที่ข้อมูลโหลดครบ
- การทดสอบ UDP ใช้ STUN binding request แบบไม่ยืนยันตัวตน จึงไม่ใช่การทดสอบคุณภาพการโทรเต็มรูปแบบ
- อ่านเวลาโหลดของ add-in รายตัวไม่ได้ (Office เก็บเป็นข้อมูล binary ที่ไม่มีเอกสาร) จึงใช้การเทียบกับ safe mode แทน
- สคริปต์ Intune ไม่ได้ sign in จึงไม่มีเทสกลุ่ม Service และไม่เปิดแอป

---

Contribute by Mr.Abdulloh Etaeluengoh
