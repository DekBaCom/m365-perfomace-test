# M365 Performance Test

PowerShell tool สำหรับ Microsoft 365 Implementer ใช้หาสาเหตุเมื่อผู้ใช้แจ้งว่า "Office / Microsoft 365 ช้า"
วัดตั้งแต่เครือข่าย, บริการ M365 หลัง sign in, การเปิดแอป Office ไปจนถึงสภาพเครื่อง แล้วสรุปเป็นรายงาน HTML
พร้อม **Findings** ที่บอกว่าน่าจะช้าเพราะอะไรและควรแก้อย่างไร

🌐 **เว็บแอป: https://dekbacom.github.io/m365-perfomace-test/** (ดาวน์โหลดสคริปต์, ทดสอบ latency จาก browser, สร้างคำสั่ง, คู่มือ)

📘 **คู่มือฉบับเต็ม (มีรูปประกอบ): [docs/MANUAL.md](docs/MANUAL.md)**

![หน้าต่างหลัก (ภาพจำลองจากโค้ด)](docs/images/gui-results.png)

## ไฟล์ใน repository

| ไฟล์ | ใช้ทำอะไร |
|---|---|
| [`Test-M365Latency.ps1`](Test-M365Latency.ps1) | สคริปต์หลัก: GUI เลือกเทส, โหมด headless, รายงาน HTML, Findings, history, alert, support bundle |
| [`Intune-Detect-M365Latency.ps1`](Intune-Detect-M365Latency.ps1) | สคริปต์แบบเบาสำหรับ Intune Remediations ส่งเข้า Log Analytics ได้ |
| [`docs/MANUAL.md`](docs/MANUAL.md) | คู่มือการใช้งานภาษาไทย |
| [`samples/sample-report.html`](samples/sample-report.html) | ตัวอย่างรายงาน (ข้อมูลจำลอง) |
| [`index.html`](index.html), [`assets/`](assets) | เว็บแอปสำหรับ GitHub Pages (static ไม่มี backend) |

## ความสามารถหลัก

- **[Network]** DNS, TCP 443, HTTPS TTFB ผ่าน proxy ไปยัง endpoint หลักของ M365 และ Teams media ผ่าน UDP 3478
- **[Service]** วัดงานจริงหลัง sign in ผ่าน Microsoft Graph: inbox, SharePoint, Teams, OneDrive upload/download (Mbps) และ Service health
- **[App]** เวลาเปิด Outlook, Word, Excel, PowerPoint, OneNote และ new Teams เทียบกับ safe mode
- **[Diagnostics]** Office version/channel/add-in/OST, proxy/VPN/DNS/หมวด Optimize และสภาพเครื่อง
- Findings อัตโนมัติ, traceroute, baseline/trend, alert ผ่าน Teams และอีเมล, support bundle, deploy ผ่าน Intune

## เริ่มใช้งานเร็ว

```powershell
# ปลดบล็อกไฟล์ที่ดาวน์โหลดมา
Get-ChildItem . -Filter *.ps1 | Unblock-File

# เปิด GUI
powershell.exe -ExecutionPolicy Bypass -File .\Test-M365Latency.ps1 -TenantName contoso

# แบบ headless
.\Test-M365Latency.ps1 -TenantName contoso -NoGui -TraceSlow -SupportBundle
```

ต้องใช้ Windows PowerShell 5.1 หรือ PowerShell 7 บน Windows ถ้าจะใช้เทสกลุ่ม Service ให้ติดตั้ง `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`

## สถานะการทดสอบ

| ส่วน | สถานะ |
|---|---|
| Syntax, การวัด HTTPS ผ่าน proxy, background runspace, Findings, รายงาน, history, support bundle | ✅ ทดสอบบน PowerShell 7 (Linux) |
| GUI, การเปิดแอป Office, registry/CIM/netsh, Graph และ tenant จริง | ⚠️ **ยังไม่ได้ทดสอบบน Windows / tenant จริง** |

ให้ทดสอบบนเครื่องทดสอบก่อนใช้งานจริง ตามหัวข้อ [การทดสอบก่อนใช้งานจริง](docs/MANUAL.md#การทดสอบก่อนใช้งานจริง) ในคู่มือ

## เว็บแอป (GitHub Pages)

เว็บแอปเป็นไฟล์ static ทั้งหมด ไม่มี backend และไม่เก็บข้อมูลใดๆ

| หน้า | ทำอะไร |
|---|---|
| หน้าแรก | ภาพรวม, ปุ่มดาวน์โหลด, ตัวอย่างรายงาน |
| ทดสอบจาก browser | วัด latency โดยประมาณไปยัง endpoint ของ M365 จาก browser (ไม่ใช่การวัดละเอียดแบบสคริปต์) คัดลอกผลหรือดาวน์โหลด CSV ได้ |
| สร้างคำสั่ง | เลือกเทสและตัวเลือก แล้วได้คำสั่ง PowerShell และคำสั่ง Task Scheduler |
| คู่มือ | แสดง `docs/MANUAL.md` พร้อมสารบัญด้านข้าง |
| ดาวน์โหลด | ดาวน์โหลดสคริปต์แต่ละไฟล์หรือทั้งชุด (zip) |

**เปิดใช้งาน**: Settings > Pages > Build and deployment > Source: **Deploy from a branch** > Branch: **main** / **(root)** > Save

---

Contribute by Mr.Abdulloh Etaeluengoh
