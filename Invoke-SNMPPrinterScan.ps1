<#
.SYNOPSIS
    SNMP Printer Discovery - portable local web utility.

.DESCRIPTION
    Single-file, zero-install PowerShell tool that scans one or more subnets over
    SNMP v2c (with automatic SNMPv1 fallback) and reports devices (printers by
    default). For each device it collects
    IP, MAC, manufacturer, model, serial, name/location, page count and toner/supply
    levels, then flags whether the model appears on Microsoft's Universal Print Ready
    list (bundled offline).

    No modules and no admin rights required:
      * Web UI is served on a loopback TCP socket (no HTTP.sys URL reservation).
      * SNMP is spoken directly over UDP with hand-built BER packets.
      * Subnets are swept concurrently using runspaces.

.NOTES
    Version : 1.0.1
    License : MIT
    Runs on Windows PowerShell 5.1 (built into Windows 10 / Server 2016+) and
    PowerShell 7+. Just copy this one .ps1 to any machine and run it.
    Use only on networks you own or are authorized to assess.

.PARAMETER Port
    Loopback TCP port for the web UI. Default 8080 (auto-increments if busy).

.PARAMETER NoBrowser
    Do not auto-open the default browser.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Invoke-SNMPPrinterScan.ps1
#>
[CmdletBinding()]
param(
    [int]$Port = 8080,
    [switch]$NoBrowser
)

$ErrorActionPreference = 'Stop'

# ============================================================================
#  Universal Print Ready model list (bundled offline). Format: Brand|Model
#  Source: learn.microsoft.com/universal-print/fundamentals/universal-print-printer-list
# ============================================================================
$UpRaw = @'
Brother|DCP-B7650DW
Brother|DCP-L3520CDWE
Brother|DCP-L3555CDW
Brother|DCP-L3560CDW
Brother|DCP-L5500DN
Brother|DCP-L5502DN
Brother|DCP-L5510DN
Brother|DCP-L5510DW
Brother|DCP-L5512DN
Brother|DCP-L5512DW
Brother|DCP-L5600DN
Brother|DCP-L5602DN
Brother|DCP-L5610DN
Brother|DCP-L5650DN
Brother|DCP-L5652DN
Brother|DCP-L5660DN
Brother|DCP-L5662DN
Brother|DCP-L6600DW
Brother|DCP-L8410CDW
Brother|DCP-L8630CDW
Brother|HL-EX415DW
Brother|HL-EX470W
Brother|HL-L3280CDW
Brother|HL-L3295CDW
Brother|HL-L5210DN
Brother|HL-L5210DW
Brother|HL-L5210DWT
Brother|HL-L5212DN
Brother|HL-L5212DW
Brother|HL-L5215DN
Brother|HL-L5215DW
Brother|HL-L6210DW
Brother|HL-L6210DWT
Brother|HL-L6217DW
Brother|HL-L6310DW
Brother|HL-L6410DN
Brother|HL-L6412DW
Brother|HL-L6415DN
Brother|HL-L6415DW
Brother|HL-L6415DWT
Brother|HL-L8230CDW
Brother|HL-L8240CDW
Brother|HL-L8245CDW
Brother|HL-L8260CDN
Brother|HL-L8260CDW
Brother|HL-L8360CDW
Brother|HL-L8360CDWT
Brother|HL-L8430CDW
Brother|HL-L8430CDWT
Brother|HL-L8570CDW
Brother|HL-L9310CDW
Brother|HL-L9410CDN
Brother|HL-L9430CDN
Brother|HL-L9470CDN
Brother|MFC-EX570
Brother|MFC-EX575
Brother|MFC-EX670
Brother|MFC-EX670W
Brother|MFC-EX910
Brother|MFC-EX915DW
Brother|MFC-J3660DW
Brother|MFC-J3960DW
Brother|MFC-J6560DW
Brother|MFC-J6760DW
Brother|MFC-J6960DW
Brother|MFC-J6975DW
Brother|MFC-J6977DW
Brother|MFC-J7110CDW
Brother|MFC-J7210CDW
Brother|MFC-J7310CDW
Brother|MFC-J7510CDW
Brother|MFC-J7610CDW
Brother|MFC-L2920DW
Brother|MFC-L2922DW
Brother|MFC-L2960DW
Brother|MFC-L2980DW
Brother|MFC-L3720CDW
Brother|MFC-L3740CDW
Brother|MFC-L3740CDWE
Brother|MFC-L3755CDW
Brother|MFC-L3760CDW
Brother|MFC-L3765CDW
Brother|MFC-L3780CDW
Brother|MFC-L5700DN
Brother|MFC-L5700DW
Brother|MFC-L5702DW
Brother|MFC-L5705DW
Brother|MFC-L5710DN
Brother|MFC-L5710DW
Brother|MFC-L5715DN
Brother|MFC-L5715DW
Brother|MFC-L5717DW
Brother|MFC-L5750DW
Brother|MFC-L5755DW
Brother|MFC-L5800DW
Brother|MFC-L5802DW
Brother|MFC-L5850DW
Brother|MFC-L5900DW
Brother|MFC-L5902DW
Brother|MFC-L5912DW
Brother|MFC-L5915DW
Brother|MFC-L6700DW
Brother|MFC-L6702DW
Brother|MFC-L6710DW
Brother|MFC-L6720DW
Brother|MFC-L6750DW
Brother|MFC-L6800DW
Brother|MFC-L6810DW
Brother|MFC-L6820DW
Brother|MFC-L6900DW
Brother|MFC-L6900DWG
Brother|MFC-L6900DWX
Brother|MFC-L6902DW
Brother|MFC-L6910DN
Brother|MFC-L6912DW
Brother|MFC-L6915DN
Brother|MFC-L6915DW
Brother|MFC-L6950DW
Brother|MFC-L6970DW
Brother|MFC-L8340CDW
Brother|MFC-L8390CDW
Brother|MFC-L8395CDW
Brother|MFC-L8610CDW
Brother|MFC-L8690CDW
Brother|MFC-L8730CDW
Brother|MFC-L8735CDW
Brother|MFC-L8895CDW
Brother|MFC-L8900CDW
Brother|MFC-L8905CDW
Brother|MFC-L8930CDW
Brother|MFC-L8970CDW
Brother|MFC-L9570CDW
Brother|MFC-L9577CDW
Brother|MFC-L9610CDN
Brother|MFC-L9630CDN
Brother|MFC-L9635CDN
Brother|MFC-L9670CDN
Canon|1440P
Canon|1440Pr
Canon|1440i
Canon|1440iF
Canon|1861P
Canon|1871P
Canon|C1333I
Canon|C1333IF
Canon|C1333P
Canon|C1533P
Canon|C1533P II
Canon|C1533i
Canon|C1533iF
Canon|C1533iF II
Canon|C1538P
Canon|C1538PII
Canon|C1538iF
Canon|C1538iF II
Canon|C1946P
Canon|LBP121
Canon|LBP121dn
Canon|LBP122
Canon|LBP122dw
Canon|LBP1333C
Canon|LBP1440
Canon|LBP1538C
Canon|LBP1538CII
Canon|LBP171
Canon|LBP171dn
Canon|LBP172
Canon|LBP172dw
Canon|LBP1861
Canon|LBP1871
Canon|LBP241
Canon|LBP242dn
Canon|LBP243dw
Canon|LBP244
Canon|LBP245dn
Canon|LBP246dw
Canon|LBP247dw
Canon|LBP248x
Canon|LBP361dw
Canon|LBP361i
Canon|LBP361x
Canon|LBP362dw
Canon|LBP362i
Canon|LBP411
Canon|LBP451
Canon|LBP451e
Canon|LBP452
Canon|LBP453i
Canon|LBP456w
Canon|LBP457w
Canon|LBP458x
Canon|LBP671C
Canon|LBP672C
Canon|LBP673Cdn
Canon|LBP673Cdw
Canon|LBP674C
Canon|LBP674Cdw
Canon|LBP674Cx
Canon|LBP720Cx
Canon|LBP722Cdw
Canon|LBP722Ci
Canon|LBP722Cx
Canon|LBP730Cx
Canon|LBP732Cdw
Canon|LBP732Ci
Canon|LBP732Cx
Canon|LBP861C
Canon|LBP862Ci
Canon|LBP863Ci
Canon|LBP863Cx
Canon|MF1333C
Canon|MF1440
Canon|MF1538C
Canon|MF1538C II
Canon|MF262dw II
Canon|MF264dw II
Canon|MF265dw II
Canon|MF266dn II
Canon|MF267dw II
Canon|MF269dw II
Canon|MF269dw VP II
Canon|MF271dn
Canon|MF272dw
Canon|MF273dw
Canon|MF274dn
Canon|MF275dw
Canon|MF284dw
Canon|MF286dn
Canon|MF287dw
Canon|MF288dw
Canon|MF289dw
Canon|MF461dw
Canon|MF462dw
Canon|MF463dw
Canon|MF465dw
Canon|MF467dw
Canon|MF469X
Canon|MF469dw
Canon|MF751Cdw
Canon|MF752Cdw
Canon|MF753Cdw
Canon|MF754Cdw
Canon|MF755Cdw
Canon|MF756Cx
Canon|MF830Cx
Canon|MF832Cdw
Canon|MF832Cx
Canon|MF842Cdw
Canon|MF842Cx
Canon|R753KG
Canon|R763KG
Canon|R773KG
Canon|R793KG
Canon|imageFORCE 520
Canon|imageFORCE 520F
Canon|imageFORCE 520FZ
Canon|imageFORCE 520Z
Canon|imageFORCE 610
Canon|imageFORCE 610F
Canon|imageFORCE 610FZ
Canon|imageFORCE 610Z
Canon|imageFORCE 6155
Canon|imageFORCE 6160
Canon|imageFORCE 6170
Canon|imageFORCE 61955KG
Canon|imageFORCE 61960KG
Canon|imageFORCE 61970KG
Canon|imageFORCE 710
Canon|imageFORCE 710F
Canon|imageFORCE 710FZ
Canon|imageFORCE 710Z
Canon|imageFORCE 8105
Canon|imageFORCE 8105P
Canon|imageFORCE 8186
Canon|imageFORCE 8186P
Canon|imageFORCE 8195
Canon|imageFORCE 8195P
Canon|imageFORCE C331
Canon|imageFORCE C331F
Canon|imageFORCE C331FZ
Canon|imageFORCE C331Z
Canon|imageFORCE C431
Canon|imageFORCE C431F
Canon|imageFORCE C431FZ
Canon|imageFORCE C431Z
Canon|imageFORCE C5140
Canon|imageFORCE C5150
Canon|imageFORCE C5160
Canon|imageFORCE C5170
Canon|imageFORCE C51940KG
Canon|imageFORCE C51950KG
Canon|imageFORCE C51960KG
Canon|imageFORCE C51970KG
Canon|imageFORCE C521
Canon|imageFORCE C521F
Canon|imageFORCE C521FZ
Canon|imageFORCE C521Z
Canon|imageFORCE C611
Canon|imageFORCE C611F
Canon|imageFORCE C611FZ
Canon|imageFORCE C611Z
Canon|imageFORCE C7165
Canon|imageFORCE C71965KG
Canon|imagePRESS C165
Canon|imagePRESS C170
Canon|imagePRESS C1970KG
Canon|imagePRESS C265
Canon|imagePRESS C270
Canon|imagePRESS C2970KG
Canon|imagePRESS Lite C165
Canon|imagePRESS Lite C170
Canon|imagePRESS Lite C265
Canon|imagePRESS Lite C270
Canon|imageRUNNER 2224
Canon|imageRUNNER 2224 II
Canon|imageRUNNER 2224F II
Canon|imageRUNNER 2224L II
Canon|imageRUNNER 2224N II
Canon|imageRUNNER 2224iF II
Canon|imageRUNNER 2425 II
Canon|imageRUNNER 2425i II
Canon|imageRUNNER 2725
Canon|imageRUNNER 2730
Canon|imageRUNNER 2735
Canon|imageRUNNER 2745
Canon|imageRUNNER 2925
Canon|imageRUNNER 2930
Canon|imageRUNNER 2935
Canon|imageRUNNER 2945
Canon|imageRUNNER 29925KG
Canon|imageRUNNER 29930KG
Canon|imageRUNNER 29935KG
Canon|imageRUNNER 29945KG
Canon|imageRUNNER ADVANCE 4525
Canon|imageRUNNER ADVANCE 4525 III
Canon|imageRUNNER ADVANCE 4535
Canon|imageRUNNER ADVANCE 4535 III
Canon|imageRUNNER ADVANCE 4545
Canon|imageRUNNER ADVANCE 4545 III
Canon|imageRUNNER ADVANCE 4551
Canon|imageRUNNER ADVANCE 4551 III
Canon|imageRUNNER ADVANCE 45925KG
Canon|imageRUNNER ADVANCE 45935KG
Canon|imageRUNNER ADVANCE 45945KG
Canon|imageRUNNER ADVANCE 45951KG
Canon|imageRUNNER ADVANCE 525
Canon|imageRUNNER ADVANCE 525 III
Canon|imageRUNNER ADVANCE 615
Canon|imageRUNNER ADVANCE 615 III
Canon|imageRUNNER ADVANCE 6555
Canon|imageRUNNER ADVANCE 6555 III
Canon|imageRUNNER ADVANCE 6560
Canon|imageRUNNER ADVANCE 6560 III
Canon|imageRUNNER ADVANCE 6565
Canon|imageRUNNER ADVANCE 6565 III
Canon|imageRUNNER ADVANCE 6575
Canon|imageRUNNER ADVANCE 6575 III
Canon|imageRUNNER ADVANCE 715
Canon|imageRUNNER ADVANCE 715 III
Canon|imageRUNNER ADVANCE 8505
Canon|imageRUNNER ADVANCE 8505 III
Canon|imageRUNNER ADVANCE 8505B
Canon|imageRUNNER ADVANCE 8505B III
Canon|imageRUNNER ADVANCE 8585
Canon|imageRUNNER ADVANCE 8585 III
Canon|imageRUNNER ADVANCE 8585B
Canon|imageRUNNER ADVANCE 8585B III
Canon|imageRUNNER ADVANCE 8595
Canon|imageRUNNER ADVANCE 8595 III
Canon|imageRUNNER ADVANCE 8595B
Canon|imageRUNNER ADVANCE 8595B III
Canon|imageRUNNER ADVANCE C255
Canon|imageRUNNER ADVANCE C256
Canon|imageRUNNER ADVANCE C256 III
Canon|imageRUNNER ADVANCE C3520
Canon|imageRUNNER ADVANCE C3520 III
Canon|imageRUNNER ADVANCE C3525
Canon|imageRUNNER ADVANCE C3525 III
Canon|imageRUNNER ADVANCE C3530
Canon|imageRUNNER ADVANCE C3530 III
Canon|imageRUNNER ADVANCE C355
Canon|imageRUNNER ADVANCE C356
Canon|imageRUNNER ADVANCE C356 III
Canon|imageRUNNER ADVANCE C35920
Canon|imageRUNNER ADVANCE C35920KG
Canon|imageRUNNER ADVANCE C35925
Canon|imageRUNNER ADVANCE C35925KG
Canon|imageRUNNER ADVANCE C35930KG
Canon|imageRUNNER ADVANCE C475 III
Canon|imageRUNNER ADVANCE C5535
Canon|imageRUNNER ADVANCE C5535 III
Canon|imageRUNNER ADVANCE C5540
Canon|imageRUNNER ADVANCE C5540 III
Canon|imageRUNNER ADVANCE C5550
Canon|imageRUNNER ADVANCE C5550 III
Canon|imageRUNNER ADVANCE C5560
Canon|imageRUNNER ADVANCE C5560 III
Canon|imageRUNNER ADVANCE C55935KG
Canon|imageRUNNER ADVANCE C55940KG
Canon|imageRUNNER ADVANCE C55950KG
Canon|imageRUNNER ADVANCE C55960KG
Canon|imageRUNNER ADVANCE C7565
Canon|imageRUNNER ADVANCE C7565 III
Canon|imageRUNNER ADVANCE C7570
Canon|imageRUNNER ADVANCE C7570 III
Canon|imageRUNNER ADVANCE C7580
Canon|imageRUNNER ADVANCE C7580 III
Canon|imageRUNNER ADVANCE DX 4725
Canon|imageRUNNER ADVANCE DX 4735
Canon|imageRUNNER ADVANCE DX 4745
Canon|imageRUNNER ADVANCE DX 4751
Canon|imageRUNNER ADVANCE DX 47925KG
Canon|imageRUNNER ADVANCE DX 47935KG
Canon|imageRUNNER ADVANCE DX 47945KG
Canon|imageRUNNER ADVANCE DX 47951KG
Canon|imageRUNNER ADVANCE DX 4825
Canon|imageRUNNER ADVANCE DX 4835
Canon|imageRUNNER ADVANCE DX 4845
Canon|imageRUNNER ADVANCE DX 48925KG
Canon|imageRUNNER ADVANCE DX 48935KG
Canon|imageRUNNER ADVANCE DX 48945KG
Canon|imageRUNNER ADVANCE DX 4925
Canon|imageRUNNER ADVANCE DX 4935
Canon|imageRUNNER ADVANCE DX 4945
Canon|imageRUNNER ADVANCE DX 49925KG
Canon|imageRUNNER ADVANCE DX 49935KG
Canon|imageRUNNER ADVANCE DX 49945KG
Canon|imageRUNNER ADVANCE DX 527
Canon|imageRUNNER ADVANCE DX 529
Canon|imageRUNNER ADVANCE DX 6000
Canon|imageRUNNER ADVANCE DX 617
Canon|imageRUNNER ADVANCE DX 619
Canon|imageRUNNER ADVANCE DX 6755
Canon|imageRUNNER ADVANCE DX 6765
Canon|imageRUNNER ADVANCE DX 6780
Canon|imageRUNNER ADVANCE DX 6855
Canon|imageRUNNER ADVANCE DX 6860
Canon|imageRUNNER ADVANCE DX 6870
Canon|imageRUNNER ADVANCE DX 6980
Canon|imageRUNNER ADVANCE DX 717
Canon|imageRUNNER ADVANCE DX 719
Canon|imageRUNNER ADVANCE DX 8705
Canon|imageRUNNER ADVANCE DX 8705B
Canon|imageRUNNER ADVANCE DX 8786
Canon|imageRUNNER ADVANCE DX 8786B
Canon|imageRUNNER ADVANCE DX 8795
Canon|imageRUNNER ADVANCE DX 8795B
Canon|imageRUNNER ADVANCE DX 8905
Canon|imageRUNNER ADVANCE DX 8986
Canon|imageRUNNER ADVANCE DX 8995
Canon|imageRUNNER ADVANCE DX C257
Canon|imageRUNNER ADVANCE DX C259
Canon|imageRUNNER ADVANCE DX C357
Canon|imageRUNNER ADVANCE DX C359
Canon|imageRUNNER ADVANCE DX C3720
Canon|imageRUNNER ADVANCE DX C3725
Canon|imageRUNNER ADVANCE DX C3730
Canon|imageRUNNER ADVANCE DX C37920KG
Canon|imageRUNNER ADVANCE DX C37925KG
Canon|imageRUNNER ADVANCE DX C37930KG
Canon|imageRUNNER ADVANCE DX C3822
Canon|imageRUNNER ADVANCE DX C3826
Canon|imageRUNNER ADVANCE DX C3830
Canon|imageRUNNER ADVANCE DX C3835
Canon|imageRUNNER ADVANCE DX C38922KG
Canon|imageRUNNER ADVANCE DX C38926KG
Canon|imageRUNNER ADVANCE DX C38930KG
Canon|imageRUNNER ADVANCE DX C38935KG
Canon|imageRUNNER ADVANCE DX C3922
Canon|imageRUNNER ADVANCE DX C3926
Canon|imageRUNNER ADVANCE DX C3930
Canon|imageRUNNER ADVANCE DX C3935
Canon|imageRUNNER ADVANCE DX C39922KG
Canon|imageRUNNER ADVANCE DX C39926KG
Canon|imageRUNNER ADVANCE DX C39930KG
Canon|imageRUNNER ADVANCE DX C39935KG
Canon|imageRUNNER ADVANCE DX C477
Canon|imageRUNNER ADVANCE DX C478
Canon|imageRUNNER ADVANCE DX C568
Canon|imageRUNNER ADVANCE DX C5735
Canon|imageRUNNER ADVANCE DX C5740
Canon|imageRUNNER ADVANCE DX C5750
Canon|imageRUNNER ADVANCE DX C5760
Canon|imageRUNNER ADVANCE DX C57935KG
Canon|imageRUNNER ADVANCE DX C57940KG
Canon|imageRUNNER ADVANCE DX C57950KG
Canon|imageRUNNER ADVANCE DX C57960KG
Canon|imageRUNNER ADVANCE DX C5840
Canon|imageRUNNER ADVANCE DX C5850
Canon|imageRUNNER ADVANCE DX C5860
Canon|imageRUNNER ADVANCE DX C5870
Canon|imageRUNNER ADVANCE DX C58940KG
Canon|imageRUNNER ADVANCE DX C58950KG
Canon|imageRUNNER ADVANCE DX C58960KG
Canon|imageRUNNER ADVANCE DX C58970KG
Canon|imageRUNNER ADVANCE DX C7765
Canon|imageRUNNER ADVANCE DX C7770
Canon|imageRUNNER ADVANCE DX C7780
Canon|imageRUNNER C3222
Canon|imageRUNNER C3226
Canon|imageRUNNER C32922KG
Canon|imageRUNNER C3322
Canon|imageRUNNER C3322L
Canon|imageRUNNER C3326
Canon|imageRUNNER C3330L
Canon|imageRUNNER C33922KG
Epson|AM-C400
Epson|AM-C4000
Epson|AM-C5000
Epson|AM-C550
Epson|AM-C6000
Epson|EM-C7100
Epson|EM-C800
Epson|EM-C8100
Epson|EM-C8101
Epson|EP-C7000
Epson|EP-C800
Epson|LM-C400
Epson|LM-C4000
Epson|LM-C5000
Epson|LM-C6000
Epson|LX-10050KF
Epson|LX-10050MF
Epson|LX-6050MF
Epson|LX-7550MF
Epson|PX-M382F
Epson|PX-M7080FX
Epson|PX-M7090FX
Epson|PX-M7120F
Epson|PX-M7120FP
Epson|PX-M8000FX
Epson|PX-M8010FX
Epson|PX-M887F
Epson|PX-M890FX
Epson|PX-S382
Epson|PX-S383L
Epson|PX-S7090X
Epson|PX-S7120
Epson|PX-S7120P
Epson|PX-S8010X
Epson|PX-S887
Epson|PX-S890X
Epson|WF-C20600
Epson|WF-C20750
Epson|WF-C21000
Epson|WF-C5310
Epson|WF-C5390
Epson|WF-C5810
Epson|WF-C5890
Epson|WF-C5891
Epson|WF-C878R
Epson|WF-C879R
Epson|WF-M5399
Epson|WF-M5899
Fujifilm|Apeos 1860
Fujifilm|Apeos 2560
Fujifilm|Apeos 3060
Fujifilm|Apeos 3560
Fujifilm|Apeos 3570
Fujifilm|Apeos 4570
Fujifilm|Apeos 4830
Fujifilm|Apeos 5330
Fujifilm|Apeos 5570
Fujifilm|Apeos 5580
Fujifilm|Apeos 6340
Fujifilm|Apeos 6580
Fujifilm|Apeos 7580
Fujifilm|Apeos C2060
Fujifilm|Apeos C2061
Fujifilm|Apeos C2360
Fujifilm|Apeos C2560
Fujifilm|Apeos C2561
Fujifilm|Apeos C2567
Fujifilm|Apeos C2570
Fujifilm|Apeos C2571
Fujifilm|Apeos C3060
Fujifilm|Apeos C3061
Fujifilm|Apeos C3067
Fujifilm|Apeos C3070
Fujifilm|Apeos C3071
Fujifilm|Apeos C3530
Fujifilm|Apeos C3567
Fujifilm|Apeos C3570
Fujifilm|Apeos C3571
Fujifilm|Apeos C4030
Fujifilm|Apeos C4570
Fujifilm|Apeos C4571
Fujifilm|Apeos C5240
Fujifilm|Apeos C5570
Fujifilm|Apeos C5571
Fujifilm|Apeos C6570
Fujifilm|Apeos C6571
Fujifilm|Apeos C6580
Fujifilm|Apeos C7070
Fujifilm|Apeos C7071
Fujifilm|Apeos C7580
Fujifilm|Apeos C8180
Fujifilm|ApeosPrint 3360 S
Fujifilm|ApeosPrint 3960 S
Fujifilm|ApeosPrint 4560 S
Fujifilm|ApeosPrint 4830
Fujifilm|ApeosPrint 5330
Fujifilm|ApeosPrint 6340
Fujifilm|ApeosPrint C3530
Fujifilm|ApeosPrint C3560 S
Fujifilm|ApeosPrint C4030
Fujifilm|ApeosPrint C4570
Fujifilm|ApeosPrint C5240
Fujifilm|ApeosPrint C5570
Fujifilm|Revoria Press E1100
Fujifilm|Revoria Press E1110
Fujifilm|Revoria Press E1125
Fujifilm|Revoria Press E1136
HP|Color LaserJet Enterprise 5700dn
HP|Color LaserJet Enterprise 6700dn
HP|Color LaserJet Enterprise 6701dn
HP|Color LaserJet Enterprise Flow MFP 5800zf
HP|Color LaserJet Enterprise Flow MFP 6800zf
HP|Color LaserJet Enterprise Flow MFP 6800zfsw
HP|Color LaserJet Enterprise Flow MFP 6800zfw+
HP|Color LaserJet Enterprise Flow MFP 6801zfsw
HP|Color LaserJet Enterprise Flow MFP 6801zfw+
HP|Color LaserJet Enterprise Flow MFP M577c
HP|Color LaserJet Enterprise Flow MFP M577z
HP|Color LaserJet Enterprise Flow MFP M578c
HP|Color LaserJet Enterprise Flow MFP M578z
HP|Color LaserJet Enterprise Flow MFP M681f
HP|Color LaserJet Enterprise Flow MFP M681z
HP|Color LaserJet Enterprise Flow MFP M682z
HP|Color LaserJet Enterprise Flow MFP M776z
HP|Color LaserJet Enterprise Flow MFP M776zs
HP|Color LaserJet Enterprise Flow MFP X57945z
HP|Color LaserJet Enterprise Flow MFP X57945zs
HP|Color LaserJet Enterprise Flow MFP X58045z
HP|Color LaserJet Enterprise Flow MFP X58045zs
HP|Color LaserJet Enterprise Flow MFP X67755z
HP|Color LaserJet Enterprise Flow MFP X67755zs
HP|Color LaserJet Enterprise Flow MFP X67765z+
HP|Color LaserJet Enterprise Flow MFP X67765zs
HP|Color LaserJet Enterprise Flow MFP X677z
HP|Color LaserJet Enterprise Flow MFP X677z+
HP|Color LaserJet Enterprise Flow MFP X677zs
HP|Color LaserJet Enterprise M455dn
HP|Color LaserJet Enterprise M552dn
HP|Color LaserJet Enterprise M553dh
HP|Color LaserJet Enterprise M553dn
HP|Color LaserJet Enterprise M553dnm
HP|Color LaserJet Enterprise M553n
HP|Color LaserJet Enterprise M553x
HP|Color LaserJet Enterprise M553xm
HP|Color LaserJet Enterprise M554dn
HP|Color LaserJet Enterprise M555dn
HP|Color LaserJet Enterprise M555x
HP|Color LaserJet Enterprise M652dn
HP|Color LaserJet Enterprise M652n
HP|Color LaserJet Enterprise M653dh
HP|Color LaserJet Enterprise M653dn
HP|Color LaserJet Enterprise M653x
HP|Color LaserJet Enterprise M751dn
HP|Color LaserJet Enterprise M751n
HP|Color LaserJet Enterprise M856dn
HP|Color LaserJet Enterprise M856x
HP|Color LaserJet Enterprise MFP 5800dn
HP|Color LaserJet Enterprise MFP 5800f
HP|Color LaserJet Enterprise MFP 6800dn
HP|Color LaserJet Enterprise MFP M480f
HP|Color LaserJet Enterprise MFP M577dn
HP|Color LaserJet Enterprise MFP M577f
HP|Color LaserJet Enterprise MFP M578dn
HP|Color LaserJet Enterprise MFP M578f
HP|Color LaserJet Enterprise MFP M681dh
HP|Color LaserJet Enterprise MFP M681f
HP|Color LaserJet Enterprise MFP M776dn
HP|Color LaserJet Enterprise MFP X57945dn
HP|Color LaserJet Enterprise MFP X58045dn
HP|Color LaserJet Enterprise MFP X67755dn
HP|Color LaserJet Enterprise MFP X67765dn
HP|Color LaserJet Enterprise MFP X677dn
HP|Color LaserJet Enterprise MFP X677s
HP|Color LaserJet Enterprise X55745dn
HP|Color LaserJet Enterprise X65455dn
HP|Color LaserJet Enterprise X65465dn
HP|Color LaserJet Enterprise X654dn
HP|Color LaserJet MNGD FLOW MFP E77822Z
HP|Color LaserJet MNGD FLOW MFP E77825Z
HP|Color LaserJet MNGD FLOW MFP E77830Z
HP|Color LaserJet MNGD MFP E77822DN
HP|Color LaserJet MNGD MFP E77825DN
HP|Color LaserJet MNGD MFP E77830DN
HP|Color LaserJet Managed E45028dn
HP|Color LaserJet Managed E55040dn
HP|Color LaserJet Managed E55040dw
HP|Color LaserJet Managed E65050dn
HP|Color LaserJet Managed E65060dn
HP|Color LaserJet Managed E65150dn
HP|Color LaserJet Managed E65160dn
HP|Color LaserJet Managed E75245dn
HP|Color LaserJet Managed E85055dn
HP|Color LaserJet Managed Flow MFP E57540c
HP|Color LaserJet Managed Flow MFP E67560z
HP|Color LaserJet Managed Flow MFP E67660z
HP|Color LaserJet Managed Flow MFP E77822z
HP|Color LaserJet Managed Flow MFP E77825z
HP|Color LaserJet Managed Flow MFP E77830z
HP|Color LaserJet Managed Flow MFP E78625z
HP|Color LaserJet Managed Flow MFP E78630z
HP|Color LaserJet Managed Flow MFP E78635z
HP|Color LaserJet Managed Flow MFP E786z
HP|Color LaserJet Managed Flow MFP E87640z
HP|Color LaserJet Managed Flow MFP E87650z
HP|Color LaserJet Managed Flow MFP E87660z
HP|Color LaserJet Managed Flow MFP E87740z
HP|Color LaserJet Managed Flow MFP E87750z
HP|Color LaserJet Managed Flow MFP E87760z
HP|Color LaserJet Managed Flow MFP E87770z
HP|Color LaserJet Managed Flow MFP E877z
HP|Color LaserJet Managed Flow MFP M577cm
HP|Color LaserJet Managed MFP E47528f
HP|Color LaserJet Managed MFP E57540dn
HP|Color LaserJet Managed MFP E67550dh
HP|Color LaserJet Managed MFP E67650dh
HP|Color LaserJet Managed MFP E77422a
HP|Color LaserJet Managed MFP E77422dn
HP|Color LaserJet Managed MFP E77422dv
HP|Color LaserJet Managed MFP E77428dn
HP|Color LaserJet Managed MFP E77822dn
HP|Color LaserJet Managed MFP E77825dn
HP|Color LaserJet Managed MFP E77830dn
HP|Color LaserJet Managed MFP E78223dn
HP|Color LaserJet Managed MFP E78223dv
HP|Color LaserJet Managed MFP E78228dn
HP|Color LaserJet Managed MFP E78523dn
HP|Color LaserJet Managed MFP E78528dn
HP|Color LaserJet Managed MFP E785dn
HP|Color LaserJet Managed MFP E78625dn
HP|Color LaserJet Managed MFP E78630dn
HP|Color LaserJet Managed MFP E78635dn
HP|Color LaserJet Managed MFP E786dn
HP|Color LaserJet Managed MFP E87640dn
HP|Color LaserJet Managed MFP E87640du
HP|Color LaserJet Managed MFP E87650dn
HP|Color LaserJet Managed MFP E87650du
HP|Color LaserJet Managed MFP E87660dn
HP|Color LaserJet Managed MFP E87660du
HP|Color LaserJet Managed MFP E87740dn
HP|Color LaserJet Managed MFP E87750dn
HP|Color LaserJet Managed MFP E87760dn
HP|Color LaserJet Managed MFP E87770dn
HP|Color LaserJet Managed MFP E877dn
HP|Color LaserJet Managed MFP M577dmn
HP|Color LaserJet Pro M252dw
HP|Color LaserJet Pro M252n
HP|LaserJet Enterprise Flow MFP M527c
HP|LaserJet Enterprise Flow MFP M527z
HP|LaserJet Enterprise Flow MFP M528c
HP|LaserJet Enterprise Flow MFP M528z
HP|LaserJet Enterprise Flow MFP M631h
HP|LaserJet Enterprise Flow MFP M632z
HP|LaserJet Enterprise Flow MFP M633z
HP|LaserJet Enterprise Flow MFP M634h
HP|LaserJet Enterprise Flow MFP M635z
HP|LaserJet Enterprise Flow MFP M636z
HP|LaserJet Enterprise M406dn
HP|LaserJet Enterprise M407dn
HP|LaserJet Enterprise M506dh
HP|LaserJet Enterprise M506dn
HP|LaserJet Enterprise M506n
HP|LaserJet Enterprise M506x
HP|LaserJet Enterprise M507dn
HP|LaserJet Enterprise M507dng
HP|LaserJet Enterprise M507n
HP|LaserJet Enterprise M507x
HP|LaserJet Enterprise M604dn
HP|LaserJet Enterprise M604n
HP|LaserJet Enterprise M605dh
HP|LaserJet Enterprise M605dn
HP|LaserJet Enterprise M605n
HP|LaserJet Enterprise M605x
HP|LaserJet Enterprise M606dn
HP|LaserJet Enterprise M606x
HP|LaserJet Enterprise M607dn
HP|LaserJet Enterprise M607n
HP|LaserJet Enterprise M608dn
HP|LaserJet Enterprise M608n
HP|LaserJet Enterprise M608nk
HP|LaserJet Enterprise M608x
HP|LaserJet Enterprise M609dh
HP|LaserJet Enterprise M609dn
HP|LaserJet Enterprise M609x
HP|LaserJet Enterprise M610dn
HP|LaserJet Enterprise M611dn
HP|LaserJet Enterprise M611x
HP|LaserJet Enterprise M612dn
HP|LaserJet Enterprise M612x
HP|LaserJet Enterprise MFP M430f
HP|LaserJet Enterprise MFP M431f
HP|LaserJet Enterprise MFP M527dn
HP|LaserJet Enterprise MFP M527f
HP|LaserJet Enterprise MFP M528dn
HP|LaserJet Enterprise MFP M528f
HP|LaserJet Enterprise MFP M631dn
HP|LaserJet Enterprise MFP M631z
HP|LaserJet Enterprise MFP M632fht
HP|LaserJet Enterprise MFP M632h
HP|LaserJet Enterprise MFP M633fh
HP|LaserJet Enterprise MFP M634dn
HP|LaserJet Enterprise MFP M634z
HP|LaserJet Enterprise MFP M635fht
HP|LaserJet Enterprise MFP M635h
HP|LaserJet Enterprise MFP M636fh
HP|LaserJet Managed E40040dn
HP|LaserJet Managed E50045dw
HP|LaserJet Managed E50145dn
HP|LaserJet Managed E60055dn
HP|LaserJet Managed E60065dn
HP|LaserJet Managed E60065x
HP|LaserJet Managed E60075dn
HP|LaserJet Managed E60075x
HP|LaserJet Managed E60155dn
HP|LaserJet Managed E60165dn
HP|LaserJet Managed E60175dn
HP|LaserJet Managed Flow MFP E52545c
HP|LaserJet Managed Flow MFP E52645c
HP|LaserJet Managed Flow MFP E62565h
HP|LaserJet Managed Flow MFP E62565z
HP|LaserJet Managed Flow MFP E62575z
HP|LaserJet Managed Flow MFP E62665h
HP|LaserJet Managed Flow MFP E62665z
HP|LaserJet Managed Flow MFP E62675z
HP|LaserJet Managed Flow MFP E72525z
HP|LaserJet Managed Flow MFP E72530z
HP|LaserJet Managed Flow MFP E72535z
HP|LaserJet Managed Flow MFP E73130z
HP|LaserJet Managed Flow MFP E73135z
HP|LaserJet Managed Flow MFP E731z
HP|LaserJet Managed Flow MFP E82540z
HP|LaserJet Managed Flow MFP E82550z
HP|LaserJet Managed Flow MFP E82560z
HP|LaserJet Managed Flow MFP E82650z
HP|LaserJet Managed Flow MFP E82660z
HP|LaserJet Managed Flow MFP E82670z
HP|LaserJet Managed Flow MFP E826z
HP|LaserJet Managed Flow MFP M527cm
HP|LaserJet Managed M506dnm
HP|LaserJet Managed M506xm
HP|LaserJet Managed M605dnm
HP|LaserJet Managed M605xm
HP|LaserJet Managed MFP E42540f
HP|LaserJet Managed MFP E52545dn
HP|LaserJet Managed MFP E52645dn
HP|LaserJet Managed MFP E62555dn
HP|LaserJet Managed MFP E62565hs
HP|LaserJet Managed MFP E62655dn
HP|LaserJet Managed MFP E62665hs
HP|LaserJet Managed MFP E72425a
HP|LaserJet Managed MFP E72425dn
HP|LaserJet Managed MFP E72425dv
HP|LaserJet Managed MFP E72430dn
HP|LaserJet Managed MFP E72525dn
HP|LaserJet Managed MFP E72530dn
HP|LaserJet Managed MFP E72535dn
HP|LaserJet Managed MFP E73025dn
HP|LaserJet Managed MFP E73030dn
HP|LaserJet Managed MFP E730dn
HP|LaserJet Managed MFP E73130dn
HP|LaserJet Managed MFP E73135dn
HP|LaserJet Managed MFP E73140dn
HP|LaserJet Managed MFP E731dn
HP|LaserJet Managed MFP E82540dn
HP|LaserJet Managed MFP E82540du
HP|LaserJet Managed MFP E82550dn
HP|LaserJet Managed MFP E82550du
HP|LaserJet Managed MFP E82560dn
HP|LaserJet Managed MFP E82560du
HP|LaserJet Managed MFP E82650dn
HP|LaserJet Managed MFP E82660dn
HP|LaserJet Managed MFP E82670dn
HP|LaserJet Managed MFP E826dn
HP|LaserJet Managed MFP M527dnm
HP|LaserJet ManagedFlow MFP E73140z
Konica Minolta|bizhub 226i
Konica Minolta|bizhub 246i
Konica Minolta|bizhub 266i
Konica Minolta|bizhub 300i
Konica Minolta|bizhub 301i
Konica Minolta|bizhub 306i
Konica Minolta|bizhub 360i
Konica Minolta|bizhub 361i
Konica Minolta|bizhub 4050i
Konica Minolta|bizhub 4051i
Konica Minolta|bizhub 450i
Konica Minolta|bizhub 451i
Konica Minolta|bizhub 4700i
Konica Minolta|bizhub 4701i
Konica Minolta|bizhub 4750i
Konica Minolta|bizhub 4751i
Konica Minolta|bizhub 550i
Konica Minolta|bizhub 551i
Konica Minolta|bizhub 650i
Konica Minolta|bizhub 651i
Konica Minolta|bizhub 7221i
Konica Minolta|bizhub 7223i
Konica Minolta|bizhub 7228i
Konica Minolta|bizhub 750i
Konica Minolta|bizhub 751i
Konica Minolta|bizhub 850i
Konica Minolta|bizhub 950i
Konica Minolta|bizhub C226i
Konica Minolta|bizhub C227i
Konica Minolta|bizhub C250i
Konica Minolta|bizhub C250iS
Konica Minolta|bizhub C251i
Konica Minolta|bizhub C257i
Konica Minolta|bizhub C266i
Konica Minolta|bizhub C287i
Konica Minolta|bizhub C300i
Konica Minolta|bizhub C300iS
Konica Minolta|bizhub C301i
Konica Minolta|bizhub C3301i
Konica Minolta|bizhub C3350i
Konica Minolta|bizhub C3351i
Konica Minolta|bizhub C360i
Konica Minolta|bizhub C360iS
Konica Minolta|bizhub C361i
Konica Minolta|bizhub C4000i
Konica Minolta|bizhub C4001i
Konica Minolta|bizhub C4050i
Konica Minolta|bizhub C4051i
Konica Minolta|bizhub C450i
Konica Minolta|bizhub C450iS
Konica Minolta|bizhub C451i
Konica Minolta|bizhub C550i
Konica Minolta|bizhub C550iS
Konica Minolta|bizhub C551i
Konica Minolta|bizhub C650i
Konica Minolta|bizhub C650iS
Konica Minolta|bizhub C651i
Konica Minolta|bizhub C7130i
Konica Minolta|bizhub C7222i
Konica Minolta|bizhub C7228i
Konica Minolta|bizhub C750i
Konica Minolta|bizhub C751i
Kyocera|2508ci
Kyocera|3263i
Kyocera|3508ci
Kyocera|358ci
Kyocera|4008ci
Kyocera|4063i
Kyocera|458ci
Kyocera|5008ci
Kyocera|5058i
Kyocera|6008ci
Kyocera|6058i
Kyocera|7008ci
Kyocera|7058i
Kyocera|CS MZ3200i
Kyocera|CS MZ4000i
Kyocera|CS PA4500ci
Kyocera|ECOSYS MA3500cifx
Kyocera|ECOSYS MA3500cix
Kyocera|ECOSYS MA4000cifx
Kyocera|ECOSYS MA4000cix
Kyocera|ECOSYS MA4500fx
Kyocera|ECOSYS MA4500ifx
Kyocera|ECOSYS MA4500ix
Kyocera|ECOSYS MA4500x
Kyocera|ECOSYS MA5500ifx
Kyocera|ECOSYS MA6000ifx
Kyocera|ECOSYS P40045x
Kyocera|ECOSYS P40050x
Kyocera|ECOSYS PA3500cx
Kyocera|ECOSYS PA4000cx
Kyocera|ECOSYS PA4500cx
Kyocera|ECOSYS PA4500x
Kyocera|ECOSYS PA5000x
Kyocera|ECOSYS PA5500x
Kyocera|ECOSYS PA6000x
Kyocera|ECOSYS VFM3501cifx
Kyocera|ECOSYS VFM4001cifx
Kyocera|ECOSYS VFP3501cx
Kyocera|ECOSYS VFP4001cx
Kyocera|ECOSYS VFP4501cx
Kyocera|P-4532 MFP
Kyocera|P-4532i MFP
Kyocera|P-4534DN
Kyocera|P-4539 MFP
Kyocera|P-4539i MFP
Kyocera|P-5034DN
Kyocera|P-5534DN
Kyocera|P-5539i MFP
Kyocera|P-6034DN
Kyocera|P-6039i MFP
Kyocera|P-C3563DN
Kyocera|P-C3563i MFP
Kyocera|P-C3567i MFP
Kyocera|P-C4063DN
Kyocera|P-C4063i MFP
Kyocera|P-C4067i MFP
Kyocera|P458ci
Kyocera|TASKalfa 2554ci
Kyocera|TASKalfa 3554ci
Kyocera|TASKalfa 4004i
Kyocera|TASKalfa 4054ci
Kyocera|TASKalfa 5004i
Kyocera|TASKalfa 5054ci
Kyocera|TASKalfa 6004i
Kyocera|TASKalfa 6054ci
Kyocera|TASKalfa 7004i
Kyocera|TASKalfa 7054ci
Kyocera|TASKalfa MA3500ci
Kyocera|TASKalfa MA4500ci
Kyocera|TASKalfa MZ3200i
Kyocera|TASKalfa MZ4000i
Kyocera|TASKalfa PA4500ci
Kyocera|TASKalfa VFM251ci
Kyocera|TASKalfa VFM351ci
Kyocera|TASKalfa VFM401ci
Kyocera|TASKalfa VFM501ci
Kyocera|TASKalfa VFM501i
Kyocera|TASKalfa VFM601ci
Kyocera|TASKalfa VFM601i
Lexmark|B2338dn
Lexmark|B2338dw
Lexmark|B2442dn
Lexmark|B2442dw
Lexmark|B2546dn
Lexmark|B2650dn
Lexmark|B2865dw
Lexmark|C2240
Lexmark|C2325dw
Lexmark|C2326
Lexmark|C2335
Lexmark|C2425dw
Lexmark|C2535dw
Lexmark|C3426dw
Lexmark|C4150
Lexmark|C4342
Lexmark|C4352
Lexmark|C6160de
Lexmark|C9235
Lexmark|CS421dn
Lexmark|CS431dw
Lexmark|CS521dn
Lexmark|CS531dw
Lexmark|CS622de
Lexmark|CS632dwe
Lexmark|CS720de
Lexmark|CS720dte
Lexmark|CS725de
Lexmark|CS725dte
Lexmark|CS727de
Lexmark|CS728de
Lexmark|CS730de
Lexmark|CS735de
Lexmark|CS820de
Lexmark|CS820dte
Lexmark|CS820dtfe
Lexmark|CS827de
Lexmark|CS927de
Lexmark|CS943de
Lexmark|CX421adn
Lexmark|CX431adw
Lexmark|CX522ade
Lexmark|CX532adwe
Lexmark|CX622ade
Lexmark|CX622adhe
Lexmark|CX622de
Lexmark|CX625ade
Lexmark|CX625adhe
Lexmark|CX625de
Lexmark|CX635adwe
Lexmark|CX725de
Lexmark|CX725dhe
Lexmark|CX725dthe
Lexmark|CX727de
Lexmark|CX730de
Lexmark|CX735adse
Lexmark|CX820de
Lexmark|CX820dtfe
Lexmark|CX825de
Lexmark|CX825dte
Lexmark|CX825dtfe
Lexmark|CX827de
Lexmark|CX860de
Lexmark|CX860dte
Lexmark|CX860dtfe
Lexmark|CX920de
Lexmark|CX921de
Lexmark|CX922de
Lexmark|CX923de
Lexmark|CX923dte
Lexmark|CX923dxe
Lexmark|CX924dte
Lexmark|CX924dxe
Lexmark|CX930dse
Lexmark|CX931dse
Lexmark|CX931dtse
Lexmark|CX942adse
Lexmark|CX943adtse
Lexmark|CX943adxse
Lexmark|CX944adtse
Lexmark|CX944adxse
Lexmark|M1242
Lexmark|M1246
Lexmark|M3250
Lexmark|M3350
Lexmark|M5255
Lexmark|M5270
Lexmark|MB2338adn
Lexmark|MB2338adw
Lexmark|MB2338dw
Lexmark|MB2442ade
Lexmark|MB2442adwe
Lexmark|MB2546ade
Lexmark|MB2650ade
Lexmark|MB2770adwhe
Lexmark|MC2325adw
Lexmark|MC2425adw
Lexmark|MC2535adwe
Lexmark|MC2640adwe
Lexmark|MC3426adw
Lexmark|MC3426i
Lexmark|MS321dn
Lexmark|MS421dn
Lexmark|MS421dw
Lexmark|MS521dn
Lexmark|MS531dw
Lexmark|MS621dn
Lexmark|MS622de
Lexmark|MS631dw
Lexmark|MS632dwe
Lexmark|MS725dvn
Lexmark|MS821dn
Lexmark|MS821n
Lexmark|MS822de
Lexmark|MS823dn
Lexmark|MS823n
Lexmark|MS825dn
Lexmark|MS826de
Lexmark|MX321adn
Lexmark|MX321adw
Lexmark|MX421ade
Lexmark|MX521ade
Lexmark|MX521de
Lexmark|MX522adhe
Lexmark|MX522dhe
Lexmark|MX532adwe
Lexmark|MX622ade
Lexmark|MX622adhe
Lexmark|MX622de
Lexmark|MX632adwe
Lexmark|MX721ade
Lexmark|MX721adhe
Lexmark|MX722ade
Lexmark|MX722adhe
Lexmark|MX722de
Lexmark|MX722dhe
Lexmark|MX725adve
Lexmark|MX822ade
Lexmark|MX822adte
Lexmark|MX822adxe
Lexmark|MX822de
Lexmark|MX826ade
Lexmark|MX826adtfe
Lexmark|MX826adxe
Lexmark|MX826de
Lexmark|MX931dse
Lexmark|XC2235
Lexmark|XC2240
Lexmark|XC2326
Lexmark|XC2335
Lexmark|XC4140
Lexmark|XC4143
Lexmark|XC4150
Lexmark|XC4153
Lexmark|XC4240
Lexmark|XC4342
Lexmark|XC4352
Lexmark|XC6152
Lexmark|XC6152de
Lexmark|XC6152dtfe
Lexmark|XC6153
Lexmark|XC6153de
Lexmark|XC6153dtfe
Lexmark|XC8155de
Lexmark|XC8155dte
Lexmark|XC8160de
Lexmark|XC8160dte
Lexmark|XC8163
Lexmark|XC8163dte
Lexmark|XC9225
Lexmark|XC9235
Lexmark|XC9245
Lexmark|XC9255
Lexmark|XC9265
Lexmark|XC9325
Lexmark|XC9335
Lexmark|XC9445
Lexmark|XC9455
Lexmark|XC9465
Lexmark|XM1242
Lexmark|XM1246
Lexmark|XM3250
Lexmark|XM3350
Lexmark|XM5365
Lexmark|XM5370
Lexmark|XM7355
Lexmark|XM7370
Ricoh|IM 2500
Ricoh|IM 4000
Ricoh|IM 460F
Ricoh|IM 460FTL
Ricoh|IM 5000
Ricoh|IM 550F
Ricoh|IM 600SRF
Ricoh|IM C2000
Ricoh|IM C2500
Ricoh|IM C2510
Ricoh|IM C3000
Ricoh|IM C300F
Ricoh|IM C3010
Ricoh|IM C320
Ricoh|IM C3510
Ricoh|IM C400F
Ricoh|IM C4510
Ricoh|IM C5500
Ricoh|IM C5510
Ricoh|IM C6000
Ricoh|IM C6010
Ricoh|IM C8000
Ricoh|IM C8010
Ricoh|IP C8500
Sharp|BP-41C26
Sharp|BP-41C36
Sharp|BP-50C26
Sharp|BP-50C31
Sharp|BP-50C36
Sharp|BP-50C45
Sharp|BP-50C55
Sharp|BP-50C65
Sharp|BP-50M26
Sharp|BP-50M31
Sharp|BP-50M36
Sharp|BP-50M45
Sharp|BP-50M55
Sharp|BP-50M65
Sharp|BP-51C26
Sharp|BP-51C31
Sharp|BP-51C36
Sharp|BP-51C45
Sharp|BP-51C55
Sharp|BP-51C65
Sharp|BP-51M26
Sharp|BP-51M31
Sharp|BP-51M36
Sharp|BP-51M45
Sharp|BP-51M55
Sharp|BP-51M65
Sharp|BP-55C26
Sharp|BP-56C26
Sharp|BP-60C31
Sharp|BP-60C36
Sharp|BP-60C45
Sharp|BP-61C26
Sharp|BP-61C31
Sharp|BP-61C36
Sharp|BP-61C45
Sharp|BP-70C31
Sharp|BP-70C36
Sharp|BP-70C45
Sharp|BP-70C55
Sharp|BP-70C65
Sharp|BP-70M31
Sharp|BP-70M36
Sharp|BP-70M45
Sharp|BP-70M55
Sharp|BP-70M65
Sharp|BP-70M75
Sharp|BP-70M90
Sharp|BP-71C26
Sharp|BP-71C31
Sharp|BP-71C36
Sharp|BP-71C45
Sharp|BP-71C55
Sharp|BP-71C65
Sharp|BP-71M31
Sharp|BP-71M36
Sharp|BP-71M45
Sharp|BP-71M55
Sharp|BP-71M65
Sharp|BP-90C70
Sharp|BP-90C80
Sharp|BP-B537WR
Sharp|BP-B540WR
Sharp|BP-B547PW
Sharp|BP-B547WD
Sharp|BP-B550PW
Sharp|BP-B550WD
Sharp|BP-C533WD
Sharp|BP-C533WR
Sharp|BP-C535WD
Sharp|BP-C535WR
Sharp|BP-C542PW
Sharp|BP-C542WD
Sharp|BP-C545PW
Sharp|BP-C545WD
Sharp|MX-2651
Sharp|MX-3051
Sharp|MX-3061
Sharp|MX-3061S
Sharp|MX-3071
Sharp|MX-3071S
Sharp|MX-3551
Sharp|MX-3561
Sharp|MX-3561S
Sharp|MX-3571
Sharp|MX-3571S
Sharp|MX-4051
Sharp|MX-4061
Sharp|MX-4061S
Sharp|MX-4071
Sharp|MX-4071S
Sharp|MX-5051
Sharp|MX-5071
Sharp|MX-5071S
Sharp|MX-6051
Sharp|MX-6071
Sharp|MX-6071S
Sharp|MX-B356W
Sharp|MX-B356WH
Sharp|MX-B376W
Sharp|MX-B376WH
Sharp|MX-B427PW
Sharp|MX-B427W
Sharp|MX-B456W
Sharp|MX-B456WH
Sharp|MX-B467F
Sharp|MX-B467P
Sharp|MX-B468F
Sharp|MX-B468P
Sharp|MX-B476W
Sharp|MX-B476WH
Sharp|MX-B557F
Sharp|MX-B557P
Sharp|MX-B707F
Sharp|MX-B707P
Sharp|MX-C303W
Sharp|MX-C303WH
Sharp|MX-C304W
Sharp|MX-C304WH
Sharp|MX-C357F
Sharp|MX-C358F
Sharp|MX-C407F
Sharp|MX-C407P
Sharp|MX-C428F
Sharp|MX-C428P
Sharp|MX-C507F
Sharp|MX-C507P
Sharp|MX-C528F
Sharp|MX-C528P
Sharp|MX-C557F
Sharp|MX-C607F
Sharp|MX-C607P
Sharp|MX-M2651
Sharp|MX-M3051
Sharp|MX-M3071
Sharp|MX-M3071S
Sharp|MX-M3551
Sharp|MX-M3571
Sharp|MX-M3571S
Sharp|MX-M4051
Sharp|MX-M4071
Sharp|MX-M4071S
Sharp|MX-M5051
Sharp|MX-M5071
Sharp|MX-M5071S
Sharp|MX-M6051
Sharp|MX-M6071
Sharp|MX-M6071S
Toshiba|e-STUDIO2000AC
Toshiba|e-STUDIO2008A
Toshiba|e-STUDIO2010AC
Toshiba|e-STUDIO2018A
Toshiba|e-STUDIO2020AC
Toshiba|e-STUDIO2021AC
Toshiba|e-STUDIO2110AC
Toshiba|e-STUDIO2500AC
Toshiba|e-STUDIO2505AC
Toshiba|e-STUDIO2508A
Toshiba|e-STUDIO2510AC
Toshiba|e-STUDIO2515AC
Toshiba|e-STUDIO2518A
Toshiba|e-STUDIO2520AC
Toshiba|e-STUDIO2521AC
Toshiba|e-STUDIO2525AC
Toshiba|e-STUDIO2528A
Toshiba|e-STUDIO2610AC
Toshiba|e-STUDIO2615AC
Toshiba|e-STUDIO2618A
Toshiba|e-STUDIO3005AC
Toshiba|e-STUDIO3008A
Toshiba|e-STUDIO3015AC
Toshiba|e-STUDIO3018A
Toshiba|e-STUDIO3025AC
Toshiba|e-STUDIO3028A
Toshiba|e-STUDIO3115AC
Toshiba|e-STUDIO3118A
Toshiba|e-STUDIO330AC
Toshiba|e-STUDIO331AC
Toshiba|e-STUDIO3505AC
Toshiba|e-STUDIO3508A
Toshiba|e-STUDIO3508LP
Toshiba|e-STUDIO3515AC
Toshiba|e-STUDIO3518A
Toshiba|e-STUDIO3525AC
Toshiba|e-STUDIO3528A
Toshiba|e-STUDIO3615AC
Toshiba|e-STUDIO3618A
Toshiba|e-STUDIO400AC
Toshiba|e-STUDIO401AC
Toshiba|e-STUDIO4505AC
Toshiba|e-STUDIO4508A
Toshiba|e-STUDIO4508LP
Toshiba|e-STUDIO4515AC
Toshiba|e-STUDIO4518A
Toshiba|e-STUDIO4525AC
Toshiba|e-STUDIO4528A
Toshiba|e-STUDIO4615AC
Toshiba|e-STUDIO4618A
Toshiba|e-STUDIO5005AC
Toshiba|e-STUDIO5008A
Toshiba|e-STUDIO5008LP
Toshiba|e-STUDIO5015AC
Toshiba|e-STUDIO5018A
Toshiba|e-STUDIO5115AC
Toshiba|e-STUDIO5118A
Toshiba|e-STUDIO5506AC
Toshiba|e-STUDIO5508A
Toshiba|e-STUDIO5516AC
Toshiba|e-STUDIO5518A
Toshiba|e-STUDIO5525AC
Toshiba|e-STUDIO5528A
Toshiba|e-STUDIO5616AC
Toshiba|e-STUDIO5618A
Toshiba|e-STUDIO6506AC
Toshiba|e-STUDIO6508A
Toshiba|e-STUDIO6516AC
Toshiba|e-STUDIO6518A
Toshiba|e-STUDIO6525AC
Toshiba|e-STUDIO6526AC
Toshiba|e-STUDIO6527AC
Toshiba|e-STUDIO6528A
Toshiba|e-STUDIO6529A
Toshiba|e-STUDIO6616AC
Toshiba|e-STUDIO6618A
Toshiba|e-STUDIO7506AC
Toshiba|e-STUDIO7508A
Toshiba|e-STUDIO7516AC
Toshiba|e-STUDIO7518A
Toshiba|e-STUDIO7527AC
Toshiba|e-STUDIO7529A
Toshiba|e-STUDIO7616AC
Toshiba|e-STUDIO7618A
Toshiba|e-STUDIO8508A
Toshiba|e-STUDIO8518A
Toshiba|e-STUDIO8618A
Toshiba|e-STUDIO9029A
Xerox|AltaLink B8100 Series
Xerox|AltaLink B8200 Series
Xerox|AltaLink C8100 Series
Xerox|AltaLink C8200 Series
Xerox|VersaLink B415
Xerox|VersaLink B620
Xerox|VersaLink B625
Xerox|VersaLink C415
Xerox|VersaLink C620
Xerox|VersaLink C625
Xerox|Xerox B230
Xerox|Xerox B235
Xerox|Xerox B305
Xerox|Xerox B310
Xerox|Xerox B315
Xerox|Xerox B410
Xerox|Xerox C230
Xerox|Xerox C235
Xerox|Xerox C310
Xerox|Xerox C315
Xerox|Xerox C410
'@

# Prefer an external, refreshable up-models.txt sitting next to the script (this is the
# current full list). Fall back to the embedded copy so the .ps1 still runs on its own.
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } elseif ($MyInvocation.MyCommand.Path) { Split-Path -Parent $MyInvocation.MyCommand.Path } else { (Get-Location).Path }
$UpExternal = Join-Path $ScriptDir 'up-models.txt'
$UpSource = $UpRaw
$UpOrigin = 'embedded fallback'
if (Test-Path -LiteralPath $UpExternal) {
    try { $UpSource = Get-Content -LiteralPath $UpExternal -Raw; $UpOrigin = 'up-models.txt' } catch { $UpSource = $UpRaw }
}

# Parse list into objects once.
$script:UpList = foreach ($line in ($UpSource -split "`r?`n")) {
    $t = $line.Trim()
    if (-not $t -or $t.StartsWith('#')) { continue }
    $i = $t.IndexOf('|')
    if ($i -lt 1) { continue }
    [pscustomobject]@{
        Brand = $t.Substring(0, $i).Trim()
        Model = $t.Substring($i + 1).Trim()
        Norm  = ($t.Substring($i + 1) -replace '[^A-Za-z0-9]', '').ToUpper()
    }
}
Write-Host ("Loaded {0} Universal Print Ready models ({1})." -f $script:UpList.Count, $UpOrigin)

# ============================================================================
#  Shared scan state (thread-safe; written by the scan manager, read by HTTP)
# ============================================================================
$script:State = [hashtable]::Synchronized(@{
    Running    = $false
    Cancelled  = $false
    Phase      = 'idle'
    Done       = 0
    Total      = 0
    Found      = 0
    StartedUtc = $null
    ElapsedSec = 0
    Message    = ''
    Results    = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
})
$script:ScanPS = $null
$script:ScanRS = $null

# ============================================================================
#  Probe code (text). Recreated as a scriptblock inside each pool runspace.
#  Self-contained: all SNMP/BER helpers are nested here.
# ============================================================================
$ProbeText = @'
param($Ip, $Community, $SnmpPort, $TimeoutMs, $Retries, $ScalarOids, $MacBaseOid, $Diag)

# ---- BER encoders ----------------------------------------------------------
function Enc-Len([int]$n) {
    if ($n -lt 0x80) { return ,([byte]$n) }
    $b = New-Object System.Collections.Generic.List[byte]
    $v = $n
    while ($v -gt 0) { $b.Insert(0, [byte]($v -band 0xff)); $v = $v -shr 8 }
    $out = New-Object System.Collections.Generic.List[byte]
    $out.Add([byte](0x80 -bor $b.Count)); $out.AddRange($b)
    return $out.ToArray()
}
function Enc-Tlv([byte]$tag, [byte[]]$val) {
    $out = New-Object System.Collections.Generic.List[byte]
    $out.Add($tag); $out.AddRange([byte[]](Enc-Len $val.Length))
    if ($val.Length) { $out.AddRange($val) }
    return $out.ToArray()
}
function Enc-Int([int]$n) {
    if ($n -eq 0) { return Enc-Tlv 0x02 ([byte[]](0)) }
    $b = New-Object System.Collections.Generic.List[byte]
    $v = $n
    while ($v -gt 0) { $b.Insert(0, [byte]($v -band 0xff)); $v = $v -shr 8 }
    if ($b[0] -band 0x80) { $b.Insert(0, 0) }
    return Enc-Tlv 0x02 $b.ToArray()
}
function Enc-Oid([string]$oid) {
    $p = $oid.Split('.') | ForEach-Object { [int]$_ }
    $body = New-Object System.Collections.Generic.List[byte]
    $body.Add([byte](40 * $p[0] + $p[1]))
    for ($k = 2; $k -lt $p.Count; $k++) {
        $val = $p[$k]
        if ($val -lt 0x80) { $body.Add([byte]$val); continue }
        $stack = New-Object System.Collections.Generic.List[byte]
        $stack.Insert(0, [byte]($val -band 0x7f)); $val = $val -shr 7
        while ($val -gt 0) { $stack.Insert(0, [byte](($val -band 0x7f) -bor 0x80)); $val = $val -shr 7 }
        $body.AddRange($stack)
    }
    return Enc-Tlv 0x06 $body.ToArray()
}

# ---- BER decoder helpers ---------------------------------------------------
$script:_p = 0
function Read-LenAt([byte[]]$b, [ref]$i) {
    $l = $b[$i.Value]; $i.Value++
    if ($l -band 0x80) {
        $nb = $l -band 0x7f; $l = 0
        for ($x = 0; $x -lt $nb; $x++) { $l = ($l -shl 8) -bor $b[$i.Value]; $i.Value++ }
    }
    return $l
}
function Decode-Value([byte]$tag, [byte[]]$v) {
    switch ($tag) {
        0x02 { # INTEGER (signed)
            $n = 0L; foreach ($byte in $v) { $n = ($n -shl 8) -bor $byte }
            if ($v.Length -and ($v[0] -band 0x80)) { $n = $n - [math]::Pow(2, 8 * $v.Length) }
            return [int64]$n
        }
        { $_ -in 0x41,0x42,0x43,0x46 } { # Counter32/Gauge32/TimeTicks/Counter64 (unsigned)
            $n = 0L; foreach ($byte in $v) { $n = ($n -shl 8) -bor $byte }; return [int64]$n
        }
        0x40 { return ($v -join '.') } # IpAddress
        0x06 { # OID
            if (-not $v.Length) { return '' }
            $first = $v[0]; $parts = @([int]([math]::Floor($first / 40)), [int]($first % 40))
            $acc = 0; for ($x = 1; $x -lt $v.Length; $x++) {
                $acc = ($acc -shl 7) -bor ($v[$x] -band 0x7f)
                if (-not ($v[$x] -band 0x80)) { $parts += $acc; $acc = 0 }
            }
            return ($parts -join '.')
        }
        0x04 { # OCTET STRING -> printable text or hex
            if (-not $v.Length) { return '' }
            $printable = $true
            foreach ($byte in $v) { if (-not (($byte -in 9,10,13) -or ($byte -ge 32 -and $byte -le 126))) { $printable = $false; break } }
            if ($printable) { return ([System.Text.Encoding]::ASCII.GetString($v)).Trim() }
            return (($v | ForEach-Object { $_.ToString('X2') }) -join ':')
        }
        0x05 { return $null } # NULL
        default { return $null } # incl. noSuchObject/Instance/endOfMib (0x80/0x81/0x82)
    }
}

# ---- Build a GetRequest / GetNextRequest and parse the response -------------
function Build-Pdu([byte]$pduTag, [int]$reqId, [string[]]$oids) {
    $vbList = New-Object System.Collections.Generic.List[byte]
    foreach ($o in $oids) {
        $vb = New-Object System.Collections.Generic.List[byte]
        $vb.AddRange([byte[]](Enc-Oid $o))
        $vb.AddRange([byte[]](Enc-Tlv 0x05 ([byte[]]@())))   # NULL value
        $vbList.AddRange([byte[]](Enc-Tlv 0x30 $vb.ToArray()))
    }
    $pduBody = New-Object System.Collections.Generic.List[byte]
    $pduBody.AddRange([byte[]](Enc-Int $reqId))
    $pduBody.AddRange([byte[]](Enc-Int 0))      # error-status
    $pduBody.AddRange([byte[]](Enc-Int 0))      # error-index
    $pduBody.AddRange([byte[]](Enc-Tlv 0x30 $vbList.ToArray()))
    $pdu = Enc-Tlv $pduTag $pduBody.ToArray()
    $msg = New-Object System.Collections.Generic.List[byte]
    # version field: 0 = SNMPv1, 1 = SNMPv2c. Set per host by the liveness probe so that
    # v1-only devices (common on Canon iR-ADV) still answer.
    $msg.AddRange([byte[]](Enc-Int ([int]$script:SnmpVer)))
    $msg.AddRange([byte[]](Enc-Tlv 0x04 ([System.Text.Encoding]::ASCII.GetBytes($Community))))
    $msg.AddRange([byte[]]$pdu)
    return Enc-Tlv 0x30 $msg.ToArray()
}

function Parse-Response([byte[]]$resp) {
    # Returns ordered list of @{Oid;Value}. $null on malformed.
    try {
        $i = 0
        if ($resp[$i] -ne 0x30) { return $null }; $i++
        [void](Read-LenAt $resp ([ref]$i))                       # outer length
        if ($resp[$i] -ne 0x02) { return $null }; $i++           # version
        $vl = Read-LenAt $resp ([ref]$i); $i += $vl
        if ($resp[$i] -ne 0x04) { return $null }; $i++           # community
        $cl = Read-LenAt $resp ([ref]$i); $i += $cl
        $i++                                                     # PDU tag (0xA2)
        [void](Read-LenAt $resp ([ref]$i))
        foreach ($n in 1..3) {                                  # reqId, err-status, err-index
            if ($resp[$i] -ne 0x02) { return $null }; $i++
            $ln = Read-LenAt $resp ([ref]$i); $i += $ln
        }
        if ($resp[$i] -ne 0x30) { return $null }; $i++          # varbind list
        $vblLen = Read-LenAt $resp ([ref]$i)
        $end = $i + $vblLen
        $pairs = @()
        while ($i -lt $end) {
            if ($resp[$i] -ne 0x30) { break }; $i++             # varbind
            $vbLen = Read-LenAt $resp ([ref]$i); $vbEnd = $i + $vbLen
            if ($resp[$i] -ne 0x06) { $i = $vbEnd; continue }; $i++
            $oidLen = Read-LenAt $resp ([ref]$i)
            $oidBytes = $resp[$i..($i + $oidLen - 1)]; $i += $oidLen
            $oid = (Decode-Value 0x06 $oidBytes)
            $valTag = $resp[$i]; $i++
            $valLen = Read-LenAt $resp ([ref]$i)
            $valBytes = if ($valLen -gt 0) { $resp[$i..($i + $valLen - 1)] } else { @() }
            $i += $valLen
            $pairs += @{ Oid = $oid; Value = (Decode-Value $valTag ([byte[]]$valBytes)) }
            $i = $vbEnd
        }
        # Leading comma stops PowerShell from unwrapping a single-element array on return,
        # which would otherwise break callers that index $pairs[0] (the GETNEXT walks).
        return ,$pairs
    } catch { return $null }
}

function Send-Snmp([byte[]]$packet) {
    for ($attempt = 0; $attempt -le $Retries; $attempt++) {
        $udp = $null
        try {
            $udp = New-Object System.Net.Sockets.UdpClient
            $udp.Client.ReceiveTimeout = $TimeoutMs
            [void]$udp.Connect($Ip, $SnmpPort)
            [void]$udp.Send($packet, $packet.Length)
            $ep = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
            $data = $udp.Receive([ref]$ep)
            return $data
        } catch { } finally { if ($udp) { $udp.Close() } }
    }
    return $null
}

function Snmp-Get([string[]]$oids) {
    $rid = Get-Random -Minimum 1 -Maximum 2147483000
    $pkt = Build-Pdu 0xA0 $rid $oids
    $resp = Send-Snmp $pkt
    if (-not $resp) { return $null }
    $map = @{}
    foreach ($pair in (Parse-Response $resp)) { if ($pair) { $map[$pair.Oid] = $pair.Value } }
    return $map
}

function Snmp-WalkFirstMac([string]$baseOid) {
    $cur = $baseOid
    for ($n = 0; $n -lt 60; $n++) {
        $rid = Get-Random -Minimum 1 -Maximum 2147483000
        $pkt = Build-Pdu 0xA1 $rid @($cur)     # GetNext
        $resp = Send-Snmp $pkt
        if (-not $resp) { break }
        $pairs = Parse-Response $resp
        if (-not $pairs -or -not $pairs[0]) { break }
        $oid = $pairs[0].Oid; $val = $pairs[0].Value
        if (-not $oid.StartsWith($baseOid + '.')) { break }   # left the subtree
        if ($val -is [string] -and $val -match '^([0-9A-F]{2}:){5}[0-9A-F]{2}$') {
            if ($val -ne '00:00:00:00:00:00') { return $val }
        }
        $cur = $oid
    }
    return ''
}

# Returns $true if the device exposes ANY object under the given OID subtree.
# Used to detect Printer-MIB (1.3.6.1.2.1.43) support, the definitive "is a printer" test.
function Snmp-HasSubtree([string]$baseOid) {
    $rid = Get-Random -Minimum 1 -Maximum 2147483000
    $pkt = Build-Pdu 0xA1 $rid @($baseOid)     # GetNext on the subtree root
    $resp = Send-Snmp $pkt
    if (-not $resp) { return $false }
    $pairs = Parse-Response $resp
    if (-not $pairs -or -not $pairs[0]) { return $false }
    return ([string]$pairs[0].Oid).StartsWith($baseOid + '.')
}

# ---- Probe sequence --------------------------------------------------------
# 1) Liveness check on sysDescr, trying SNMPv2c first then falling back to SNMPv1.
#    Whichever version answers is reused for every later query to this host.
$script:SnmpVer = 1                      # 1 = v2c
$live = Snmp-Get @('1.3.6.1.2.1.1.1.0')
if (-not $live -or $live.Count -eq 0) {
    $script:SnmpVer = 0                  # 0 = v1
    $live = Snmp-Get @('1.3.6.1.2.1.1.1.0')
    if (-not $live -or $live.Count -eq 0) { return $null }
}

# 2) Full scalar pull + MAC walk + Printer-MIB probe (all using the working version).
#    v2c can pull every scalar in one multi-varbind GET. v1 returns an error for the
#    whole PDU if ANY requested OID is absent, so for v1 we query one OID at a time.
if ($script:SnmpVer -eq 1) {
    $vals = Snmp-Get $ScalarOids
} else {
    $vals = @{}
    foreach ($o in $ScalarOids) {
        $one = Snmp-Get @($o)
        if ($one) { foreach ($k in $one.Keys) { $vals[$k] = $one[$k] } }
    }
}
if (-not $vals -or $vals.Count -eq 0) { $vals = $live }
$mac = Snmp-WalkFirstMac $MacBaseOid
$hasPrinterMib = Snmp-HasSubtree '1.3.6.1.2.1.43'

$out = @{ IP = $Ip; MAC = $mac; PrinterMib = $hasPrinterMib; SnmpVersion = $(if ($script:SnmpVer -eq 0) { 'v1' } else { 'v2c' }) }
foreach ($k in $vals.Keys) { $out[$k] = $vals[$k] }

# Diagnostic detail (only when requested for a single IP): dump the raw interface-table
# walk and a few alternate MAC sources so we can see exactly what the device returns.
if ($Diag) {
    $walk = New-Object System.Collections.Generic.List[string]
    $cur = $MacBaseOid
    for ($n = 0; $n -lt 50; $n++) {
        $rid = Get-Random -Minimum 1 -Maximum 2147483000
        $resp = Send-Snmp (Build-Pdu 0xA1 $rid @($cur))
        if (-not $resp) { $walk.Add('(no response to GETNEXT)'); break }
        $pairs = Parse-Response $resp
        if (-not $pairs -or -not $pairs[0]) { $walk.Add('(unparseable response)'); break }
        $o = [string]$pairs[0].Oid; $v = $pairs[0].Value
        if (-not $o.StartsWith($MacBaseOid + '.')) { break }
        $walk.Add(("{0} = {1}" -f $o, $v))
        $cur = $o
    }
    $alt = New-Object System.Collections.Generic.List[string]
    foreach ($ao in @('1.3.6.1.2.1.2.2.1.6.1', '1.3.6.1.2.1.2.2.1.6.2', '1.3.6.1.2.1.2.2.1.6.3', '1.3.6.1.2.1.17.1.1.0')) {
        $m = Snmp-Get @($ao)
        $vv = if ($m -and $m.ContainsKey($ao)) { $m[$ao] } else { '(no value)' }
        $alt.Add(("{0} = {1}" -f $ao, $vv))
    }
    $out.Diag = @{
        SnmpVersion = $out.SnmpVersion
        SysDescr    = [string]$vals['1.3.6.1.2.1.1.1.0']
        MacReturned = $mac
        PrinterMib  = $hasPrinterMib
        IfPhysWalk  = $walk.ToArray()
        AltMacOids  = $alt.ToArray()
    }
}
return $out
'@

# ============================================================================
#  Scan manager (text). Runs in its own runspace; builds the pool, harvests
#  results, performs Universal Print matching, updates $State.
# ============================================================================
$ManagerText = @'
# Variables injected via SessionStateProxy: State, UpList, ProbeText, Cfg
$ErrorActionPreference = 'SilentlyContinue'

# --- OIDs we collect (keep in sync with mapping below) ---
$Oids = @{
    sysDescr     = '1.3.6.1.2.1.1.1.0'
    sysName      = '1.3.6.1.2.1.1.5.0'
    sysLocation  = '1.3.6.1.2.1.1.6.0'
    sysContact   = '1.3.6.1.2.1.1.4.0'
    entModel     = '1.3.6.1.2.1.47.1.1.1.1.13.1'
    entSerial    = '1.3.6.1.2.1.47.1.1.1.1.11.1'
    prtName      = '1.3.6.1.2.1.43.5.1.1.16.1'
    prtSerial    = '1.3.6.1.2.1.43.5.1.1.17.1'
    hrDeviceDescr= '1.3.6.1.2.1.25.3.2.1.3.1'
    pageCount    = '1.3.6.1.2.1.43.10.2.1.4.1.1'
}
$ScalarOids = $Oids.Values | Sort-Object -Unique
$MacBaseOid = '1.3.6.1.2.1.2.2.1.6'

function Expand-Cidr([string]$cidr) {
    $cidr = $cidr.Trim()
    if (-not $cidr) { return @() }
    # Strip leading zeros from numeric octets (e.g. 192.168.007.0 -> 192.168.7.0) so parsing is safe.
    $cidr = [regex]::Replace($cidr, '0*(\d+)', '$1')
    if ($cidr -notmatch '/') {
        if ($cidr -match '^(\d{1,3}\.){3}\d{1,3}$') { return @($cidr) } else { return @() }
    }
    $parts = $cidr.Split('/')
    $base = [System.Net.IPAddress]::Parse($parts[0])
    $bits = [int]$parts[1]
    if ($bits -lt 0 -or $bits -gt 32) { return @() }
    $ipInt = [BitConverter]::ToUInt32([byte[]]($base.GetAddressBytes()[3..0]), 0)
    $mask = if ($bits -eq 0) { [uint32]0 } else { [uint32]((0xFFFFFFFFL -shl (32 - $bits)) -band 0xFFFFFFFFL) }
    $network = [uint32]($ipInt -band $mask)
    $bcast = [uint32]($network -bor ((-bnot [int64]$mask) -band 0xFFFFFFFFL))
    $first = $network; $last = $bcast
    if ($bits -le 30) { $first = $network + 1; $last = $bcast - 1 }   # skip network/broadcast
    $list = New-Object System.Collections.Generic.List[string]
    $cap = 70000; $count = 0
    for ([uint32]$a = $first; $a -le $last; $a++) {
        $b = [BitConverter]::GetBytes([uint32]$a)
        $list.Add(("{0}.{1}.{2}.{3}" -f $b[3], $b[2], $b[1], $b[0]))
        $count++
        if ($count -ge $cap -or $a -eq [uint32]::MaxValue) { break }
    }
    return $list
}

function Get-ModelTokens([string]$s) {
    # Distinctive model-number tokens: alphanumeric chunks with >=1 letter and >=2 digits,
    # length >=4 (e.g. C3930, E73130DN, MF1538C, C8245, M553DN). Ignores version/firmware noise.
    $set = New-Object System.Collections.Generic.List[string]
    if (-not $s) { return $set }
    foreach ($tok in ([regex]::Split($s, '[^A-Za-z0-9]'))) {
        if ($tok.Length -lt 4) { continue }
        $u = $tok.ToUpper()
        $digits  = ([regex]::Matches($u, '\d')).Count
        $letters = ([regex]::Matches($u, '[A-Za-z]')).Count
        if ($digits -ge 2 -and $letters -ge 1 -and -not $set.Contains($u)) { [void]$set.Add($u) }
    }
    return $set
}

function Test-TokenMatch([string]$d, [string]$u) {
    # Exact, or one is a prefix of the other with a solid shared core. This bridges base
    # vs suffixed models (E73130 <-> E73130DN) without matching different families.
    if ($d -eq $u) { return $true }
    if ([Math]::Min($d.Length, $u.Length) -lt 5) { return $false }
    return ($d.StartsWith($u) -or $u.StartsWith($d))
}

function Get-NumTokens([string]$s) {
    # Pure-numeric model numbers (3-4 digits), e.g. 4945, 527, 6555. Many Canon iR-ADV
    # models report a bare number. Length-bounded so 2-digit firmware (11.21) is ignored.
    $set = New-Object System.Collections.Generic.List[string]
    if (-not $s) { return $set }
    foreach ($m in [regex]::Matches($s, '\d+')) {
        $d = $m.Value
        if ($d.Length -ge 3 -and $d.Length -le 4 -and -not $set.Contains($d)) { [void]$set.Add($d) }
    }
    return $set
}

function Get-BrandHint([string]$s) {
    # Canonical brand from a device string (used to gate numeric matches so a bare number
    # only matches within the same manufacturer).
    $u = "$s".ToUpper()
    if ($u -match 'BROTHER') { return 'Brother' }
    if ($u -match 'CANON|IMAGERUNNER|IR-ADV|IMAGECLASS|IMAGEPRESS|IMAGEFORCE') { return 'Canon' }
    if ($u -match 'FUJIFILM|APEOS|REVORIA') { return 'Fujifilm' }
    if ($u -match 'EPSON|WORKFORCE') { return 'Epson' }
    if ($u -match 'HEWLETT|LASERJET|OFFICEJET|DESKJET|PAGEWIDE|JETDIRECT|\bHP\b') { return 'HP' }
    if ($u -match 'KONICA|BIZHUB') { return 'Konica Minolta' }
    if ($u -match 'KYOCERA|ECOSYS|TASKALFA') { return 'Kyocera' }
    if ($u -match 'LEXMARK') { return 'Lexmark' }
    if ($u -match 'RICOH') { return 'Ricoh' }
    if ($u -match 'SHARP') { return 'Sharp' }
    if ($u -match 'TOSHIBA|E-STUDIO|ESTUDIO') { return 'Toshiba' }
    if ($u -match 'XEROX|ALTALINK|VERSALINK|WORKCENTRE') { return 'Xerox' }
    return ''
}

function Match-UniversalPrint($model, $sysDescr, $prtName, $UpIndex) {
    $cands = @($model, $prtName, $sysDescr) | Where-Object { $_ }
    if (-not $cands) { return [pscustomobject]@{ Status='Unknown'; Match=''; Brand='' } }
    $norms = $cands | ForEach-Object { ($_ -replace '[^A-Za-z0-9]', '').ToUpper() }
    $devTokens = New-Object System.Collections.Generic.List[string]
    $devNum = New-Object System.Collections.Generic.List[string]
    foreach ($c in $cands) {
        foreach ($t in (Get-ModelTokens $c)) { if (-not $devTokens.Contains($t)) { [void]$devTokens.Add($t) } }
        foreach ($t in (Get-NumTokens $c))   { if (-not $devNum.Contains($t))   { [void]$devNum.Add($t) } }
    }
    $devBrand = Get-BrandHint ($cands -join ' ')

    $bestA = $null; $bestAlen = 0   # Tier A: full-name / series substring (most reliable)
    $bestB = $null; $bestBlen = 0   # Tier B: alphanumeric model-number token (e.g. C3930, E73130)
    $bestC = $null; $bestClen = 0   # Tier C: bare numeric model, gated by matching brand (e.g. iR-ADV 4945)
    foreach ($u in $UpIndex) {
        if ($u.Needle.Length -ge 4) {
            foreach ($h in $norms) {
                if ($h.Contains($u.Needle) -and $u.Needle.Length -gt $bestAlen) { $bestA = $u; $bestAlen = $u.Needle.Length }
            }
        }
        foreach ($ut in $u.Tokens) {
            foreach ($dt in $devTokens) {
                if ($ut.Length -gt $bestBlen -and (Test-TokenMatch $dt $ut)) { $bestB = $u; $bestBlen = $ut.Length }
            }
        }
        if ($devBrand -and $u.Brand -eq $devBrand) {
            foreach ($un in $u.NumTokens) {
                foreach ($dn in $devNum) {
                    if ($dn -eq $un -and $un.Length -gt $bestClen) { $bestC = $u; $bestClen = $un.Length }
                }
            }
        }
    }
    $hit = if ($bestA) { $bestA } elseif ($bestB) { $bestB } else { $bestC }
    if ($hit) { return [pscustomobject]@{ Status='UP Ready'; Match=("{0} {1}" -f $hit.Brand, $hit.Model); Brand=$hit.Brand } }
    return [pscustomobject]@{ Status='Not in list'; Match=''; Brand='' }
}

try {
    # Pre-index the UP list once: series-aware needle + model-number tokens (used by matcher).
    $UpIndex = foreach ($u in $UpList) {
        $needle = $u.Norm
        if ($u.Model -match '(?i)\bseries\b') {
            $needle = $needle -replace 'SERIES', ''
            if ($needle.EndsWith('00')) { $needle = $needle.Substring(0, $needle.Length - 2) }
        }
        [pscustomobject]@{ Brand = $u.Brand; Model = $u.Model; Needle = $needle; Tokens = (Get-ModelTokens $u.Model); NumTokens = (Get-NumTokens $u.Model) }
    }

    $State.Phase = 'expanding'; $State.Message = 'Expanding subnets...'
    $hosts = New-Object System.Collections.Generic.List[string]
    foreach ($cidr in $Cfg.Subnets) { foreach ($ip in (Expand-Cidr $cidr)) { [void]$hosts.Add($ip) } }
    $hosts = $hosts | Select-Object -Unique
    $State.Total = $hosts.Count
    if ($hosts.Count -eq 0) { $State.Message = 'No valid hosts to scan.'; $State.Running = $false; $State.Phase='done'; return }
    if ($hosts.Count -gt 70000) { $State.Message = 'Too many hosts (>70000). Narrow the subnets.'; $State.Running=$false; $State.Phase='done'; return }

    # ---- Phase 1: ICMP discovery (optional). Ping every address to find live hosts and, just
    # as importantly, to WAKE sleeping printers (the ping is what wakes them). The SNMP phase
    # then only probes hosts that are actually up. Much faster and more reliable on large,
    # sparse networks. Printers that block ICMP would be missed - turn this off for those sites.
    if ($Cfg.UseIcmp) {
        $State.Phase = 'discovery'; $State.Done = 0; $State.Found = 0
        $State.Message = ("Discovering live hosts (ICMP) across {0} addresses..." -f $hosts.Count)
        # NOTE: kept as a one-line string on purpose. A nested here-string would terminate
        # the manager here-string that contains this code.
        $pingText = 'param($Ip,$TimeoutMs,$Attempts,$PauseMs) $p = New-Object System.Net.NetworkInformation.Ping; for ($i = 0; $i -lt $Attempts; $i++) { try { $r = $p.Send($Ip, $TimeoutMs); if ($r -and $r.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) { return $Ip } } catch { }; if ($i -lt ($Attempts - 1)) { Start-Sleep -Milliseconds $PauseMs } }; return $null'
        $pingPoolSize = [Math]::Min(512, [Math]::Max([int]$Cfg.Concurrency, 256))
        $pPool = [runspacefactory]::CreateRunspacePool(1, $pingPoolSize); $pPool.Open()
        $pjobs = New-Object System.Collections.Generic.List[object]
        foreach ($ip in $hosts) {
            if ($State.Cancelled) { break }
            $pps = [powershell]::Create(); $pps.RunspacePool = $pPool
            [void]$pps.AddScript($pingText).AddArgument($ip).AddArgument([int]$Cfg.PingTimeoutMs).AddArgument([int]$Cfg.PingAttempts).AddArgument([int]$Cfg.PingPauseMs)
            $pjobs.Add([pscustomobject]@{ PS = $pps; Handle = $pps.BeginInvoke() })
        }
        $live = New-Object System.Collections.Generic.List[string]
        while ($pjobs.Count -gt 0) {
            if ($State.Cancelled) { break }
            $pdone = $pjobs | Where-Object { $_.Handle.IsCompleted }
            foreach ($j in $pdone) {
                $pr = $null
                try { $pr = $j.PS.EndInvoke($j.Handle) } catch { }
                $j.PS.Dispose(); [void]$pjobs.Remove($j)
                $State.Done = $State.Done + 1
                if ($pr -and $pr.Count -gt 0 -and $pr[0]) { [void]$live.Add([string]$pr[0]) }
            }
            $State.Message = ("Discovering live hosts (ICMP): {0} up so far..." -f $live.Count)
            if ($pjobs.Count -gt 0) { Start-Sleep -Milliseconds 80 }
            $State.ElapsedSec = [int]((Get-Date).ToUniversalTime() - $State.StartedUtc).TotalSeconds
        }
        foreach ($j in $pjobs) { try { $j.PS.Stop(); $j.PS.Dispose() } catch { } }
        $pPool.Close(); $pPool.Dispose()
        $hosts = @($live)
        if ($State.Cancelled) { $State.Running=$false; $State.Phase='cancelled'; $State.Message='Scan cancelled.'; return }
        if ($hosts.Count -eq 0) { $State.Message = 'No hosts answered ICMP. If these printers block ping, turn off ICMP discovery and rescan.'; $State.Running=$false; $State.Phase='done'; return }
    }

    $State.Phase = 'scanning'; $State.Done = 0; $State.Found = 0
    $State.Total = $hosts.Count
    $State.Message = ("SNMP scanning {0} host(s)..." -f $hosts.Count)
    $probe = [scriptblock]::Create($ProbeText)

    $pool = [runspacefactory]::CreateRunspacePool(1, [int]$Cfg.Concurrency)
    $pool.Open()
    $jobs = New-Object System.Collections.Generic.List[object]
    foreach ($ip in $hosts) {
        if ($State.Cancelled) { break }
        $ps = [powershell]::Create()
        $ps.RunspacePool = $pool
        [void]$ps.AddScript($ProbeText).AddArgument($ip).AddArgument($Cfg.Community).AddArgument([int]$Cfg.SnmpPort).AddArgument([int]$Cfg.TimeoutMs).AddArgument([int]$Cfg.Retries).AddArgument($ScalarOids).AddArgument($MacBaseOid)
        $jobs.Add([pscustomobject]@{ PS = $ps; Handle = $ps.BeginInvoke() })
    }

    while ($jobs.Count -gt 0) {
        if ($State.Cancelled) { break }
        $completed = $jobs | Where-Object { $_.Handle.IsCompleted }
        foreach ($j in $completed) {
            $res = $null
            try { $res = $j.PS.EndInvoke($j.Handle) } catch { }
            $j.PS.Dispose()
            [void]$jobs.Remove($j)
            $State.Done = $State.Done + 1
            if ($res -and $res.Count -gt 0) {
                $r = $res[0]
                if ($r -isnot [hashtable]) { continue }
                $sysDescr = [string]$r[$Oids.sysDescr]
                $sysName  = [string]$r[$Oids.sysName]
                $sysLoc   = [string]$r[$Oids.sysLocation]
                $sysCon   = [string]$r[$Oids.sysContact]
                # Pick the most model-like string. prtGeneralPrinterName is frequently renamed
                # by admins to a friendly label (e.g. "Front Desk Printer"), so prefer any
                # candidate that contains a digit before falling back to the friendly name.
                $sysSeg = (($sysDescr -split '[;,]')[0]).Trim()
                $modelCandidates = @([string]$r[$Oids.entModel], [string]$r[$Oids.hrDeviceDescr], $sysSeg, [string]$r[$Oids.prtName]) | Where-Object { $_ }
                $model = ($modelCandidates | Where-Object { $_ -match '\d' } | Select-Object -First 1)
                if (-not $model) { $model = ($modelCandidates | Select-Object -First 1) }
                if (-not $model) { $model = '' }
                $prtName  = [string]$r[$Oids.prtName]
                $serial   = [string]$r[$Oids.prtSerial]
                if (-not $serial) { $serial = [string]$r[$Oids.entSerial] }
                $pages    = $r[$Oids.pageCount]
                $hrDesc   = [string]$r[$Oids.hrDeviceDescr]

                # Printer detection. Primary, definitive signal: the device implements the
                # Printer-MIB (anything under 1.3.6.1.2.1.43), probed via GETNEXT in the worker.
                # This catches printers that don't populate the specific scalars below, while
                # cameras/switches/servers (no Printer-MIB) are excluded. We also accept any real
                # NON-NULL Printer-MIB scalar, then fall back to printer-ish text. We never use key
                # presence (a v2c GET returns null varbinds for absent OIDs) or entPhysicalSerialNum.
                $hasMib = [bool]$r['PrinterMib']
                $prtSerialVal = [string]$r[$Oids.prtSerial]   # printer-MIB serial only
                $isPrinter = $false
                if ($hasMib -or $prtName -or $prtSerialVal -or ($null -ne $pages)) {
                    $isPrinter = $true
                }
                if (-not $isPrinter) {
                    $blob = "$sysDescr $hrDesc $model".ToLower()
                    if ($blob -match 'printer|laserjet|officejet|deskjet|imagerunner|imageclass|ir-adv|bizhub|workcentre|versalink|altalink|ecosys|taskalfa|pagewide|jetdirect|copier|\bmfp\b') { $isPrinter = $true }
                }

                $up = Match-UniversalPrint $model $sysDescr $prtName $UpIndex
                if ($Cfg.PrintersOnly -and -not $isPrinter) { continue }

                # Derive manufacturer.
                $mfg = $up.Brand
                if (-not $mfg) {
                    $blob2 = "$sysDescr $model $prtName"
                    foreach ($b in 'Brother','Canon','Epson','Fujifilm','HP','Hewlett','Konica','Kyocera','Lexmark','Ricoh','Sharp','Toshiba','Xerox') {
                        if ($blob2 -match $b) { $mfg = ($b -replace 'Hewlett','HP'); break }
                    }
                }

                [void]$State.Results.Add([pscustomobject]@{
                    IP           = $r.IP
                    MAC          = [string]$r.MAC
                    IsPrinter    = $isPrinter
                    SnmpVer      = [string]$r['SnmpVersion']
                    Manufacturer = $mfg
                    Model        = $model
                    Serial       = $serial
                    Name         = $sysName
                    Location     = $sysLoc
                    Contact      = $sysCon
                    PageCount    = $(if ($null -ne $pages) { "$pages" } else { '' })
                    UPStatus     = $up.Status
                    UPMatch      = $up.Match
                    SysDescr     = $sysDescr
                })
                $State.Found = $State.Found + 1
            }
        }
        if ($jobs.Count -gt 0) { Start-Sleep -Milliseconds 120 }
        $State.ElapsedSec = [int]((Get-Date).ToUniversalTime() - $State.StartedUtc).TotalSeconds
    }

    foreach ($j in $jobs) { try { $j.PS.Stop(); $j.PS.Dispose() } catch { } }
    $pool.Close(); $pool.Dispose()
    $State.ElapsedSec = [int]((Get-Date).ToUniversalTime() - $State.StartedUtc).TotalSeconds
    $State.Phase = if ($State.Cancelled) { 'cancelled' } else { 'done' }
    $State.Message = if ($State.Cancelled) { 'Scan cancelled.' } else { ("Done. {0} device(s) found in {1}s." -f $State.Found, $State.ElapsedSec) }
}
catch {
    $State.Phase = 'error'; $State.Message = "Error: $($_.Exception.Message)"
}
finally {
    $State.Running = $false
}
'@

# ============================================================================
#  Web UI (single-quoted here-string => no PowerShell interpolation).
# ============================================================================
$Html = @'
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SNMP Printer Discovery</title>
<style>
  :root{--bg:#0f172a;--card:#1e293b;--ink:#e2e8f0;--mut:#94a3b8;--line:#334155;--acc:#38bdf8;--ok:#22c55e;--warn:#f59e0b;--bad:#64748b}
  *{box-sizing:border-box}
  body{margin:0;font:14px/1.45 -apple-system,Segoe UI,Roboto,Arial,sans-serif;background:var(--bg);color:var(--ink)}
  header{padding:16px 22px;border-bottom:1px solid var(--line);display:flex;align-items:baseline;gap:12px}
  header h1{font-size:18px;margin:0}
  header span{color:var(--mut);font-size:12px}
  .wrap{padding:18px 22px;display:grid;grid-template-columns:320px 1fr;gap:18px;align-items:start}
  .card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px}
  label{display:block;font-size:12px;color:var(--mut);margin:10px 0 4px}
  textarea,input,select{width:100%;background:#0b1220;border:1px solid var(--line);color:var(--ink);border-radius:7px;padding:8px;font:13px monospace}
  textarea{height:90px;resize:vertical}
  .row{display:flex;gap:8px}.row>div{flex:1}
  .chk{display:flex;align-items:center;gap:8px;margin-top:12px}.chk input{width:auto}
  button{cursor:pointer;border:0;border-radius:7px;padding:9px 14px;font-weight:600;font-size:13px}
  .go{background:var(--acc);color:#04293b;width:100%;margin-top:14px}
  .stop{background:#7f1d1d;color:#fff}.exp{background:#334155;color:#fff}
  .bar{height:8px;background:#0b1220;border-radius:6px;overflow:hidden;margin:12px 0 6px}
  .bar>i{display:block;height:100%;background:var(--acc);width:0}
  .stat{font-size:12px;color:var(--mut)}
  .toolbar{display:flex;gap:10px;align-items:center;margin-bottom:10px;flex-wrap:wrap}
  .toolbar input[type=text]{max-width:260px}
  table{width:100%;border-collapse:collapse;font-size:12.5px}
  th,td{text-align:left;padding:7px 9px;border-bottom:1px solid var(--line);white-space:nowrap}
  th{position:sticky;top:0;background:#16233b;cursor:pointer;user-select:none}
  td.desc{white-space:normal;max-width:340px;color:var(--mut)}
  .tablewrap{max-height:64vh;overflow:auto;border:1px solid var(--line);border-radius:10px}
  .pill{padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700}
  .p-ok{background:rgba(34,197,94,.15);color:#4ade80}
  .p-no{background:rgba(100,116,139,.2);color:#cbd5e1}
  .p-un{background:rgba(245,158,11,.15);color:#fbbf24}
  .muted{color:var(--mut)}
  .count{font-size:12px;color:var(--mut)}
</style>
</head>
<body>
<header><h1>SNMP Printer Discovery</h1><span id="upcount"></span><span>SNMP v2c &middot; local only</span></header>
<div class="wrap">
  <div class="card">
    <label>Subnets (one CIDR or IP per line)</label>
    <textarea id="subnets" placeholder="192.168.1.0/24&#10;10.0.10.0/24"></textarea>
    <div class="row">
      <div><label>Community</label><input id="community" value="public"></div>
      <div><label>SNMP port</label><input id="snmpPort" value="161"></div>
    </div>
    <div class="row">
      <div><label>Timeout (ms)</label><input id="timeout" value="600"></div>
      <div><label>Retries</label><input id="retries" value="1"></div>
    </div>
    <div class="row">
      <div><label>Concurrency</label><input id="concurrency" value="128"></div>
      <div><label>&nbsp;</label><button class="exp" id="detectBtn" style="width:100%">Use local subnets</button></div>
    </div>
    <div class="chk"><input type="checkbox" id="printersOnly" checked><label style="margin:0">Printers only</label></div>
    <div class="chk"><input type="checkbox" id="useIcmp" checked><label style="margin:0">ICMP discovery first (faster, wakes sleeping printers)</label></div>
    <div class="row">
      <div><label>Ping timeout (ms)</label><input id="pingTimeout" value="800"></div>
      <div><label>Ping attempts</label><input id="pingAttempts" value="2"></div>
    </div>
    <button class="go" id="scanBtn">Start scan</button>
    <div class="bar"><i id="barFill"></i></div>
    <div class="stat" id="statLine">Idle.</div>
    <div style="margin-top:12px;display:flex;gap:8px">
      <button class="stop" id="cancelBtn" style="flex:1" disabled>Cancel</button>
      <button class="exp" id="csvBtn" style="flex:1">Export CSV</button>
    </div>
    <div style="margin-top:14px;border-top:1px solid var(--line);padding-top:12px">
      <label>Diagnose one IP (ping + SNMP detail)</label>
      <div class="row">
        <div style="flex:2"><input id="diagIp" placeholder="192.168.1.50"></div>
        <div><button class="exp" id="diagBtn" style="width:100%">Test</button></div>
      </div>
      <pre id="diagOut" style="white-space:pre-wrap;font:11px/1.4 monospace;color:var(--mut);background:#0b1220;border:1px solid var(--line);border-radius:7px;padding:8px;max-height:240px;overflow:auto;margin-top:8px"></pre>
    </div>
  </div>

  <div class="card" style="padding:12px">
    <div class="toolbar">
      <input type="text" id="filter" placeholder="Filter results...">
      <label class="chk" style="margin:0"><input type="checkbox" id="onlyUP"> Only UP Ready</label>
      <span class="count" id="resCount"></span>
    </div>
    <div class="tablewrap">
      <table id="tbl">
        <thead><tr>
          <th data-k="IP">IP</th><th data-k="MAC">MAC</th><th data-k="SnmpVer">SNMP</th><th data-k="Manufacturer">Mfr</th>
          <th data-k="Model">Model</th><th data-k="Serial">Serial</th><th data-k="Name">Name</th>
          <th data-k="Location">Location</th><th data-k="PageCount">Pages</th>
          <th data-k="UPStatus">Universal Print</th><th data-k="SysDescr">sysDescr</th>
        </tr></thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>
  </div>
</div>

<script>
let DATA=[], sortKey='IP', sortDir=1, polling=null;
const $=id=>document.getElementById(id);
const esc=s=>(s==null?'':String(s)).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));

function pill(s){
  if(s==='UP Ready') return '<span class="pill p-ok">UP Ready</span>';
  if(s==='Not in list') return '<span class="pill p-no">Not in list</span>';
  return '<span class="pill p-un">'+esc(s||'Unknown')+'</span>';
}
function render(){
  const f=$('filter').value.toLowerCase();
  const onlyUP=$('onlyUP').checked;
  let rows=DATA.filter(r=>{
    if(onlyUP && r.UPStatus!=='UP Ready') return false;
    if(!f) return true;
    return JSON.stringify(r).toLowerCase().includes(f);
  });
  rows.sort((a,b)=>{
    let x=(a[sortKey]??''),y=(b[sortKey]??'');
    if(sortKey==='PageCount'){x=+x||0;y=+y||0;}
    return (x>y?1:x<y?-1:0)*sortDir;
  });
  $('tbody').innerHTML=rows.map(r=>`<tr>
    <td>${esc(r.IP)}</td><td>${esc(r.MAC)}</td><td>${esc(r.SnmpVer)}</td><td>${esc(r.Manufacturer)}</td>
    <td>${esc(r.Model)}</td><td>${esc(r.Serial)}</td><td>${esc(r.Name)}</td>
    <td>${esc(r.Location)}</td><td>${esc(r.PageCount)}</td>
    <td>${pill(r.UPStatus)} ${r.UPMatch?'<span class="muted">'+esc(r.UPMatch)+'</span>':''}</td>
    <td class="desc">${esc(r.SysDescr)}</td></tr>`).join('');
  $('resCount').textContent=rows.length+' shown / '+DATA.length+' found';
}
document.querySelectorAll('th').forEach(th=>th.onclick=()=>{
  const k=th.dataset.k; sortDir=(sortKey===k)?-sortDir:1; sortKey=k; render();
});
$('filter').oninput=render; $('onlyUP').onchange=render;

async function poll(){
  try{
    const s=await (await fetch('/api/status')).json();
    DATA=s.Results||[];
    const pct=s.Total?Math.round(100*s.Done/s.Total):0;
    $('barFill').style.width=pct+'%';
    $('statLine').textContent=(s.Message||'')+'  ('+s.Done+'/'+s.Total+', '+s.Found+' found, '+(s.ElapsedSec||0)+'s)';
    render();
    if(!s.Running){
      clearInterval(polling); polling=null;
      $('scanBtn').disabled=false; $('cancelBtn').disabled=true;
    }
  }catch(e){}
}
$('scanBtn').onclick=async()=>{
  const cfg={
    Subnets:$('subnets').value.split('\n').map(x=>x.trim()).filter(Boolean),
    Community:$('community').value||'public',
    SnmpPort:+$('snmpPort').value||161,
    TimeoutMs:+$('timeout').value||600,
    Retries:+$('retries').value||1,
    Concurrency:+$('concurrency').value||128,
    PrintersOnly:$('printersOnly').checked,
    UseIcmp:$('useIcmp').checked,
    PingTimeoutMs:+$('pingTimeout').value||800,
    PingAttempts:+$('pingAttempts').value||2
  };
  if(!cfg.Subnets.length){alert('Enter at least one subnet.');return;}
  $('scanBtn').disabled=true; $('cancelBtn').disabled=false;
  await fetch('/api/scan',{method:'POST',body:JSON.stringify(cfg)});
  if(polling)clearInterval(polling);
  polling=setInterval(poll,1000); poll();
};
$('cancelBtn').onclick=()=>fetch('/api/cancel',{method:'POST'});
$('diagBtn').onclick=async()=>{
  const ip=$('diagIp').value.trim();
  if(!ip){alert('Enter an IP to diagnose.');return;}
  $('diagOut').textContent='Testing '+ip+' ...';
  const body={Ip:ip,Community:$('community').value||'public',SnmpPort:+$('snmpPort').value||161,TimeoutMs:+$('timeout').value||800,Retries:+$('retries').value||1};
  try{
    const r=await (await fetch('/api/diag',{method:'POST',body:JSON.stringify(body)})).json();
    $('diagOut').textContent=JSON.stringify(r,null,2);
  }catch(e){$('diagOut').textContent='Error: '+e;}
};
$('detectBtn').onclick=async()=>{
  const r=await (await fetch('/api/local')).json();
  $('subnets').value=(r.Subnets||[]).join('\n');
};
$('csvBtn').onclick=()=>{
  if(!DATA.length){alert('No results to export.');return;}
  const cols=['IP','MAC','SnmpVer','Manufacturer','Model','Serial','Name','Location','Contact','PageCount','UPStatus','UPMatch','SysDescr'];
  const q=v=>'"'+String(v??'').replace(/"/g,'""')+'"';
  const csv=[cols.join(',')].concat(DATA.map(r=>cols.map(c=>q(r[c])).join(','))).join('\r\n');
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv'}));
  a.download='snmp-scan-'+new Date().toISOString().slice(0,19).replace(/[:T]/g,'-')+'.csv';
  a.click();
};
fetch('/api/upcount').then(r=>r.json()).then(j=>{$('upcount').textContent=j.Count+' UP-ready models loaded';});
fetch('/api/local').then(r=>r.json()).then(r=>{if(!$('subnets').value)$('subnets').value=(r.Subnets||[]).join('\n');});
</script>
</body>
</html>
'@

# ============================================================================
#  Helpers on the HTTP side
# ============================================================================
function Get-LocalSubnets {
    $subnets = New-Object System.Collections.Generic.List[string]
    try {
        Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop |
            Where-Object { $_.PrefixLength -ge 8 -and $_.PrefixLength -le 30 -and $_.IPAddress -notmatch '^(127\.|169\.254\.)' } |
            ForEach-Object {
                $ip = $_.IPAddress; $pfx = $_.PrefixLength
                $b = ([System.Net.IPAddress]::Parse($ip)).GetAddressBytes()
                $ipInt = [BitConverter]::ToUInt32([byte[]]($b[3..0]), 0)
                $mask = [uint32]((0xFFFFFFFFL -shl (32 - $pfx)) -band 0xFFFFFFFFL)
                $net = [uint32]($ipInt -band $mask)
                $nb = [BitConverter]::GetBytes([uint32]$net)
                $subnets.Add(("{0}.{1}.{2}.{3}/{4}" -f $nb[3], $nb[2], $nb[1], $nb[0], $pfx))
            }
    } catch {
        # Fallback for older systems without Get-NetIPAddress.
        try {
            foreach ($ipObj in ([System.Net.Dns]::GetHostAddresses([System.Net.Dns]::GetHostName()))) {
                if ($ipObj.AddressFamily -ne 'InterNetwork') { continue }
                $ip = $ipObj.IPAddressToString
                if ($ip -match '^(127\.|169\.254\.)') { continue }
                $subnets.Add(($ip -replace '\.\d+$', '.0') + '/24')
            }
        } catch { }
    }
    return ($subnets | Select-Object -Unique)
}

function Invoke-Diagnostic($ip, $community, $port, $timeoutMs, $retries) {
    # Single-IP diagnostic: ping (main scope) + a full probe with diagnostic detail.
    $ping = New-Object System.Collections.Generic.List[string]
    $pinger = New-Object System.Net.NetworkInformation.Ping
    foreach ($i in 1..3) {
        try {
            $r = $pinger.Send($ip, 1500)
            if ($r.Status -eq 'Success') { $ping.Add(("attempt {0}: reply in {1} ms" -f $i, $r.RoundtripTime)) }
            else { $ping.Add(("attempt {0}: {1}" -f $i, $r.Status)) }
        } catch { $ping.Add(("attempt {0}: error" -f $i)) }
        Start-Sleep -Milliseconds 200
    }

    $scalarOids = @('1.3.6.1.2.1.1.1.0','1.3.6.1.2.1.1.5.0','1.3.6.1.2.1.1.6.0','1.3.6.1.2.1.1.4.0','1.3.6.1.2.1.47.1.1.1.1.13.1','1.3.6.1.2.1.47.1.1.1.1.11.1','1.3.6.1.2.1.43.5.1.1.16.1','1.3.6.1.2.1.43.5.1.1.17.1','1.3.6.1.2.1.25.3.2.1.3.1','1.3.6.1.2.1.43.10.2.1.4.1.1')
    $macBase = '1.3.6.1.2.1.2.2.1.6'

    $snmp = $null
    try {
        $rs = [runspacefactory]::CreateRunspace(); $rs.Open()
        $ps = [powershell]::Create(); $ps.Runspace = $rs
        [void]$ps.AddScript($ProbeText).AddArgument($ip).AddArgument([string]$community).AddArgument([int]$port).AddArgument([int]$timeoutMs).AddArgument([int]$retries).AddArgument($scalarOids).AddArgument($macBase).AddArgument($true)
        $res = $ps.Invoke()
        $ps.Dispose(); $rs.Dispose()
        if ($res -and $res.Count -gt 0 -and $res[0] -is [hashtable]) {
            $h = $res[0]
            if ($h.ContainsKey('Diag')) { $snmp = $h.Diag } else { $snmp = @{ Note = 'Probe returned no diagnostic block.' } }
        } else {
            $snmp = @{ Note = 'No SNMP response (v2c or v1) to sysDescr. SNMP may be disabled, the community may be wrong, or UDP 161 is blocked.' }
        }
    } catch {
        $snmp = @{ Error = "$($_.Exception.Message)" }
    }

    return [ordered]@{ IP = $ip; Community = $community; Ping = $ping.ToArray(); Snmp = $snmp }
}

function Start-Scan($cfg) {
    if ($script:State.Running) { return }
    # Reset state.
    $script:State.Results.Clear()
    $script:State.Running = $true
    $script:State.Cancelled = $false
    $script:State.Done = 0
    $script:State.Total = 0
    $script:State.Found = 0
    $script:State.Phase = 'starting'
    $script:State.Message = 'Starting...'
    $script:State.StartedUtc = (Get-Date).ToUniversalTime()

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'MTA'
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('State', $script:State)
    $rs.SessionStateProxy.SetVariable('UpList', $script:UpList)
    $rs.SessionStateProxy.SetVariable('ProbeText', $ProbeText)
    $rs.SessionStateProxy.SetVariable('Cfg', $cfg)
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($ManagerText)
    [void]$ps.BeginInvoke()
    $script:ScanPS = $ps
    $script:ScanRS = $rs
}

function ConvertTo-StatusJson {
    $snapshot = @($script:State.Results.ToArray())
    $obj = [ordered]@{
        Running    = [bool]$script:State.Running
        Phase      = $script:State.Phase
        Done       = [int]$script:State.Done
        Total      = [int]$script:State.Total
        Found      = [int]$script:State.Found
        ElapsedSec = [int]$script:State.ElapsedSec
        Message    = [string]$script:State.Message
        Results    = $snapshot
    }
    return ($obj | ConvertTo-Json -Depth 5 -Compress)
}

# ============================================================================
#  Minimal loopback HTTP server (TcpListener => no admin / no URL ACL)
# ============================================================================
function Send-Http($stream, [int]$code, [string]$ctype, [byte[]]$body) {
    $status = @{200='OK';404='Not Found';400='Bad Request';500='Server Error'}[$code]
    $head = "HTTP/1.1 $code $status`r`nContent-Type: $ctype`r`nContent-Length: $($body.Length)`r`nConnection: close`r`nCache-Control: no-store`r`n`r`n"
    $hb = [System.Text.Encoding]::ASCII.GetBytes($head)
    $stream.Write($hb, 0, $hb.Length)
    if ($body.Length) { $stream.Write($body, 0, $body.Length) }
    $stream.Flush()
}
function Send-Text($stream, [int]$code, [string]$ctype, [string]$text) {
    Send-Http $stream $code $ctype ([System.Text.Encoding]::UTF8.GetBytes($text))
}

# Bind to loopback, auto-incrementing the port if needed.
$listener = $null
for ($p = $Port; $p -lt ($Port + 25); $p++) {
    try {
        $listener = New-Object System.Net.Sockets.TcpListener ([System.Net.IPAddress]::Loopback), $p
        $listener.Start()
        $Port = $p
        break
    } catch { $listener = $null }
}
if (-not $listener) { throw "Could not bind a loopback port near $Port." }

$url = "http://127.0.0.1:$Port/"
Write-Host ""
Write-Host "  SNMP Printer Discovery is running at:  $url" -ForegroundColor Cyan
Write-Host "  Press Ctrl+C in this window to stop."         -ForegroundColor DarkGray
Write-Host ""
if (-not $NoBrowser) { try { Start-Process $url | Out-Null } catch { } }

try {
    while ($true) {
        # Poll instead of a blocking Accept so Ctrl+C stays responsive.
        if (-not $listener.Pending()) { Start-Sleep -Milliseconds 100; continue }
        $client = $listener.AcceptTcpClient()
        try {
            $client.NoDelay = $true
            $ns = $client.GetStream()
            $ns.ReadTimeout = 15000

            # Read headers (up to CRLFCRLF).
            $buf = New-Object System.Collections.Generic.List[byte]
            $tmp = New-Object byte[] 4096
            $headerEnd = -1
            while ($headerEnd -lt 0) {
                $n = $ns.Read($tmp, 0, $tmp.Length)
                if ($n -le 0) { break }
                for ($x = 0; $x -lt $n; $x++) { $buf.Add($tmp[$x]) }
                $arr = $buf.ToArray()
                for ($x = 0; $x -lt $arr.Length - 3; $x++) {
                    if ($arr[$x] -eq 13 -and $arr[$x+1] -eq 10 -and $arr[$x+2] -eq 13 -and $arr[$x+3] -eq 10) { $headerEnd = $x; break }
                }
                if ($buf.Count -gt 1048576) { break }
            }
            $all = $buf.ToArray()
            if ($headerEnd -lt 0) { $client.Close(); continue }
            $headerText = [System.Text.Encoding]::ASCII.GetString($all, 0, $headerEnd)
            $lines = $headerText -split "`r`n"
            $reqLine = $lines[0]
            $parts = $reqLine -split ' '
            $method = $parts[0]; $path = $parts[1]

            # Read body if Content-Length present.
            $clen = 0
            foreach ($l in $lines) { if ($l -match '^(?i)Content-Length:\s*(\d+)') { $clen = [int]$Matches[1] } }
            $bodyStart = $headerEnd + 4
            $body = ''
            if ($clen -gt 0) {
                $have = $all.Length - $bodyStart
                $bodyBytes = New-Object System.Collections.Generic.List[byte]
                if ($have -gt 0) { for ($x = $bodyStart; $x -lt $all.Length; $x++) { $bodyBytes.Add($all[$x]) } }
                while ($bodyBytes.Count -lt $clen) {
                    $n = $ns.Read($tmp, 0, [Math]::Min($tmp.Length, $clen - $bodyBytes.Count))
                    if ($n -le 0) { break }
                    for ($x = 0; $x -lt $n; $x++) { $bodyBytes.Add($tmp[$x]) }
                }
                $body = [System.Text.Encoding]::UTF8.GetString($bodyBytes.ToArray())
            }

            # ---- Routes ----
            switch -Regex ($path) {
                '^/$'              { Send-Text $ns 200 'text/html; charset=utf-8' $Html; break }
                '^/api/upcount'    { Send-Text $ns 200 'application/json' ("{`"Count`":$($script:UpList.Count)}"); break }
                '^/api/local'      {
                    $subs = @(Get-LocalSubnets)
                    Send-Text $ns 200 'application/json' (@{ Subnets = $subs } | ConvertTo-Json -Compress)
                    break
                }
                '^/api/status'     { Send-Text $ns 200 'application/json' (ConvertTo-StatusJson); break }
                '^/api/scan'       {
                    if ($method -eq 'POST') {
                        try {
                            $cfg = $body | ConvertFrom-Json
                            $h = @{
                                Subnets       = @($cfg.Subnets)
                                Community     = [string]$cfg.Community
                                SnmpPort      = [int]$cfg.SnmpPort
                                TimeoutMs     = [int]$cfg.TimeoutMs
                                Retries       = [int]$cfg.Retries
                                Concurrency   = [int]$cfg.Concurrency
                                PrintersOnly  = [bool]$cfg.PrintersOnly
                                UseIcmp       = [bool]$cfg.UseIcmp
                                PingTimeoutMs = $(if ($cfg.PingTimeoutMs) { [int]$cfg.PingTimeoutMs } else { 800 })
                                PingAttempts  = $(if ($cfg.PingAttempts)  { [int]$cfg.PingAttempts }  else { 2 })
                                PingPauseMs   = 250
                            }
                            Start-Scan $h
                            Send-Text $ns 200 'application/json' '{"ok":true}'
                        } catch {
                            Send-Text $ns 400 'application/json' (@{ ok = $false; error = "$($_.Exception.Message)" } | ConvertTo-Json -Compress)
                        }
                    } else { Send-Text $ns 400 'application/json' '{"ok":false}' }
                    break
                }
                '^/api/cancel'     { $script:State.Cancelled = $true; Send-Text $ns 200 'application/json' '{"ok":true}'; break }
                '^/api/diag'       {
                    if ($method -eq 'POST') {
                        try {
                            $d = $body | ConvertFrom-Json
                            $ip = ([string]$d.Ip).Trim()
                            if (-not $ip) { Send-Text $ns 400 'application/json' '{"error":"No IP provided"}'; break }
                            $community = if ($d.Community) { [string]$d.Community } else { 'public' }
                            $port = if ($d.SnmpPort) { [int]$d.SnmpPort } else { 161 }
                            $tmo  = if ($d.TimeoutMs) { [int]$d.TimeoutMs } else { 800 }
                            $ret  = if ($d.Retries)   { [int]$d.Retries }   else { 1 }
                            $result = Invoke-Diagnostic $ip $community $port $tmo $ret
                            Send-Text $ns 200 'application/json' ($result | ConvertTo-Json -Depth 6)
                        } catch {
                            Send-Text $ns 400 'application/json' (@{ error = "$($_.Exception.Message)" } | ConvertTo-Json -Compress)
                        }
                    } else { Send-Text $ns 400 'application/json' '{"error":"POST required"}' }
                    break
                }
                default            { Send-Text $ns 404 'text/plain' 'Not found'; break }
            }
        } catch {
            # Ignore per-connection errors; keep serving.
        } finally {
            try { $client.Close() } catch { }
        }
    }
} finally {
    try { $listener.Stop() } catch { }
    if ($script:ScanPS) { try { $script:ScanPS.Dispose() } catch { } }
    if ($script:ScanRS) { try { $script:ScanRS.Dispose() } catch { } }
}
