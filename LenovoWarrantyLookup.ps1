#Requires -Version 5.1
<#
    LenovoWarrantyLookup.ps1

    Paste a batch of Lenovo serial numbers, get back the main device warranty
    end date for each one, in the same order, ready to paste into Excel.

    The PARTS tab in the masthead switches to a second section: type one
    serial and it returns the Lenovo part numbers for that machine, narrowed
    to whichever of Lenovo's own commodities (LCD ASSEMBLIES, SYSTEM BOARDS,
    ...) you pick from the dropdown.

    Launch it with "Lenovo Warranty Lookup.cmd", or run this file directly with
    powershell -ExecutionPolicy Bypass -File .\LenovoWarrantyLookup.ps1

    Visual treatment is deliberately brutalist: hard edges, heavy rules, solid
    offset shadows, monospace data, no gradients or rounded corners. The palette
    is taken from the project logo - crimson, magenta and near black navy.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
Import-Module (Join-Path $here 'LenovoWarranty.psm1') -Force


# --------------------------------------------------------------------------
#  Palette - straight off the logo
# --------------------------------------------------------------------------
$crimson = [System.Drawing.Color]::FromArgb(225, 11, 46)    # primary
$magenta = [System.Drawing.Color]::FromArgb(255, 15, 107)   # accent
$navy    = [System.Drawing.Color]::FromArgb(20, 20, 45)     # ink / rules
$bone    = [System.Drawing.Color]::FromArgb(245, 244, 240)  # page
$paper   = [System.Drawing.Color]::White
$ghost   = [System.Drawing.Color]::FromArgb(168, 168, 178)  # disabled

$BORDER  = 3    # rule weight
$DROP    = 5    # hard shadow offset

# Segoe UI Black is the heaviest face shipped with Windows; Consolas carries
# all the data so serials line up in a column the way they do in Excel.
$fontTitle = New-Object System.Drawing.Font('Segoe UI Black', 17)
$fontLabel = New-Object System.Drawing.Font('Consolas', 10, [System.Drawing.FontStyle]::Bold)
$fontBtn   = New-Object System.Drawing.Font('Consolas', 9.5, [System.Drawing.FontStyle]::Bold)
$fontMono  = New-Object System.Drawing.Font('Consolas', 10)
$fontHead  = New-Object System.Drawing.Font('Consolas', 9.5, [System.Drawing.FontStyle]::Bold)
$fontSub   = New-Object System.Drawing.Font('Consolas', 9)


# --------------------------------------------------------------------------
#  Helpers
# --------------------------------------------------------------------------
function New-BorderBox {
    <#  A solid navy panel used as a thick rule around whatever is docked in it. #>
    param($X, $Y, $W, $H, [string]$Anchor)

    $p           = New-Object System.Windows.Forms.Panel
    $p.Location  = New-Object System.Drawing.Point($X, $Y)
    $p.Size      = New-Object System.Drawing.Size($W, $H)
    $p.BackColor = $navy
    $p.Padding   = New-Object System.Windows.Forms.Padding($BORDER)
    if ($Anchor) { $p.Anchor = $Anchor }
    return $p
}

function New-BrutalButton {
    <#
        A flat block with a heavy rule and a solid offset shadow behind it.
        Returns the button; the shadow panel rides along in .Tag so the caller
        can add both and keep them in step.
    #>
    param(
        [string] $Text,
        [int]    $X,
        [int]    $Width,
        [System.Drawing.Color] $Fill,
        [System.Drawing.Color] $Ink
    )

    $shadow           = New-Object System.Windows.Forms.Panel
    $shadow.Location  = New-Object System.Drawing.Point(($X + $DROP), (10 + $DROP))
    $shadow.Size      = New-Object System.Drawing.Size($Width, 36)
    $shadow.BackColor = $navy

    $b           = New-Object System.Windows.Forms.Button
    $b.Text      = $Text
    $b.Location  = New-Object System.Drawing.Point($X, 10)
    $b.Size      = New-Object System.Drawing.Size($Width, 36)
    $b.FlatStyle = 'Flat'
    $b.Font      = $fontBtn
    $b.BackColor = $Fill
    $b.ForeColor = $Ink
    $b.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $b.FlatAppearance.BorderSize  = $BORDER
    $b.FlatAppearance.BorderColor = $navy
    $b.FlatAppearance.MouseOverBackColor = $magenta
    $b.FlatAppearance.MouseDownBackColor = $navy
    $b.TabStop   = $true

    # Remember the resting colours so enable/disable can restore them.
    $b.Tag = [pscustomobject]@{ Shadow = $shadow; Fill = $Fill; Ink = $Ink }

    # Pressing the block drives it into its own shadow.
    $b.Add_MouseDown({
        $this.Left += $DROP
        $this.Top  += $DROP
    })
    $b.Add_MouseUp({
        $this.Left -= $DROP
        $this.Top  -= $DROP
    })
    $b.Add_MouseEnter({ if ($this.Enabled) { $this.ForeColor = [System.Drawing.Color]::White } })
    $b.Add_MouseLeave({ if ($this.Enabled) { $this.ForeColor = $this.Tag.Ink } })

    return $b
}

function New-BrutalGrid {
    <#
        A results grid in the house style: navy header block, hard single
        rules, bone zebra rows, magenta selection. Columns come in as
        @{ N = name; H = header; W = width } and one of them can stretch.
    #>
    param([object[]] $Columns, [string] $FillColumn)

    $g                           = New-Object System.Windows.Forms.DataGridView
    $g.Dock                      = 'Fill'
    $g.ReadOnly                  = $true
    $g.AllowUserToAddRows        = $false
    $g.AllowUserToDeleteRows     = $false
    $g.AllowUserToResizeRows     = $false
    $g.RowHeadersVisible         = $false
    $g.SelectionMode             = 'FullRowSelect'
    $g.MultiSelect               = $true
    $g.BorderStyle               = 'None'
    $g.BackgroundColor           = $paper
    $g.GridColor                 = $navy
    $g.CellBorderStyle           = 'Single'
    $g.ColumnHeadersBorderStyle  = 'Single'
    $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersHeightSizeMode = 'DisableResizing'
    $g.ColumnHeadersHeight       = 34
    $g.RowTemplate.Height        = 27

    $g.ColumnHeadersDefaultCellStyle.BackColor = $navy
    $g.ColumnHeadersDefaultCellStyle.ForeColor = $paper
    $g.ColumnHeadersDefaultCellStyle.Font      = $fontHead
    $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = $navy
    $g.ColumnHeadersDefaultCellStyle.SelectionForeColor = $paper
    $g.ColumnHeadersDefaultCellStyle.Padding   = New-Object System.Windows.Forms.Padding(6, 0, 0, 0)

    $g.DefaultCellStyle.Font               = $fontMono
    $g.DefaultCellStyle.ForeColor          = $navy
    $g.DefaultCellStyle.BackColor          = $paper
    $g.DefaultCellStyle.SelectionBackColor = $magenta
    $g.DefaultCellStyle.SelectionForeColor = $paper
    $g.DefaultCellStyle.Padding            = New-Object System.Windows.Forms.Padding(6, 0, 0, 0)
    $g.AlternatingRowsDefaultCellStyle.BackColor = $bone
    $g.AlternatingRowsDefaultCellStyle.SelectionBackColor = $magenta

    foreach ($spec in $Columns) {
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.Name       = $spec.N
        $col.HeaderText = $spec.H
        $col.Width      = $spec.W
        [void]$g.Columns.Add($col)
    }
    if ($FillColumn) { $g.Columns[$FillColumn].AutoSizeMode = 'Fill' }

    return $g
}

function Set-BlockEnabled {
    <#  Flat buttons ignore their own disabled styling, so drive it by hand. #>
    param($Button, [bool] $On)

    $Button.Enabled = $On
    if ($On) {
        $Button.BackColor = $Button.Tag.Fill
        $Button.ForeColor = $Button.Tag.Ink
        $Button.FlatAppearance.BorderColor = $navy
        $Button.Tag.Shadow.BackColor = $navy
    } else {
        $Button.BackColor = $bone
        $Button.ForeColor = $ghost
        $Button.FlatAppearance.BorderColor = $ghost
        $Button.Tag.Shadow.BackColor = $bone
    }
}


# --------------------------------------------------------------------------
#  Window
# --------------------------------------------------------------------------
$form               = New-Object System.Windows.Forms.Form
$form.Text          = 'LENOVO BATCH WARRANTY LOOKUP'
$form.Size          = New-Object System.Drawing.Size(1120, 760)
$form.MinimumSize   = New-Object System.Drawing.Size(1100, 640)
$form.StartPosition = 'CenterScreen'
$form.BackColor     = $bone
$form.Font          = $fontMono


# ---- masthead ----
$mast           = New-Object System.Windows.Forms.Panel
$mast.Location  = New-Object System.Drawing.Point(0, 0)
$mast.Size      = New-Object System.Drawing.Size(1120, 92)
$mast.Anchor    = 'Top,Left,Right'
$mast.BackColor = $navy
$form.Controls.Add($mast)

$mastTitle           = New-Object System.Windows.Forms.Label
$mastTitle.Text      = 'WARRANTY LOOKUP'
$mastTitle.Font      = $fontTitle
$mastTitle.ForeColor = $paper
$mastTitle.AutoSize  = $true
$mastTitle.BackColor = [System.Drawing.Color]::Transparent
$mastTitle.Location  = New-Object System.Drawing.Point(26, 18)
$mast.Controls.Add($mastTitle)

$mastSub           = New-Object System.Windows.Forms.Label
$mastSub.Text      = 'LENOVO // BATCH // MAIN DEVICE WARRANTY ONLY'
$mastSub.Font      = $fontSub
$mastSub.ForeColor = $magenta
$mastSub.AutoSize  = $true
$mastSub.BackColor = [System.Drawing.Color]::Transparent
$mastSub.Location  = New-Object System.Drawing.Point(29, 56)
$mast.Controls.Add($mastSub)

# Author credit, hugging the right edge of the masthead where the placeholder
# mark used to sit. Repositioned on resize since the masthead stretches with
# the window (Anchor alone won't hug the right edge for an AutoSize label).
$mastCredit           = New-Object System.Windows.Forms.Label
$mastCredit.Text      = 'CREATED BY AIDEN ORTEGA'
$mastCredit.Font      = $fontSub
$mastCredit.ForeColor = $magenta
$mastCredit.AutoSize  = $true
$mastCredit.BackColor = [System.Drawing.Color]::Transparent
$mast.Controls.Add($mastCredit)

$positionCredit = {
    $mastCredit.Location = New-Object System.Drawing.Point(
        ($mast.ClientSize.Width - $mastCredit.PreferredSize.Width - 26), 40)
}
$mast.Add_Resize($positionCredit)
& $positionCredit

# Section switch, sitting between the title and the credit. Two blocks in
# the masthead's own ink: the live one is knocked out to paper.
function New-ModeTab {
    param([string] $Text, [int] $X, [int] $Width)

    $b           = New-Object System.Windows.Forms.Button
    $b.Text      = $Text
    $b.Location  = New-Object System.Drawing.Point($X, 28)
    $b.Size      = New-Object System.Drawing.Size($Width, 36)
    $b.FlatStyle = 'Flat'
    $b.Font      = $fontBtn
    $b.BackColor = $navy
    $b.ForeColor = $paper
    $b.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $b.TabStop   = $false
    $b.FlatAppearance.BorderSize  = $BORDER
    $b.FlatAppearance.BorderColor = $paper
    $b.FlatAppearance.MouseOverBackColor = $magenta
    $b.FlatAppearance.MouseDownBackColor = $crimson
    return $b
}

$tabWarranty = New-ModeTab -Text 'WARRANTY' -X 420 -Width 132
$tabParts    = New-ModeTab -Text 'PARTS'    -X 566 -Width 110
$mast.Controls.Add($tabWarranty)
$mast.Controls.Add($tabParts)

# Crimson rule under the masthead.
$mastRule           = New-Object System.Windows.Forms.Panel
$mastRule.Location  = New-Object System.Drawing.Point(0, 92)
$mastRule.Size      = New-Object System.Drawing.Size(1120, 6)
$mastRule.Anchor    = 'Top,Left,Right'
$mastRule.BackColor = $crimson
$form.Controls.Add($mastRule)


# --------------------------------------------------------------------------
#  Split: serials on the left, results on the right
# --------------------------------------------------------------------------
$split                  = New-Object System.Windows.Forms.SplitContainer
$split.Location         = New-Object System.Drawing.Point(22, 120)
$split.Size             = New-Object System.Drawing.Size(1064, 520)
$split.Anchor           = 'Top,Left,Right,Bottom'
$split.SplitterWidth    = 14
$split.BackColor        = $bone
$split.Panel1.BackColor = $bone
$split.Panel2.BackColor = $bone
$form.Controls.Add($split)
$split.SplitterDistance = 320

# ---- left: serials and their material numbers, side by side ----
# Two columns pasted out of Excel: line N of the material box is the
# material number of line N of the serial box. Each material number sets
# that serial's machine type, from material-types.csv.
$script:MaterialTypes = [ordered]@{}
try { $script:MaterialTypes = Get-LenovoMaterialType } catch { }

function New-InputColumn {
    <#  A label over a ruled, multi-line paste box. Returns the text box. #>
    param([string] $Title, [int] $X, [int] $W, [string] $Anchor)

    $lbl           = New-Object System.Windows.Forms.Label
    $lbl.Text      = $Title
    $lbl.Font      = $fontLabel
    $lbl.ForeColor = $navy
    $lbl.AutoSize  = $true
    $lbl.Location  = New-Object System.Drawing.Point($X, 0)
    $split.Panel1.Controls.Add($lbl)

    $box = New-BorderBox -X $X -Y 24 -W $W -H 420 -Anchor $Anchor
    $split.Panel1.Controls.Add($box)

    $tb               = New-Object System.Windows.Forms.TextBox
    $tb.Multiline     = $true
    $tb.ScrollBars    = 'Vertical'
    $tb.AcceptsReturn = $true
    $tb.WordWrap      = $false      # one line per row, or the columns drift apart
    $tb.BorderStyle   = 'None'
    $tb.Font          = $fontMono
    $tb.BackColor     = $paper
    $tb.ForeColor     = $navy
    $tb.Dock          = 'Fill'
    $box.Controls.Add($tb)
    return $tb
}

$txtIn  = New-InputColumn -Title 'SERIAL NUMBER'   -X 0   -W 150 -Anchor 'Top,Left,Bottom'
$txtMat = New-InputColumn -Title 'MATERIAL NUMBER' -X 158 -W 156 -Anchor 'Top,Left,Right,Bottom'
$txtMat.CharacterCasing = 'Upper'

$lblCount           = New-Object System.Windows.Forms.Label
$lblCount.Text      = '0 SERIALS'
$lblCount.Font      = $fontSub
$lblCount.ForeColor = $navy
$lblCount.AutoSize  = $true
$lblCount.Location  = New-Object System.Drawing.Point(0, 452)
$lblCount.Anchor    = 'Left,Bottom'
$split.Panel1.Controls.Add($lblCount)

# What still needs fixing before the upload: no type, unknown material
# numbers, or columns of different lengths.
$lblCheck           = New-Object System.Windows.Forms.Label
$lblCheck.Text      = ''
$lblCheck.Font      = $fontSub
$lblCheck.ForeColor = $magenta
$lblCheck.AutoSize  = $true
$lblCheck.MaximumSize = New-Object System.Drawing.Size(314, 0)    # one problem per line, wrapped if long
$lblCheck.Location  = New-Object System.Drawing.Point(0, 470)
$lblCheck.Anchor    = 'Left,Bottom'
$split.Panel1.Controls.Add($lblCheck)

# ---- right ----
$lblOut           = New-Object System.Windows.Forms.Label
$lblOut.Text      = 'RESULTS'
$lblOut.Font      = $fontLabel
$lblOut.ForeColor = $navy
$lblOut.AutoSize  = $true
$lblOut.Location  = New-Object System.Drawing.Point(0, 0)
$split.Panel2.Controls.Add($lblOut)

$gridBox = New-BorderBox -X 0 -Y 24 -W 726 -H 468 -Anchor 'Top,Left,Right,Bottom'
$split.Panel2.Controls.Add($gridBox)

$grid = New-BrutalGrid -FillColumn 'Product' -Columns @(
    @{ N = 'Serial';      H = 'SERIAL';   W = 112 },
    @{ N = 'WarrantyEnd'; H = 'ENDS';     W = 114 },
    @{ N = 'Status';      H = 'STATUS';   W = 92  },
    @{ N = 'Product';     H = 'PRODUCT';  W = 240 },
    @{ N = 'Note';        H = 'COVERAGE'; W = 214 }
)
$gridBox.Controls.Add($grid)


# --------------------------------------------------------------------------
#  Control bar
# --------------------------------------------------------------------------
$barRule           = New-Object System.Windows.Forms.Panel
$barRule.Location  = New-Object System.Drawing.Point(22, 652)
$barRule.Size      = New-Object System.Drawing.Size(1064, $BORDER)
$barRule.Anchor    = 'Left,Right,Bottom'
$barRule.BackColor = $navy
$form.Controls.Add($barRule)

$bar           = New-Object System.Windows.Forms.Panel
$bar.Location  = New-Object System.Drawing.Point(22, 662)
$bar.Size      = New-Object System.Drawing.Size(1064, 58)
$bar.Anchor    = 'Left,Right,Bottom'
$bar.BackColor = $bone
$form.Controls.Add($bar)

# Two steps through Lenovo's own batch page: MAKE FILE writes the upload
# file, LOAD RESULTS reads back what its Export Results button saved.
$btnMakeFile  = New-BrutalButton -Text 'MAKE FILE'    -X 0   -Width 118 -Fill $crimson -Ink $paper
$btnLoad      = New-BrutalButton -Text 'LOAD RESULTS' -X 132 -Width 142 -Fill $crimson -Ink $paper
$btnCopyDates = New-BrutalButton -Text 'COPY DATES'   -X 288 -Width 124 -Fill $magenta -Ink $paper
$btnCopyTable = New-BrutalButton -Text 'COPY TABLE'   -X 426 -Width 124 -Fill $paper   -Ink $navy
$btnSaveCsv   = New-BrutalButton -Text 'SAVE CSV'     -X 564 -Width 104 -Fill $paper   -Ink $navy
$btnClear     = New-BrutalButton -Text 'CLEAR'        -X 682 -Width  80 -Fill $paper   -Ink $navy

foreach ($b in @($btnMakeFile, $btnLoad, $btnCopyDates, $btnCopyTable, $btnSaveCsv, $btnClear)) {
    $bar.Controls.Add($b.Tag.Shadow)
    $bar.Controls.Add($b)
    $b.BringToFront()
}

$lblFmt           = New-Object System.Windows.Forms.Label
$lblFmt.Text      = 'FORMAT'
$lblFmt.Font      = $fontSub
$lblFmt.ForeColor = $navy
$lblFmt.AutoSize  = $true
$lblFmt.Location  = New-Object System.Drawing.Point(780, 21)
$bar.Controls.Add($lblFmt)

$fmtBox = New-BorderBox -X 834 -Y 10 -W 124 -H 30
$bar.Controls.Add($fmtBox)

$cboFmt                = New-Object System.Windows.Forms.ComboBox
$cboFmt.DropDownStyle  = 'DropDownList'
$cboFmt.FlatStyle      = 'Flat'
$cboFmt.Font           = $fontBtn
$cboFmt.BackColor      = $paper
$cboFmt.ForeColor      = $navy
$cboFmt.Dock           = 'Fill'
[void]$cboFmt.Items.AddRange(@('MM/dd/yyyy', 'yyyy-MM-dd', 'dd/MM/yyyy', 'M/d/yyyy'))
$cboFmt.SelectedIndex  = 0
$fmtBox.Controls.Add($cboFmt)

$status           = New-Object System.Windows.Forms.Label
$status.Text      = 'READY'
$status.Font      = $fontLabel
$status.ForeColor = $navy
$status.AutoSize  = $true
$status.Location  = New-Object System.Drawing.Point(896, 20)
$status.Anchor    = 'Right,Bottom'
$bar.Controls.Add($status)


# --------------------------------------------------------------------------
#  Parts section - one serial, one part, its part number(s)
#
#  Sits exactly where the warranty split and bar sit and is swapped in by
#  the PARTS tab. Inputs down the left, part numbers on the right.
# --------------------------------------------------------------------------
$partsPanel           = New-Object System.Windows.Forms.Panel
$partsPanel.Location  = New-Object System.Drawing.Point(22, 120)
$partsPanel.Size      = New-Object System.Drawing.Size(1064, 520)
$partsPanel.Anchor    = 'Top,Left,Right,Bottom'
$partsPanel.BackColor = $bone
$partsPanel.Visible   = $false
$form.Controls.Add($partsPanel)

$PCOL = 300    # width of the input column

# ---- serial ----
$lblPSerial           = New-Object System.Windows.Forms.Label
$lblPSerial.Text      = 'SERIAL NUMBER'
$lblPSerial.Font      = $fontLabel
$lblPSerial.ForeColor = $navy
$lblPSerial.AutoSize  = $true
$lblPSerial.Location  = New-Object System.Drawing.Point(0, 0)
$partsPanel.Controls.Add($lblPSerial)

$pSerialBox = New-BorderBox -X 0 -Y 24 -W $PCOL -H 30
$partsPanel.Controls.Add($pSerialBox)

# Multiline so it fills its rule box; Enter is caught below and runs the
# lookup instead of adding a line.
$txtPSerial                = New-Object System.Windows.Forms.TextBox
$txtPSerial.Multiline      = $true
$txtPSerial.WordWrap       = $false
$txtPSerial.BorderStyle    = 'None'
$txtPSerial.Font           = $fontLabel
$txtPSerial.BackColor      = $paper
$txtPSerial.ForeColor      = $navy
$txtPSerial.CharacterCasing = 'Upper'
$txtPSerial.Dock           = 'Fill'
$pSerialBox.Controls.Add($txtPSerial)

# ---- part ----
$lblPPart           = New-Object System.Windows.Forms.Label
$lblPPart.Text      = 'COMMODITY'
$lblPPart.Font      = $fontLabel
$lblPPart.ForeColor = $navy
$lblPPart.AutoSize  = $true
$lblPPart.Location  = New-Object System.Drawing.Point(0, 70)
$partsPanel.Controls.Add($lblPPart)

$pPartBox = New-BorderBox -X 0 -Y 94 -W $PCOL -H 30
$partsPanel.Controls.Add($pPartBox)

# Lenovo groups each machine's parts under its own commodities (LCD
# ASSEMBLIES, SYSTEM BOARDS, ...), and the grouping differs per machine, so
# the dropdown is filled from the list once it has been looked up.
$cboPart                = New-Object System.Windows.Forms.ComboBox
$cboPart.DropDownStyle  = 'DropDownList'
$cboPart.FlatStyle      = 'Flat'
$cboPart.Font           = $fontBtn
$cboPart.BackColor      = $paper
$cboPart.ForeColor      = $navy
$cboPart.Dock           = 'Fill'
$cboPart.MaxDropDownItems = 16
[void]$cboPart.Items.Add('ALL PARTS')
$cboPart.SelectedIndex  = 0
$pPartBox.Controls.Add($cboPart)

# ---- product card ----
$lblPProduct           = New-Object System.Windows.Forms.Label
$lblPProduct.Text      = 'PRODUCT'
$lblPProduct.Font      = $fontLabel
$lblPProduct.ForeColor = $navy
$lblPProduct.AutoSize  = $true
$lblPProduct.Location  = New-Object System.Drawing.Point(0, 140)
$partsPanel.Controls.Add($lblPProduct)

$pProductBox = New-BorderBox -X 0 -Y 164 -W $PCOL -H 128
$partsPanel.Controls.Add($pProductBox)

$lblPInfo           = New-Object System.Windows.Forms.Label
$lblPInfo.Text      = ''
$lblPInfo.Font      = $fontSub
$lblPInfo.ForeColor = $navy
$lblPInfo.BackColor = $paper
$lblPInfo.AutoSize  = $false
$lblPInfo.Dock      = 'Fill'
$lblPInfo.Padding   = New-Object System.Windows.Forms.Padding(8, 6, 8, 6)
$lblPInfo.TextAlign = 'TopLeft'
$pProductBox.Controls.Add($lblPInfo)

# ---- warranty card ----
$lblPWarranty           = New-Object System.Windows.Forms.Label
$lblPWarranty.Text      = 'WARRANTY'
$lblPWarranty.Font      = $fontLabel
$lblPWarranty.ForeColor = $navy
$lblPWarranty.AutoSize  = $true
$lblPWarranty.Location  = New-Object System.Drawing.Point(0, 306)
$partsPanel.Controls.Add($lblPWarranty)

$pWarrantyBox = New-BorderBox -X 0 -Y 330 -W $PCOL -H 58
$partsPanel.Controls.Add($pWarrantyBox)

$pWarrantyFace           = New-Object System.Windows.Forms.Panel
$pWarrantyFace.BackColor = $paper
$pWarrantyFace.Dock      = 'Fill'
$pWarrantyBox.Controls.Add($pWarrantyFace)

# The end date in the loud colour, as on the warranty side, and the
# coverage it comes from underneath.
$lblPWarrDate           = New-Object System.Windows.Forms.Label
$lblPWarrDate.Text      = ''
$lblPWarrDate.Font      = $fontLabel
$lblPWarrDate.ForeColor = $crimson
$lblPWarrDate.AutoSize  = $true
$lblPWarrDate.Location  = New-Object System.Drawing.Point(8, 6)
$pWarrantyFace.Controls.Add($lblPWarrDate)

$lblPWarrNote              = New-Object System.Windows.Forms.Label
$lblPWarrNote.Text         = ''
$lblPWarrNote.Font         = $fontSub
$lblPWarrNote.ForeColor    = $navy
$lblPWarrNote.AutoSize     = $false
$lblPWarrNote.AutoEllipsis = $true
$lblPWarrNote.Location     = New-Object System.Drawing.Point(8, 28)
$lblPWarrNote.Size         = New-Object System.Drawing.Size(($PCOL - 2 * $BORDER - 16), 18)
$pWarrantyFace.Controls.Add($lblPWarrNote)

$lblPHint           = New-Object System.Windows.Forms.Label
$lblPHint.Text      = "TYPE A SERIAL, PRESS ENTER.`r`n`r`n" +
                      "THE COMMODITY LIST THEN FILLS WITH`r`n" +
                      "LENOVO'S OWN GROUPS FOR THAT MACHINE -`r`n" +
                      "PICK ONE TO NARROW THE LIST.`r`n`r`n" +
                      "ALL PARTS SHOWS THE WHOLE LIST."
$lblPHint.Font      = $fontSub
$lblPHint.ForeColor = $navy
$lblPHint.AutoSize  = $true
$lblPHint.Location  = New-Object System.Drawing.Point(0, 404)
$partsPanel.Controls.Add($lblPHint)

# ---- part numbers ----
$lblPOut           = New-Object System.Windows.Forms.Label
$lblPOut.Text      = 'PART NUMBERS'
$lblPOut.Font      = $fontLabel
$lblPOut.ForeColor = $navy
$lblPOut.AutoSize  = $true
$lblPOut.Location  = New-Object System.Drawing.Point(($PCOL + 24), 0)
$partsPanel.Controls.Add($lblPOut)

$pGridBox = New-BorderBox -X ($PCOL + 24) -Y 24 -W (1064 - $PCOL - 24) -H 496 -Anchor 'Top,Left,Right,Bottom'
$partsPanel.Controls.Add($pGridBox)

$pgrid = New-BrutalGrid -FillColumn 'Description' -Columns @(
    @{ N = 'PartNumber';  H = 'PART NO.';    W = 140 },
    @{ N = 'Description'; H = 'DESCRIPTION'; W = 410 },
    @{ N = 'Commodity';   H = 'COMMODITY';   W = 160 }
)
$pGridBox.Controls.Add($pgrid)

# ---- parts control bar, over the top of the warranty one ----
$pbar           = New-Object System.Windows.Forms.Panel
$pbar.Location  = New-Object System.Drawing.Point(22, 662)
$pbar.Size      = New-Object System.Drawing.Size(1064, 58)
$pbar.Anchor    = 'Left,Right,Bottom'
$pbar.BackColor = $bone
$pbar.Visible   = $false
$form.Controls.Add($pbar)

$btnFind       = New-BrutalButton -Text 'FIND PART'     -X 0   -Width 132 -Fill $crimson -Ink $paper
$btnCopyPart   = New-BrutalButton -Text 'COPY PART NO.' -X 146 -Width 152 -Fill $magenta -Ink $paper
$btnCopyPTable = New-BrutalButton -Text 'COPY TABLE'    -X 312 -Width 132 -Fill $paper   -Ink $navy
$btnPClear     = New-BrutalButton -Text 'CLEAR'         -X 458 -Width  94 -Fill $paper   -Ink $navy

foreach ($b in @($btnFind, $btnCopyPart, $btnCopyPTable, $btnPClear)) {
    $pbar.Controls.Add($b.Tag.Shadow)
    $pbar.Controls.Add($b)
    $b.BringToFront()
}

$pstatus           = New-Object System.Windows.Forms.Label
$pstatus.Text      = 'READY'
$pstatus.Font      = $fontLabel
$pstatus.ForeColor = $navy
$pstatus.AutoSize  = $true
$pstatus.Location  = New-Object System.Drawing.Point(896, 20)
$pstatus.Anchor    = 'Right,Bottom'
$pbar.Controls.Add($pstatus)


# --------------------------------------------------------------------------
#  Behaviour
# --------------------------------------------------------------------------
$script:Results = @()

function Get-CurrentFormat { return [string]$cboFmt.SelectedItem }

$script:TypeMemory = Get-LenovoTypeMemory

function Get-Entry {
    <#
        The pasted serials with their machine types: typed on the line, else
        from the material number on the same line of the material box, else
        remembered from earlier results.
    #>
    $parsed = @(ConvertTo-LenovoBatchEntry -Text $txtIn.Text)
    $mats   = @(ConvertTo-LenovoMaterialLine -Text $txtMat.Text)
    foreach ($e in $parsed) {
        if ($e.Line -lt $mats.Count -and $mats[$e.Line]) { $e.Material = $mats[$e.Line] }
    }
    return @(Complete-LenovoBatchEntry -Entry $parsed -MaterialMap $script:MaterialTypes -Remembered $script:TypeMemory)
}

function Get-FilledLineCount {
    <#  Lines up to the last one with anything on it. #>
    param([string] $Text)
    $lines = @($Text -split '\r?\n')
    $i = $lines.Count
    while ($i -gt 0 -and -not $lines[$i - 1].Trim()) { $i-- }
    return $i
}

function Update-InputCount {
    $entries    = @(Get-Entry)
    $n          = $entries.Count
    $noType     = @($entries | Where-Object { $_.TypeSource -eq '' }).Count
    $unknown    = @($entries | Where-Object { $_.TypeSource -eq 'UnknownMaterial' } | ForEach-Object { $_.Material } | Select-Object -Unique)
    $remembered = @($entries | Where-Object { $_.TypeSource -eq 'Remembered' }).Count

    $lblCount.Text = if ($n -eq 1) { '1 SERIAL' } else { "$n SERIALS" }
    if ($remembered -gt 0) { $lblCount.Text += " - $remembered REMEMBERED" }

    $problems = @()
    if ($noType -gt 0) { $problems += "$noType NO MATERIAL" }
    if ($unknown.Count -eq 1) { $problems += "UNKNOWN $($unknown[0])" }
    elseif ($unknown.Count -gt 1) { $problems += "$($unknown.Count) UNKNOWN MATERIALS" }
    $sLines = Get-FilledLineCount $txtIn.Text
    $mLines = Get-FilledLineCount $txtMat.Text
    if ($mLines -gt 0 -and $sLines -ne $mLines) { $problems += "LINES DON'T MATCH ($sLines / $mLines)" }
    $lblCheck.Text = $problems -join "`n"
}

# Keep the two boxes scrolled to the same line, so each serial stays
# beside its material number however long the lists are.
if (-not ('LenovoLookup.Native' -as [type])) {
    Add-Type -Namespace LenovoLookup -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern System.IntPtr SendMessage(System.IntPtr hWnd, int msg, System.IntPtr wParam, System.IntPtr lParam);
'@
}
$script:TopLine = @{ In = 0; Mat = 0 }

function Get-TopLine {
    param($Box)
    return [LenovoLookup.Native]::SendMessage($Box.Handle, 0x00CE, [IntPtr]::Zero, [IntPtr]::Zero).ToInt32()   # EM_GETFIRSTVISIBLELINE
}

function Move-TopLine {
    param($Box, [int] $By)
    [void][LenovoLookup.Native]::SendMessage($Box.Handle, 0x00B6, [IntPtr]::Zero, [IntPtr]$By)                 # EM_LINESCROLL
}

function Sync-InputScroll {
    <#  Whichever box moved since last time leads; the other follows. #>
    if (-not $txtIn.IsHandleCreated -or -not $txtMat.IsHandleCreated) { return }
    $a = Get-TopLine $txtIn
    $b = Get-TopLine $txtMat
    if ($a -ne $b) {
        if     ($a -ne $script:TopLine.In)  { Move-TopLine $txtMat ($a - $b) }
        elseif ($b -ne $script:TopLine.Mat) { Move-TopLine $txtIn  ($b - $a) }
    }
    # A shorter box cannot follow all the way; remembering where both ended
    # up stops it dragging the longer one back.
    $script:TopLine.In  = Get-TopLine $txtIn
    $script:TopLine.Mat = Get-TopLine $txtMat
}

$scrollTimer          = New-Object System.Windows.Forms.Timer
$scrollTimer.Interval = 60
$scrollTimer.Add_Tick({ try { Sync-InputScroll } catch { } })

function Set-Status {
    <#
        Writes to the warranty bar unless told which status label to use.
        Long messages are cut, and the label is kept flush with the right
        edge so a longer one grows leftwards rather than off the window.
    #>
    param([string]$Text, [System.Drawing.Color]$Color = $navy, $Target = $status)
    $t = $Text.ToUpperInvariant()
    if ($t.Length -gt 44) { $t = $t.Substring(0, 43) + '~' }
    $Target.Text      = $t
    $Target.ForeColor = $Color
    $Target.Visible   = $true
    $Target.Left      = $Target.Parent.ClientSize.Width - $Target.PreferredSize.Width
}

function Get-WarrantyStatusText {
    <#  Terse wording keeps the column narrow and suits the rest of the type. #>
    param([string]$Status)
    switch ($Status) {
        'In warranty'     { return 'ACTIVE' }
        'Out of warranty' { return 'EXPIRED' }
        default           { return $Status.ToUpperInvariant() }
    }
}

function Update-Grid {
    <#  Repaints the grid from $script:Results using the chosen date format. #>
    $grid.SuspendLayout()
    $grid.Rows.Clear()

    foreach ($r in $script:Results) {
        $dateText   = Format-WarrantyDate -Date $r.WarrantyEnd -Format (Get-CurrentFormat)
        $note       = if ($r.Error) { $r.Error.ToUpperInvariant() } else { $r.WarrantyName }
        $statusText = Get-WarrantyStatusText $r.Status

        $idx = $grid.Rows.Add($r.Serial, $dateText, $statusText, $r.Product, $note)
        $row = $grid.Rows[$idx]

        # The date is the whole point of the tool, so it gets the loudest colour.
        $row.Cells['WarrantyEnd'].Style.Font      = $fontLabel
        $row.Cells['WarrantyEnd'].Style.ForeColor = $crimson
        $row.Cells['Serial'].Style.Font           = $fontLabel

        # Live coverage reads as a solid block rather than just coloured text.
        if ($statusText -eq 'ACTIVE') {
            $row.Cells['Status'].Style.BackColor = $crimson
            $row.Cells['Status'].Style.ForeColor = $paper
            $row.Cells['Status'].Style.Font      = $fontLabel
        }

        if ($r.Error) {
            $row.Cells['Serial'].Style.ForeColor = $magenta
            $row.Cells['Note'].Style.ForeColor   = $magenta
            $row.Cells['Note'].Style.Font        = $fontLabel
        }
    }

    $grid.ResumeLayout()

    # Nothing is "chosen" yet, and a full width magenta bar over row one just
    # hides the first result.
    $grid.ClearSelection()
}

function Get-DatesText {
    <#  One date per line, matching the input order - a single Excel column. #>
    $fmt = Get-CurrentFormat
    return (($script:Results | ForEach-Object {
        Format-WarrantyDate -Date $_.WarrantyEnd -Format $fmt
    }) -join "`r`n")
}

function Get-TableText {
    <#  Serial + date + status, tab separated, with a header row for Excel. #>
    $fmt   = Get-CurrentFormat
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Serial`tWarranty End`tStatus`tProduct`tCoverage")

    foreach ($r in $script:Results) {
        $dateText = Format-WarrantyDate -Date $r.WarrantyEnd -Format $fmt
        $note     = if ($r.Error) { $r.Error } else { $r.WarrantyName }
        [void]$lines.Add(("{0}`t{1}`t{2}`t{3}`t{4}" -f $r.Serial, $dateText, $r.Status, $r.Product, $note))
    }

    return ($lines -join "`r`n")
}

function Copy-ToClipboardSafe {
    <#
        The clipboard is shared with every other app, so a lock by Excel or a
        remote session can make the first attempt fail. Retry briefly instead
        of throwing a wall of red at the user.
    #>
    param([string]$Text, [string]$Label, $Target = $status)

    if ([string]::IsNullOrEmpty($Text)) {
        Set-Status 'NOTHING TO COPY' $magenta -Target $Target
        return
    }

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            [System.Windows.Forms.Clipboard]::SetText($Text)
            Set-Status "$Label COPIED" $crimson -Target $Target
            return
        } catch {
            Start-Sleep -Milliseconds 120
        }
    }
    Set-Status 'CLIPBOARD BLOCKED' $magenta -Target $Target
}

function Get-DownloadsFolder {
    <#  The real Downloads folder, even when it has been moved (OneDrive and the like). #>
    try {
        $p = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path
        if ($p -and (Test-Path -LiteralPath $p)) { return $p }
    } catch { }
    return (Join-Path $env:USERPROFILE 'Downloads')
}

function New-PlaceholderRow {
    <#  A grid row for a serial before Lenovo has answered for it. #>
    param([string] $Serial, [string] $Note, [string] $Problem)
    return [pscustomobject]@{
        Serial = $Serial; WarrantyEnd = $null; WarrantyStart = $null; WarrantyName = $Note
        Product = ''; MachineType = ''; ShipDate = $null; Status = ''; Error = $Problem
    }
}

function New-WaitingRow {
    <#  The grid row for a serial before Lenovo answers: where its type came from, or what it lacks. #>
    param($Entry)
    # Inside switch, $_ is the value switched on, so the entry gets a name.
    switch ($Entry.TypeSource) {
        'Material'        { New-PlaceholderRow $Entry.Serial 'Waiting - material no.' '' }
        'Remembered'      { New-PlaceholderRow $Entry.Serial 'Waiting - remembered' '' }
        'UnknownMaterial' { New-PlaceholderRow $Entry.Serial '' 'Unknown material no.' }
        ''                { New-PlaceholderRow $Entry.Serial '' 'Needs material no.' }
        default           { New-PlaceholderRow $Entry.Serial 'Waiting for Lenovo' '' }
    }
}

function Invoke-MakeFile {
    <#
        Step 1. Lenovo's own lookup refuses anything but a real browser, so
        write the upload file for its batch page, then open that page and
        the folder holding the file. Lenovo needs a machine type beside
        every serial; serials without one (no material number, or one not
        in material-types.csv) are flagged and left out.
    #>
    $entries = @(Get-Entry)
    if ($entries.Count -eq 0) {
        Set-Status 'PASTE SERIALS FIRST' $magenta
        return
    }

    $script:Results = @(foreach ($e in $entries) { New-WaitingRow $e })
    Update-Grid
    foreach ($b in @($btnCopyDates, $btnCopyTable, $btnSaveCsv)) { Set-BlockEnabled $b $false }

    $typed = @($entries | Where-Object { $_.MachineType })
    if ($typed.Count -eq 0) {
        Set-Status 'ADD MATERIAL NUMBERS FIRST' $magenta
        return
    }

    try {
        $name  = "Lenovo batch upload $(Get-Date -Format 'yyyy-MM-dd HHmm').xlsx"
        $files = @(New-LenovoBatchFile -SerialNumber $typed.Serial -MachineType $typed.MachineType `
                        -Path (Join-Path (Get-DownloadsFolder) $name) -WarningAction SilentlyContinue)
    } catch {
        Set-Status "FILE FAILED: $($_.Exception.Message)" $magenta
        return
    }

    # Show the file, and open the page it goes to.
    try { Start-Process explorer.exe "/select,`"$($files[0].Path)`"" } catch { }
    try { Start-Process (Get-LenovoBatchPageUrl) } catch { }

    $missing = $entries.Count - $typed.Count
    $what    = if ($files.Count -eq 1) { 'FILE SAVED' } else { "$($files.Count) FILES SAVED" }
    if ($missing -gt 0) { Set-Status "$what - $missing LEFT OUT" $magenta }
    else                { Set-Status "$what - UPLOAD IT" $crimson }
}

function Invoke-LoadResults {
    <#
        Step 2. Read the file(s) the batch page's Export Results button
        saved, and line them up with the serials in the box, repeats and
        all. The error list export can be picked too, for Lenovo's reasons.
    #>
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title            = "Pick Lenovo's Export Results file(s)"
    $dlg.InitialDirectory = Get-DownloadsFolder
    $dlg.Filter           = 'Lenovo exports|Query Result*.xlsx;BatchUpload error list*.xlsx|Excel files (*.xlsx)|*.xlsx'
    $dlg.Multiselect      = $true
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

    Import-ResultFile -Path $dlg.FileNames
}

function Import-ResultFile {
    param([string[]] $Path)

    $entries = @(Get-Entry)
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        if ($entries.Count -gt 0) {
            $rows = @(Read-LenovoBatchResult -Path $Path -SerialNumber $entries.Serial)
            # A serial that went in without a type was never sent to Lenovo.
            for ($i = 0; $i -lt $rows.Count; $i++) {
                if (-not $entries[$i].MachineType -and -not $rows[$i].WarrantyEnd) {
                    $rows[$i] = New-WaitingRow $entries[$i]
                }
            }
        } else {
            # Nothing pasted: show the files' own order, types beside the serials.
            $rows = @(Read-LenovoBatchResult -Path $Path)
            $txtMat.Clear()
            $txtIn.Text = ($rows | ForEach-Object { "$($_.Serial)`t$($_.MachineType)".TrimEnd() }) -join "`r`n"
        }
        $script:Results = $rows
        Update-Grid

        # Remember what Lenovo matched, so these serials need no type next time.
        try {
            [void](Save-LenovoTypeMemory -Result $rows)
            $script:TypeMemory = Get-LenovoTypeMemory
        } catch {
            Write-Warning "Could not save the machine type memory: $($_.Exception.Message)"
        }
        Update-InputCount

        foreach ($b in @($btnCopyDates, $btnCopyTable, $btnSaveCsv)) { Set-BlockEnabled $b $true }

        $found  = @($rows | Where-Object { $_.WarrantyEnd }).Count
        $failed = $rows.Count - $found
        if ($failed -gt 0) { Set-Status "$found/$($rows.Count) FOUND - $failed MISSED" $magenta }
        else               { Set-Status "$found/$found FOUND" $crimson }
    } catch {
        Set-Status "LOAD FAILED: $($_.Exception.Message)" $magenta
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}


# ---- parts section ----
$script:PartsList   = $null    # last Get-LenovoPartsList result, one serial
$script:PartMatches = @()      # rows currently in the parts grid
$script:PartWarranty = $null   # Get-LenovoWarranty result for the same serial
$script:FillingCommodities = $false

function Get-SelectedCommodity {
    if ($cboPart.SelectedIndex -le 0) { return 'All parts' }
    return [string]$cboPart.SelectedItem
}

function Update-PartCommodities {
    <#
        Refills the dropdown with Lenovo's commodities for the machine just
        looked up, in Lenovo's wording, keeping the current choice when the
        new machine has it too. With no list it is back to ALL PARTS alone.
    #>
    $names = @()
    if ($script:PartsList -and -not $script:PartsList.Error) {
        $names = @(Get-LenovoPartCommodity -Part $script:PartsList.Parts)
    }
    $keep = [string]$cboPart.SelectedItem
    $script:FillingCommodities = $true
    try {
        $cboPart.BeginUpdate()
        $cboPart.Items.Clear()
        [void]$cboPart.Items.Add('ALL PARTS')
        foreach ($n in $names) { [void]$cboPart.Items.Add($n.ToUpperInvariant()) }
        $cboPart.EndUpdate()
        $idx = $cboPart.Items.IndexOf($keep)
        $cboPart.SelectedIndex = $(if ($idx -ge 0) { $idx } else { 0 })
    } finally {
        $script:FillingCommodities = $false
    }
}

function Get-PartWarranty {
    <#
        The device warranty for the serial on the parts side. It is its own
        request, so a warranty hiccup never costs the parts list or the other
        way round.
    #>
    param([string]$Serial)
    try {
        return @(Get-LenovoWarranty -SerialNumber $Serial)[0]
    } catch {
        return [pscustomobject]@{
            Serial = $Serial; WarrantyEnd = $null; Status = ''; WarrantyName = ''
            Error  = $_.Exception.Message
        }
    }
}

function Update-PartWarranty {
    <#  The warranty card, in the date format picked on the warranty side. #>
    $w = $script:PartWarranty
    if (-not $w) {
        $lblPWarrDate.Text = ''
        $lblPWarrNote.Text = ''
        return
    }
    if ($w.Error -or -not $w.WarrantyEnd) {
        $lblPWarrDate.ForeColor = $magenta
        $lblPWarrDate.Text      = 'NO END DATE'
        $lblPWarrNote.Text      = ([string]$w.Error).ToUpperInvariant()
        return
    }
    $date = Format-WarrantyDate -Date $w.WarrantyEnd -Format (Get-CurrentFormat)
    $lblPWarrDate.ForeColor = $crimson
    $lblPWarrDate.Text      = ("ENDS $date   " + (Get-WarrantyStatusText $w.Status)).TrimEnd()
    $lblPWarrNote.Text      = [string]$w.WarrantyName
}

function Update-PartInfo {
    <#  The product card: what the serial resolved to, or why it did not. #>
    Update-PartWarranty
    if (-not $script:PartsList) {
        $lblPInfo.Text = ''
        return
    }
    $r = $script:PartsList
    if ($r.Error) {
        $lblPInfo.ForeColor = $magenta
        $text = "$($r.Serial)`r`n`r`n$($r.Error.ToUpperInvariant())"
        if ($r.PSObject.Properties['Raw'] -and $r.Raw) {
            # What Lenovo actually sent, so a wrong guess about the endpoint
            # is visible in the window rather than silent.
            $raw = ([string]$r.Raw -split "`n")[0] -replace '^\d+\. ', ''
            if ($raw.Length -gt 150) { $raw = $raw.Substring(0, 150) + '...' }
            $text += "`r`n`r`nLENOVO SAID: $raw"
        }
        $lblPInfo.Text = $text
        return
    }
    $lblPInfo.ForeColor = $navy
    $lblPInfo.Text      = "$($r.Product)`r`n`r`nTYPE $($r.MachineType)   MODEL $($r.Model)`r`n$($r.Parts.Count) PARTS LISTED"
}

function Update-PartGrid {
    <#  Filters the cached parts list by the chosen commodity and repaints. #>
    $cat = Get-SelectedCommodity

    $script:PartMatches = @()
    if ($script:PartsList -and -not $script:PartsList.Error) {
        $script:PartMatches = @(Select-LenovoPart -Part $script:PartsList.Parts -Commodity $cat)
    }

    $pgrid.SuspendLayout()
    $pgrid.Rows.Clear()
    foreach ($p in $script:PartMatches) {
        $idx = $pgrid.Rows.Add($p.PartNumber, $p.Description, $p.Commodity)
        $row = $pgrid.Rows[$idx]

        # The part number is what you came for, so it gets the loud colour.
        $row.Cells['PartNumber'].Style.Font      = $fontLabel
        $row.Cells['PartNumber'].Style.ForeColor = $crimson
    }
    $pgrid.ResumeLayout()
    $pgrid.ClearSelection()

    Update-PartInfo

    $have = $script:PartMatches.Count -gt 0
    foreach ($b in @($btnCopyPart, $btnCopyPTable)) { Set-BlockEnabled $b $have }

    if (-not $script:PartsList) { return }
    if ($script:PartsList.Error) {
        Set-Status $script:PartsList.Error $magenta -Target $pstatus
        return
    }

    $n = $script:PartMatches.Count
    if ($cat -eq 'All parts') {
        Set-Status "$n PARTS LISTED" $crimson -Target $pstatus
    } elseif ($have) {
        $word = if ($n -eq 1) { 'PART' } else { 'PARTS' }
        Set-Status "$n $word IN $cat" $crimson -Target $pstatus
    } else {
        Set-Status "NOTHING IN $cat - TRY ALL PARTS" $magenta -Target $pstatus
    }
}

function Invoke-PartLookup {
    $serials = @(ConvertTo-SerialList -Text $txtPSerial.Text)
    if ($serials.Count -eq 0) {
        Set-Status 'ENTER A SERIAL FIRST' $magenta -Target $pstatus
        return
    }
    $serial = $serials[0]
    if ($serials.Count -gt 1) { $txtPSerial.Text = $serial }   # one machine at a time here

    # The list is per serial, so asking for another part on the same serial
    # is a re-filter of what was already downloaded, not another round trip.
    if ($script:PartsList -and $script:PartsList.Serial -eq $serial -and -not $script:PartsList.Error) {
        Update-PartGrid
        return
    }

    foreach ($b in @($btnFind, $btnPClear, $btnCopyPart, $btnCopyPTable)) { Set-BlockEnabled $b $false }
    Set-Status 'LOOKING UP' $navy -Target $pstatus
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    [System.Windows.Forms.Application]::DoEvents()

    try {
        $script:PartWarranty = Get-PartWarranty $serial
        $script:PartsList    = Get-LenovoPartsList -SerialNumber $serial
        Update-PartCommodities
        Update-PartGrid
    } catch {
        $script:PartsList   = $null
        $script:PartMatches = @()
        $pgrid.Rows.Clear()
        Update-PartCommodities
        Update-PartInfo
        Set-Status "FAILED: $($_.Exception.Message)" $magenta -Target $pstatus
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Set-BlockEnabled $btnFind   $true
        Set-BlockEnabled $btnPClear $true
    }
}

function Get-PartNumbersText {
    <#  Selected rows if any are picked, otherwise every match - one per line. #>
    $picked = @($pgrid.SelectedRows | Sort-Object Index)
    $nums = if ($picked.Count -gt 0) {
        $picked | ForEach-Object { [string]$_.Cells['PartNumber'].Value }
    } else {
        $script:PartMatches | ForEach-Object { $_.PartNumber }
    }
    return (@($nums) -join "`r`n")
}

function Get-PartTableText {
    <#  Every match with the serial and product it belongs to, for Excel. #>
    if (-not $script:PartsList) { return '' }
    $lines = New-Object System.Collections.Generic.List[string]
    $ends = ''
    if ($script:PartWarranty) {
        $ends = Format-WarrantyDate -Date $script:PartWarranty.WarrantyEnd -Format (Get-CurrentFormat)
    }
    [void]$lines.Add("Serial`tProduct`tWarranty End`tPart Number`tDescription`tCommodity")
    foreach ($p in $script:PartMatches) {
        [void]$lines.Add(("{0}`t{1}`t{2}`t{3}`t{4}`t{5}" -f
            $script:PartsList.Serial, $script:PartsList.Product, $ends,
            $p.PartNumber, $p.Description, $p.Commodity))
    }
    return ($lines -join "`r`n")
}

function Set-Mode {
    <#  Swaps the warranty and parts sections and restyles the masthead tabs. #>
    param([ValidateSet('Warranty', 'Parts')] [string] $Mode)

    $parts = ($Mode -eq 'Parts')
    $split.Visible      = -not $parts
    $bar.Visible        = -not $parts
    $partsPanel.Visible = $parts
    $pbar.Visible       = $parts

    foreach ($pair in @(@($tabWarranty, (-not $parts)), @($tabParts, $parts))) {
        $tab = $pair[0]
        if ($pair[1]) { $tab.BackColor = $paper; $tab.ForeColor = $navy }
        else          { $tab.BackColor = $navy;  $tab.ForeColor = $paper }
    }

    if ($parts) {
        $mastTitle.Text = 'PART LOOKUP'
        $mastSub.Text   = 'LENOVO // ONE SERIAL // FRU PART NUMBERS'
        $txtPSerial.Focus()
    } else {
        $mastTitle.Text = 'WARRANTY LOOKUP'
        $mastSub.Text   = 'LENOVO // BATCH // MAIN DEVICE WARRANTY ONLY'
        $txtIn.Focus()
    }
}


# --------------------------------------------------------------------------
#  Wiring
# --------------------------------------------------------------------------
$tabWarranty.Add_Click({ Set-Mode 'Warranty' })
$tabParts.Add_Click({ Set-Mode 'Parts' })

$txtIn.Add_TextChanged({ Update-InputCount })
$txtMat.Add_TextChanged({ Update-InputCount })

$btnMakeFile.Add_Click({ Invoke-MakeFile })
$btnLoad.Add_Click({ Invoke-LoadResults })

$btnCopyDates.Add_Click({ Copy-ToClipboardSafe -Text (Get-DatesText) -Label 'DATES' })

$btnCopyTable.Add_Click({ Copy-ToClipboardSafe -Text (Get-TableText) -Label 'TABLE' })

$btnClear.Add_Click({
    $txtIn.Clear()
    $txtMat.Clear()
    $grid.Rows.Clear()
    $script:Results = @()
    foreach ($b in @($btnCopyDates, $btnCopyTable, $btnSaveCsv)) { Set-BlockEnabled $b $false }
    Set-Status 'READY'
    $txtIn.Focus()
})

$cboFmt.Add_SelectedIndexChanged({
    if ($script:Results.Count -gt 0) { Update-Grid }
    Update-PartWarranty
})

$btnSaveCsv.Add_Click({
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter   = 'CSV file (*.csv)|*.csv'
    $dlg.FileName = "Lenovo warranty $(Get-Date -Format 'yyyy-MM-dd').csv"

    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $fmt = Get-CurrentFormat
            $script:Results | ForEach-Object {
                [pscustomobject]@{
                    Serial       = $_.Serial
                    WarrantyEnd  = Format-WarrantyDate -Date $_.WarrantyEnd -Format $fmt
                    Status       = $_.Status
                    Product      = $_.Product
                    MachineType  = $_.MachineType
                    Coverage     = $_.WarrantyName
                    Note         = $_.Error
                }
            } | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8

            Set-Status 'CSV SAVED' $crimson
        } catch {
            Set-Status "SAVE FAILED: $($_.Exception.Message)" $magenta
        }
    }
})

# Ctrl+Enter in either box makes the upload file.
foreach ($tb in @($txtIn, $txtMat)) {
    $tb.Add_KeyDown({
        if ($_.Control -and $_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $_.SuppressKeyPress = $true
            Invoke-MakeFile
        }
    })
}

# ---- parts section ----
$btnFind.Add_Click({ Invoke-PartLookup })

$btnCopyPart.Add_Click({
    $label = if (@($pgrid.SelectedRows).Count -eq 1 -or $script:PartMatches.Count -eq 1) { 'PART NO.' } else { 'PART NOS.' }
    Copy-ToClipboardSafe -Text (Get-PartNumbersText) -Label $label -Target $pstatus
})

$btnCopyPTable.Add_Click({ Copy-ToClipboardSafe -Text (Get-PartTableText) -Label 'TABLE' -Target $pstatus })

$btnPClear.Add_Click({
    $txtPSerial.Clear()
    $pgrid.Rows.Clear()
    $script:PartsList    = $null
    $script:PartMatches  = @()
    $script:PartWarranty = $null
    Update-PartCommodities
    Update-PartInfo
    foreach ($b in @($btnCopyPart, $btnCopyPTable)) { Set-BlockEnabled $b $false }
    Set-Status 'READY' $navy -Target $pstatus
    $txtPSerial.Focus()
})

# Changing the commodity re-filters the list already downloaded for that serial.
$cboPart.Add_SelectedIndexChanged({
    if ($script:FillingCommodities) { return }
    if (-not $script:PartsList -or $script:PartsList.Error) { return }
    $typed = @(ConvertTo-SerialList -Text $txtPSerial.Text)
    if ($typed.Count -ge 1 -and $typed[0] -eq $script:PartsList.Serial) { Update-PartGrid }
})

# Enter (or Ctrl+Enter) in the serial box runs the lookup.
$txtPSerial.Add_KeyDown({
    if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        $_.SuppressKeyPress = $true
        Invoke-PartLookup
    }
})

$form.Add_Shown({
    foreach ($b in @($btnCopyDates, $btnCopyTable, $btnSaveCsv, $btnCopyPart, $btnCopyPTable)) { Set-BlockEnabled $b $false }
    Set-Mode 'Warranty'
    $scrollTimer.Start()
})
$form.Add_FormClosing({ $scrollTimer.Stop() })

# Widened after everything is laid out, so the anchored controls stretch
# with it and the status line has room beside the six warranty buttons.
$form.Width = 1200

[void]$form.ShowDialog()
$form.Dispose()
