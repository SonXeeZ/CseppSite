Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing


$scriptDir = $PSScriptRoot
$csvFilePath = Join-Path $scriptDir "products.csv"
$imgBaseDir = Join-Path $scriptDir "img"


Function Get-Products {
    if (Test-Path $csvFilePath) {
        try {
            Import-Csv -Path $csvFilePath -Encoding UTF8
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show("Hiba a CSV fájl beolvasása közben: $($_.Exception.Message)", "Hiba", "OK", "Error")
            return @()
        }
    } else {
        return @()
    }
}


Function Save-Products {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory=$true)]
        [System.Collections.ObjectModel.ObservableCollection[PSObject]]$Products
    )
    try {
        $Products | Export-Csv -Path $csvFilePath -NoTypeInformation -Encoding UTF8 -Force
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Hiba a CSV fájl írása közben: $($_.Exception.Message)", "Hiba", "OK", "Error")
    }
}


$mainForm = New-Object System.Windows.Forms.Form
$mainForm.Text = "Csepp Cuki Termékszerkesztő"
$mainForm.Size = New-Object System.Drawing.Size(800, 560)
$mainForm.StartPosition = "CenterScreen"
$mainForm.FormBorderStyle = 'FixedDialog'
$mainForm.MaximizeBox = $false


$globalFont = New-Object System.Drawing.Font("Tahoma", 9)


Function Set-ControlFont {
    param (
        [System.Windows.Forms.Control]$Control,
        [System.Drawing.Font]$FontToSet
    )
    $Control.Font = $FontToSet
    foreach ($childControl in $Control.Controls) {
        Set-ControlFont -Control $childControl -FontToSet $FontToSet
    }
}

# --- Lenyíló lista a termékeknek ---
$lblProductList = New-Object System.Windows.Forms.Label
$lblProductList.Text = "Válassz terméket:"
$lblProductList.Location = New-Object System.Drawing.Point(20, 20)
$lblProductList.Size = New-Object System.Drawing.Size(150, 20)
$mainForm.Controls.Add($lblProductList)

$cmbProducts = New-Object System.Windows.Forms.ComboBox
$cmbProducts.Location = New-Object System.Drawing.Point(20, 45)
$cmbProducts.Size = New-Object System.Drawing.Size(300, 25)
$cmbProducts.DropDownStyle = "DropDownList"
$mainForm.Controls.Add($cmbProducts)

# --- Kép megjelenítő ---
$lblProductImage = New-Object System.Windows.Forms.Label
$lblProductImage.Text = "Termék képe:"
$lblProductImage.Location = New-Object System.Drawing.Point(400, 20)
$lblProductImage.Size = New-Object System.Drawing.Size(150, 20)
$mainForm.Controls.Add($lblProductImage)

$picProductImage = New-Object System.Windows.Forms.PictureBox
$picProductImage.Location = New-Object System.Drawing.Point(400, 45)
$picProductImage.Size = New-Object System.Drawing.Size(360, 270) # Kép mérete (4:3 arány)
$picProductImage.BorderStyle = "FixedSingle"
$picProductImage.SizeMode = "Zoom" # Kép méretezése, hogy beleférjen
$mainForm.Controls.Add($picProductImage)

# --- Beviteli mezők ---
$gbInputs = New-Object System.Windows.Forms.GroupBox
$gbInputs.Text = "Termék adatai"
$gbInputs.Location = New-Object System.Drawing.Point(20, 100)
$gbInputs.Size = New-Object System.Drawing.Size(360, 340)
$gbInputs.Font = $globalFont # Betűtípus alkalmazása a GroupBox-ra is
$mainForm.Controls.Add($gbInputs)

$lblImageUrl = New-Object System.Windows.Forms.Label; $lblImageUrl.Text = "Termék képe:"; $lblImageUrl.Location = New-Object System.Drawing.Point(10, 30); $lblImageUrl.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblImageUrl)
$txtImageUrl = New-Object System.Windows.Forms.TextBox; $txtImageUrl.Location = New-Object System.Drawing.Point(170, 30); $txtImageUrl.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($txtImageUrl)

$btnBrowseImage = New-Object System.Windows.Forms.Button
$btnBrowseImage.Text = "..."
$btnBrowseImage.Location = New-Object System.Drawing.Point(325, 29)
$btnBrowseImage.Size = New-Object System.Drawing.Size(25, 23)
$gbInputs.Controls.Add($btnBrowseImage)

$lblImageAlt = New-Object System.Windows.Forms.Label; $lblImageAlt.Text = "Kép leírása "; $lblImageAlt.Location = New-Object System.Drawing.Point(10, 60); $lblImageAlt.Size = New-Object System.Drawing.Size(160, 20); $gbInputs.Controls.Add($lblImageAlt)
$txtImageAlt = New-Object System.Windows.Forms.TextBox; $txtImageAlt.Location = New-Object System.Drawing.Point(170, 60); $txtImageAlt.Size = New-Object System.Drawing.Size(180, 20); $gbInputs.Controls.Add($txtImageAlt)

$lblName = New-Object System.Windows.Forms.Label; $lblName.Text = "Termék neve:"; $lblName.Location = New-Object System.Drawing.Point(10, 90); $lblName.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblName)
$txtName = New-Object System.Windows.Forms.TextBox; $txtName.Location = New-Object System.Drawing.Point(170, 90); $txtName.Size = New-Object System.Drawing.Size(180, 20); $gbInputs.Controls.Add($txtName)

$lblCategory = New-Object System.Windows.Forms.Label; $lblCategory.Text = "Kategória:"; $lblCategory.Location = New-Object System.Drawing.Point(10, 120); $lblCategory.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblCategory)
$cmbCategory = New-Object System.Windows.Forms.ComboBox; $cmbCategory.Location = New-Object System.Drawing.Point(170, 120); $cmbCategory.Size = New-Object System.Drawing.Size(180, 20); $cmbCategory.DropDownStyle = "DropDown"; $gbInputs.Controls.Add($cmbCategory)

$lblAllergens = New-Object System.Windows.Forms.Label; $lblAllergens.Text = "Allergének:"; $lblAllergens.Location = New-Object System.Drawing.Point(10, 150); $lblAllergens.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblAllergens)
$txtAllergens = New-Object System.Windows.Forms.TextBox; $txtAllergens.Location = New-Object System.Drawing.Point(170, 150); $txtAllergens.Size = New-Object System.Drawing.Size(180, 80); $txtAllergens.Multiline = $true; $txtAllergens.ScrollBars = "Vertical"; $gbInputs.Controls.Add($txtAllergens)
$txtAllergens.Text = "Allergén-információért kérjük, érdeklődjön telefonon."

$lblPrice = New-Object System.Windows.Forms.Label; $lblPrice.Text = "Ár (Ft):"; $lblPrice.Location = New-Object System.Drawing.Point(10, 240); $lblPrice.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblPrice)
$txtPrice = New-Object System.Windows.Forms.TextBox; $txtPrice.Location = New-Object System.Drawing.Point(170, 240); $txtPrice.Size = New-Object System.Drawing.Size(180, 20); $gbInputs.Controls.Add($txtPrice)

$lblPriceUnit = New-Object System.Windows.Forms.Label; $lblPriceUnit.Text = "Ár egység (pl. szelet):"; $lblPriceUnit.Location = New-Object System.Drawing.Point(10, 270); $lblPriceUnit.Size = New-Object System.Drawing.Size(150, 20); $gbInputs.Controls.Add($lblPriceUnit)
$cmbPriceUnit = New-Object System.Windows.Forms.ComboBox; $cmbPriceUnit.Location = New-Object System.Drawing.Point(170, 270); $cmbPriceUnit.Size = New-Object System.Drawing.Size(180, 20); $cmbPriceUnit.DropDownStyle = "DropDown"; $gbInputs.Controls.Add($cmbPriceUnit)

$lblArDiszitessel = New-Object System.Windows.Forms.Label
$lblArDiszitessel.Text = "Ár díszítéssel (opcionális):"
$lblArDiszitessel.Location = New-Object System.Drawing.Point(10, 300)
$lblArDiszitessel.Size = New-Object System.Drawing.Size(160, 20)
$gbInputs.Controls.Add($lblArDiszitessel)

$txtArDiszitessel = New-Object System.Windows.Forms.TextBox
$txtArDiszitessel.Location = New-Object System.Drawing.Point(170, 300)
$txtArDiszitessel.Size = New-Object System.Drawing.Size(180, 20)
$gbInputs.Controls.Add($txtArDiszitessel)

# --- Gombok ---
$btnAdd = New-Object System.Windows.Forms.Button
$btnAdd.Text = "Hozzáadás"
$btnAdd.Location = New-Object System.Drawing.Point(20, 460)
$btnAdd.Size = New-Object System.Drawing.Size(110, 30)
$mainForm.Controls.Add($btnAdd)

$btnModify = New-Object System.Windows.Forms.Button
$btnModify.Text = "Módosítás"
$btnModify.Location = New-Object System.Drawing.Point(140, 460)
$btnModify.Size = New-Object System.Drawing.Size(110, 30)
$mainForm.Controls.Add($btnModify)

$btnDelete = New-Object System.Windows.Forms.Button
$btnDelete.Text = "Kijelölt törlése"
$btnDelete.Location = New-Object System.Drawing.Point(260, 460)
$btnDelete.Size = New-Object System.Drawing.Size(120, 30)
$mainForm.Controls.Add($btnDelete)

# Adatok betöltése és ComboBox frissítése
$Global:ProductsList = [System.Collections.ObjectModel.ObservableCollection[PSObject]]::new((Get-Products))

Function Update-CategoryComboBox {
    $currentCategory = $cmbCategory.Text
    $categories = $Global:ProductsList.Kategoria | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique | Sort-Object
    $cmbCategory.Items.Clear()
    $cmbCategory.Items.AddRange($categories)
    if ($cmbCategory.Items.Contains($currentCategory)) {
        $cmbCategory.SelectedItem = $currentCategory
    } else {
        $cmbCategory.Text = $currentCategory
    }
}

Function Update-PriceUnitComboBox {
    $currentUnit = $cmbPriceUnit.Text
    $units = $Global:ProductsList.ar_egyseg | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique | Sort-Object
    $cmbPriceUnit.Items.Clear()
    $cmbPriceUnit.Items.AddRange($units)
    if ($cmbPriceUnit.Items.Contains($currentUnit)) {
        $cmbPriceUnit.SelectedItem = $currentUnit
    } else {
        $cmbPriceUnit.Text = $currentUnit
    }
}

Function Update-ComboBox {
    $currentProductName = $null
    if ($cmbProducts.SelectedItem) {
        $currentProductName = $cmbProducts.SelectedItem.ToString()
    }

    $cmbProducts.Items.Clear()
    $Global:ProductsList | ForEach-Object { $cmbProducts.Items.Add($_.nev) }
    
    if ($cmbProducts.Items.Count -gt 0) {
        if ($currentProductName -and $cmbProducts.Items.Contains($currentProductName)) {
            $cmbProducts.SelectedItem = $currentProductName
        } else {
            $cmbProducts.SelectedIndex = 0
        }
    } else {
        $picProductImage.Image = $null # Töröljük a képet, ha nincs termék
        # Beviteli mezők ürítése, ha már nincs termék
        $cmbCategory.Text = ""
        $txtImageUrl.Text = ""
        $txtImageAlt.Text = ""
        $txtName.Text = ""
        $txtAllergens.Text = "Allergén-információért kérjük, érdeklődjön telefonon."
        $txtPrice.Text = ""
        $cmbPriceUnit.Text = ""
        $txtArDiszitessel.Text = ""
    }
    Update-CategoryComboBox
    Update-PriceUnitComboBox
}

# ComboBox eseménykezelője
$cmbProducts.add_SelectedIndexChanged({
    $selectedIndex = $cmbProducts.SelectedIndex
    if ($selectedIndex -ge 0 -and $selectedIndex -lt $Global:ProductsList.Count) {
        $selectedProduct = $Global:ProductsList[$selectedIndex]
        $cmbCategory.Text = $selectedProduct.Kategoria
        $txtImageUrl.Text = $selectedProduct.kep_url
        $txtImageAlt.Text = $selectedProduct.kep_alt_szoveg
        $txtName.Text = $selectedProduct.nev
        $txtAllergens.Text = $selectedProduct.allergenek
        $txtPrice.Text = $selectedProduct.ar
        $cmbPriceUnit.Text = $selectedProduct.ar_egyseg
        $txtArDiszitessel.Text = $selectedProduct.ar_diszitessel

        $imagePath = Join-Path $scriptDir $selectedProduct.kep_url
        if (Test-Path $imagePath) {
            try {
                $picProductImage.ImageLocation = $imagePath
            } catch {
                $picProductImage.Image = $null
                [System.Windows.Forms.MessageBox]::Show("Kép betöltése sikertelen: $($selectedProduct.kep_url)", "Hiba", "OK", "Warning")
            }
        } else {
            $picProductImage.Image = $null
        }
    }
})

# Tallózás gomb eseménykezelője
$btnBrowseImage.add_Click({
    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $openFileDialog.Title = "Képfájl kiválasztása"
    $openFileDialog.InitialDirectory = $imgBaseDir
    $openFileDialog.Filter = "Képfájlok (*.jpg;*.jpeg;*.png;*.gif;*.bmp)|*.jpg;*.jpeg;*.png;*.gif;*.bmp|Minden fájl (*.*)|*.*"
    if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $selectedFilePath = $openFileDialog.FileName
        if ($selectedFilePath.StartsWith($scriptDir, [System.StringComparison]::InvariantCultureIgnoreCase)) {
            $relativePath = $selectedFilePath.Substring($scriptDir.Length).TrimStart('\', '/')
            $txtImageUrl.Text = $relativePath.Replace('\', '/')
        } else {
            $txtImageUrl.Text = $selectedFilePath.Replace('\', '/')
            [System.Windows.Forms.MessageBox]::Show("A kiválasztott kép a projekten kívül található. A weboldalon való helyes megjelenéshez javasolt a képet az 'img' mappába másolni, és az elérési utat 'img/fajlnev.jpg' formátumra módosítani.", "Figyelmeztetés", "OK", "Warning")
        }
        try {
            $picProductImage.ImageLocation = $selectedFilePath
        } catch {
            $picProductImage.Image = $null
            [System.Windows.Forms.MessageBox]::Show("A kép előnézetének betöltése sikertelen: $selectedFilePath", "Hiba", "OK", "Warning")
        }
    }
})

# Hozzáadás gomb eseménykezelője
$btnAdd.add_Click({
    if (-not ($cmbCategory.Text.Trim() -and $txtImageUrl.Text.Trim() -and $txtName.Text.Trim() -and $txtPrice.Text.Trim())) {
        [System.Windows.Forms.MessageBox]::Show("A Kategória, Kép URL, Név és Ár mezők kitöltése kötelező!", "Hiányzó adatok", "OK", "Warning")
        return
    }
    if ($txtPrice.Text -notmatch '^\d+$') {
        [System.Windows.Forms.MessageBox]::Show("Az ár csak számokat tartalmazhat!", "Hibás ár formátum", "OK", "Warning")
        return
    }

    $newProduct = [PSCustomObject]@{
        Kategoria      = $cmbCategory.Text.Trim()
        kep_url        = $txtImageUrl.Text.Trim()
        kep_alt_szoveg = $txtImageAlt.Text.Trim()
        nev            = $txtName.Text.Trim()
        allergenek     = $txtAllergens.Text.Trim()
        ar             = $txtPrice.Text.Trim()
        ar_egyseg      = $cmbPriceUnit.Text.Trim()
        ar_diszitessel = $txtArDiszitessel.Text.Trim()
    }
    $Global:ProductsList.Add($newProduct)
    Save-Products -Products $Global:ProductsList
    Update-ComboBox
    $cmbProducts.SelectedItem = $newProduct.nev
})

# Módosítás gomb eseménykezelője
$btnModify.add_Click({
    $selectedIndex = $cmbProducts.SelectedIndex
    if ($selectedIndex -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("Nincs termék kiválasztva a módosításhoz.", "Hiba", "OK", "Warning")
        return
    }

    if (-not ($cmbCategory.Text.Trim() -and $txtImageUrl.Text.Trim() -and $txtName.Text.Trim() -and $txtPrice.Text.Trim())) {
        [System.Windows.Forms.MessageBox]::Show("A Kategória, Kép URL, Név és Ár mezők kitöltése kötelező!", "Hiányzó adatok", "OK", "Warning")
        return
    }
    if ($txtPrice.Text -notmatch '^\d+$') {
        [System.Windows.Forms.MessageBox]::Show("Az ár csak számokat tartalmazhat!", "Hibás ár formátum", "OK", "Warning")
        return
    }

    $originalName = $Global:ProductsList[$selectedIndex].nev
    $message = 'Biztosan módosítja a kiválasztott terméket (`"{0}"`)?' -f $originalName
    $confirmResult = [System.Windows.Forms.MessageBox]::Show($message, "Módosítás megerősítése", "YesNo", "Question")
    if ($confirmResult -eq "Yes") {
        $modifiedProduct = $Global:ProductsList[$selectedIndex]
        $modifiedProduct.Kategoria = $cmbCategory.Text.Trim()
        $modifiedProduct.kep_url = $txtImageUrl.Text.Trim()
        $modifiedProduct.kep_alt_szoveg = $txtImageAlt.Text.Trim()
        $modifiedProduct.nev = $txtName.Text.Trim()
        $modifiedProduct.allergenek = $txtAllergens.Text.Trim()
        $modifiedProduct.ar = $txtPrice.Text.Trim()
        $modifiedProduct.ar_egyseg = $cmbPriceUnit.Text.Trim()
        $modifiedProduct.ar_diszitessel = $txtArDiszitessel.Text.Trim()

        $Global:ProductsList[$selectedIndex] = $modifiedProduct
        Save-Products -Products $Global:ProductsList
        Update-ComboBox # Meghívás az új névvel történő kiválasztásért
        # Próbáljuk meg újra kiválasztani a (potenciálisan új nevű) terméket
        if ($cmbProducts.Items.Contains($modifiedProduct.nev)) {
             $cmbProducts.SelectedItem = $modifiedProduct.nev
        } elseif ($cmbProducts.Items.Count -gt 0) {
             $cmbProducts.SelectedIndex = 0 # Ha az új név valamiért nem található, válasszuk az elsőt
        }
        [System.Windows.Forms.MessageBox]::Show("Termék sikeresen módosítva.", "Módosítás kész", "OK", "Information")
    }
})

# Törlés gomb eseménykezelője
$btnDelete.add_Click({
    $selectedIndex = $cmbProducts.SelectedIndex
    if ($selectedIndex -ge 0 -and $selectedIndex -lt $Global:ProductsList.Count) {
        $itemNameForDelete = $Global:ProductsList[$selectedIndex].nev
        $message = 'Biztosan törli a kiválasztott terméket (`"{0}"`)?' -f $itemNameForDelete
        $confirmResult = [System.Windows.Forms.MessageBox]::Show($message, "Törlés megerősítése", "YesNo", "Warning")
        if ($confirmResult -eq "Yes") {
            $Global:ProductsList.RemoveAt($selectedIndex)
            Save-Products -Products $Global:ProductsList
            Update-ComboBox
        }
    } else {
        [System.Windows.Forms.MessageBox]::Show("Nincs termék kiválasztva a törléshez.", "Hiba", "OK", "Warning")
    }
})

# Kezdeti ComboBox feltöltés
Update-ComboBox

# Betűtípus alkalmazása az összes vezérlőre a ShowDialog előtt
Set-ControlFont -Control $mainForm -FontToSet $globalFont

# Ablak megjelenítése
$mainForm.ShowDialog() | Out-Null

# Erőforrások felszabadítása
$mainForm.Dispose() 