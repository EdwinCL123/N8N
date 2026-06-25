param(
  [string]$xmlPath,
  [string]$zipName,
  [string]$pdfPath
)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding

function New-EmptyResult {
  return [ordered]@{
    numero_factura    = ""
    fecha_factura     = ""
    hora_factura      = ""
    moneda            = ""
    emisor            = ""
    nit_emisor        = ""
    cliente           = ""
    nit_cliente       = ""
    subtotal          = ""
    total_sin_iva     = ""
    iva               = ""
    total_con_iva     = ""
    total             = ""
    cufe              = ""
    productos         = @()

    tiene_reteiva     = "NO"
    valor_reteiva     = ""

    tiene_retefuente  = "NO"
    valor_retefuente  = ""

    tiene_reteica     = "NO"
    valor_reteica     = ""
  }
}

function GetFirstFromDoc($doc, [string[]]$paths) {
  foreach ($p in $paths) {
    try {
      $n = $doc.SelectSingleNode($p)
    } catch {
      $n = $null
    }

    if ($n -and $n.InnerText) {
     $value = Clean-Text $n.InnerText
	if ($value -ne "") {
  	   return $value
	}
    }
  }
  return ""
}

function TryParseXmlString([string]$content) {
  if ([string]::IsNullOrWhiteSpace($content)) {
    return $null
  }

  function Parse-XmlText([string]$text) {
    if ([string]::IsNullOrWhiteSpace($text)) {
      return $null
    }

    $t = $text.Trim()
    $t = $t -replace "^\uFEFF", ""

    $m = [regex]::Match(
      $t,
      '<\?xml|<\s*(?:\w+:)?(Invoice|CreditNote|DebitNote)\b',
      [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    )

    if ($m.Success -and $m.Index -gt 0) {
      $t = $t.Substring($m.Index).Trim()
    }

    try {
      $doc = New-Object System.Xml.XmlDocument
      $doc.PreserveWhitespace = $false
      $doc.LoadXml($t)
      return $doc
    } catch {
      return $null
    }
  }

  # Primero intentar tal como viene.
  # NO hacer HtmlDecode de entrada porque puede romper &amp; dentro de URLs.
  $doc = Parse-XmlText $content
  if ($doc) {
    return $doc
  }

  # Solo decodificar si viene como XML escapado: &lt;Invoice&gt;
  $trimmed = $content.Trim()

  if ($trimmed -match '&lt;\?xml|&lt;\s*(?:\w+:)?(Invoice|CreditNote|DebitNote)\b') {
    $decoded = [System.Net.WebUtility]::HtmlDecode($trimmed)
    $doc = Parse-XmlText $decoded

    if ($doc) {
      return $doc
    }
  }

  return $null
}

function Clean-Text([string]$value) {
  if ([string]::IsNullOrWhiteSpace($value)) {
    return ""
  }

  $s = $value.Trim()

  # Quitar caracteres de control problemáticos
  $s = $s -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ' '

  # Normalizar saltos de línea y espacios
  $s = $s -replace '\r?\n', ' '
  $s = $s -replace '\t', ' '
  $s = $s -replace '\s+', ' '

  # Normalizar comillas tipográficas a comillas normales
  $s = $s.Replace([char]0x201C, '"')
  $s = $s.Replace([char]0x201D, '"')
  $s = $s.Replace([char]0x2018, "'")
  $s = $s.Replace([char]0x2019, "'")

  return $s.Trim()
}




function Convertir-NumeroXml {
  param($Valor)

  if ($null -eq $Valor) { return $null }

  $s = [string]$Valor
  $s = $s.Trim()

  if ([string]::IsNullOrWhiteSpace($s)) { return $null }

  $s = $s -replace '[^\d,.\-]', ''

  if ([string]::IsNullOrWhiteSpace($s)) { return $null }

  $lastComma = $s.LastIndexOf(',')
  $lastDot = $s.LastIndexOf('.')

  if ($lastComma -gt $lastDot) {
    $s = $s -replace '\.', ''
    $s = $s -replace ',', '.'
  }
  elseif ($lastDot -gt $lastComma) {
    $s = $s -replace ',', ''
  }
  elseif ($lastComma -ge 0 -and $lastDot -lt 0) {
    $s = $s -replace ',', '.'
  }

  try {
    return [decimal]::Parse(
      $s,
      [System.Globalization.NumberStyles]::Any,
      [System.Globalization.CultureInfo]::InvariantCulture
    )
  }
  catch {
    return $null
  }
}

function Format-DecimalXml {
  param($Valor)

  if ($null -eq $Valor) { return "" }

  try {
    $d = [decimal]$Valor
  }
  catch {
    return ""
  }

  if ($d -eq 0) { return "" }

  return $d.ToString([System.Globalization.CultureInfo]::InvariantCulture)
}

function Obtener-IvaExactoXml {
  param(
    [System.Xml.XmlNode]$FacturaNode
  )

  if ($null -eq $FacturaNode) { return "" }

  [decimal]$ivaTotal = 0
  $encontroIva = $false

  try {
    # Solo TaxTotal de cabecera. No usar .//TaxSubtotal porque puede sumar líneas y duplicar el IVA.
    $subtotales = $FacturaNode.SelectNodes("./*[local-name()='TaxTotal']/*[local-name()='TaxSubtotal']")
  } catch {
    $subtotales = $null
  }

  if ($subtotales) {
    foreach ($sub in $subtotales) {
      $taxId = GetNodeText $sub @(
        "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='ID']"
      )

      $taxName = GetNodeText $sub @(
        "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='Name']"
      )

      $taxIdNorm = Normalize-TaxLabel $taxId
      $taxNameNorm = Normalize-TaxLabel $taxName

      $esIva = (
        $taxIdNorm -eq "01" -or
        $taxIdNorm -eq "IVA" -or
        $taxNameNorm -eq "IVA" -or
        $taxNameNorm -eq "VAT" -or
        $taxNameNorm -match "IMPUESTOSOBRELASVENTAS"
      )

      if ($esIva) {
        $amount = GetNodeText $sub @(
          "./*[local-name()='TaxAmount']"
        )

        $valor = Convertir-NumeroXml $amount

        if ($null -ne $valor) {
          $ivaTotal += $valor
          $encontroIva = $true
        }
      }
    }
  }

  if ($encontroIva) {
    return Format-DecimalXml $ivaTotal
  }

  return ""
}

function GetNodeText($node, [string[]]$paths) {
  foreach ($p in $paths) {
    try {
      $n = $node.SelectSingleNode($p)
    } catch {
      $n = $null
    }

    if ($n -and $n.InnerText) {
     $value = Clean-Text $n.InnerText
	if ($value -ne "") {
  	   return $value
	}
    }
  }
  return ""
}

function SumTaxFromLine($line) {
  $sum = 0.0
  $found = $false

  try {
    $taxNodes = $line.SelectNodes(".//*[local-name()='TaxTotal']/*[local-name()='TaxAmount']")
  } catch {
    $taxNodes = $null
  }

  if ($taxNodes) {
    foreach ($t in $taxNodes) {
      $raw = ""
      if ($t -and $t.InnerText) { $raw = $t.InnerText.Trim() }
      if ($raw -ne "") {
        $n = 0.0
        if ([double]::TryParse($raw, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
          $sum += $n
          $found = $true
        }
      }
    }
  }

  if ($found) {
    return [string]$sum
  }

  return ""
}

function Add-DecimalStrings([string]$current, [string]$valueToAdd) {
  $a = 0.0
  $b = 0.0

  if (-not [string]::IsNullOrWhiteSpace($current)) {
    [double]::TryParse(
      $current,
      [System.Globalization.NumberStyles]::Any,
      [System.Globalization.CultureInfo]::InvariantCulture,
      [ref]$a
    ) | Out-Null
  }

  if (-not [string]::IsNullOrWhiteSpace($valueToAdd)) {
    [double]::TryParse(
      $valueToAdd,
      [System.Globalization.NumberStyles]::Any,
      [System.Globalization.CultureInfo]::InvariantCulture,
      [ref]$b
    ) | Out-Null
  }

  return [string]($a + $b)
}

function Normalize-TaxLabel([string]$value) {
  if ([string]::IsNullOrWhiteSpace($value)) {
    return ""
  }

  $s = $value.ToUpperInvariant().Trim()
  $s = $s -replace '\s+', ''
  return $s
}

function Extract-Withholdings($doc) {
  $reteiva = ""
  $retefuente = ""
  $reteica = ""

  try {
    $subs = $doc.SelectNodes(
      "/*[local-name()='Invoice' or local-name()='CreditNote' or local-name()='DebitNote']/*[local-name()='WithholdingTaxTotal']/*[local-name()='TaxSubtotal']"
    )
  } catch {
    $subs = $null
  }

  if ($subs) {
    foreach ($sub in $subs) {
      $taxId = Normalize-TaxLabel (GetNodeText $sub @(
        "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='ID']"
      ))

      $taxName = Normalize-TaxLabel (GetNodeText $sub @(
        "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='Name']"
      ))

      $taxAmount = GetNodeText $sub @(
        "./*[local-name()='TaxAmount']"
      )

      if (
        $taxId -eq "05" -or
        $taxId -eq "RETEIVA" -or
        $taxName -eq "RETEIVA"
      ) {
        $reteiva = Add-DecimalStrings $reteiva $taxAmount
      }

      if (
        $taxId -eq "06" -or
        $taxId -eq "RETEFUENTE" -or
        $taxId -eq "RETERENTA" -or
        $taxName -eq "RETEFUENTE" -or
        $taxName -eq "RETERENTA"
      ) {
        $retefuente = Add-DecimalStrings $retefuente $taxAmount
      }

      if (
        $taxId -eq "07" -or
        $taxId -eq "RETEICA" -or
        $taxName -eq "RETEICA"
      ) {
        $reteica = Add-DecimalStrings $reteica $taxAmount
      }
    }
  }

  return [ordered]@{
    tiene_reteiva    = if ($reteiva -ne "") { "SI" } else { "NO" }
    valor_reteiva    = $reteiva

    tiene_retefuente = if ($retefuente -ne "") { "SI" } else { "NO" }
    valor_retefuente = $retefuente

    tiene_reteica    = if ($reteica -ne "") { "SI" } else { "NO" }
    valor_reteica    = $reteica
  }
}

function Add-DecimalStrings([string]$current, [string]$valueToAdd) {
  $a = 0.0
  $b = 0.0

  if (-not [string]::IsNullOrWhiteSpace($current)) {
    [double]::TryParse($current, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$a) | Out-Null
  }

  if (-not [string]::IsNullOrWhiteSpace($valueToAdd)) {
    [double]::TryParse($valueToAdd, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$b) | Out-Null
  }

  return [string]($a + $b)
}

function Normalize-TaxLabel([string]$value) {
  if ([string]::IsNullOrWhiteSpace($value)) {
    return ""
  }

  $s = $value.ToUpperInvariant().Trim()
  $s = $s -replace '\s+', ''
  return $s
}

# function Extract-Withholdings($doc) {
#   $retefuente = ""
#   $reteica = ""

#   try {
#     $subs = $doc.SelectNodes(
#       "/*[local-name()='Invoice' or local-name()='CreditNote' or local-name()='DebitNote']/*[local-name()='WithholdingTaxTotal']/*[local-name()='TaxSubtotal']"
#     )
#   } catch {
#     $subs = $null
#   }

#   if ($subs) {
#     foreach ($sub in $subs) {
#       $taxId = Normalize-TaxLabel (GetNodeText $sub @(
#         "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='ID']"
#       ))

#       $taxName = Normalize-TaxLabel (GetNodeText $sub @(
#         "./*[local-name()='TaxCategory']/*[local-name()='TaxScheme']/*[local-name()='Name']"
#       ))

#       $taxAmount = GetNodeText $sub @(
#         "./*[local-name()='TaxAmount']"
#       )

#       if (
#         $taxId -eq "06" -or
#         $taxId -eq "RETEFUENTE" -or
#         $taxId -eq "RETERENTA" -or
#         $taxName -eq "RETEFUENTE" -or
#         $taxName -eq "RETERENTA"
#       ) {
#         $retefuente = Add-DecimalStrings $retefuente $taxAmount
#       }

#       if (
#         $taxId -eq "07" -or
#         $taxId -eq "RETEICA" -or
#         $taxName -eq "RETEICA"
#       ) {
#         $reteica = Add-DecimalStrings $reteica $taxAmount
#       }
#     }
#   }

#   return [ordered]@{
#     tiene_retefuente = if ($retefuente -ne "") { "SI" } else { "NO" }
#     valor_retefuente = $retefuente
#     tiene_reteica    = if ($reteica -ne "") { "SI" } else { "NO" }
#     valor_reteica    = $reteica
#   }
# }


function Extract-InvoiceLines($doc) {
  $result = @()

  try {
    $lines = $doc.SelectNodes(
      "/*[local-name()='Invoice' or local-name()='CreditNote' or local-name()='DebitNote']/*[
        local-name()='InvoiceLine' or
        local-name()='CreditNoteLine' or
        local-name()='DebitNoteLine'
      ]"
    )
  } catch {
    $lines = $null
  }

  if (-not $lines) {
    return $result
  }

  $i = 0
  foreach ($line in $lines) {
    $i++

    $descripcion = GetNodeText $line @(
      ".//*[local-name()='Item']/*[local-name()='Description']",
      ".//*[local-name()='Item']/*[local-name()='Name']"
    )

    $cantidad = GetNodeText $line @(
      "./*[local-name()='InvoicedQuantity']",
      "./*[local-name()='CreditedQuantity']",
      "./*[local-name()='DebitedQuantity']"
    )

    $unidad = ""
    try {
      $qtyNode = $line.SelectSingleNode("./*[local-name()='InvoicedQuantity' or local-name()='CreditedQuantity' or local-name()='DebitedQuantity']")
      if ($qtyNode -and $qtyNode.Attributes["unitCode"]) {
        $unidad = $qtyNode.Attributes["unitCode"].Value
      }
    } catch {}

    $codigo = GetNodeText $line @(
      ".//*[local-name()='SellersItemIdentification']/*[local-name()='ID']",
      ".//*[local-name()='StandardItemIdentification']/*[local-name()='ID']",
      ".//*[local-name()='Item']/*[local-name()='ID']"
    )

    $valorUnitario = GetNodeText $line @(
      ".//*[local-name()='Price']/*[local-name()='PriceAmount']",
      ".//*[local-name()='BasePrice']/*[local-name()='PriceAmount']"
    )

    $subtotalLinea = GetNodeText $line @(
      "./*[local-name()='LineExtensionAmount']"
    )

    $impuestoLinea = SumTaxFromLine $line

    $totalLinea = ""
    if ($subtotalLinea -ne "" -and $impuestoLinea -ne "") {
      $a = 0.0
      $b = 0.0
      if (
        [double]::TryParse($subtotalLinea, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$a) -and
        [double]::TryParse($impuestoLinea, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$b)
      ) {
        $totalLinea = [string]($a + $b)
      }
    }

    $result += [pscustomobject][ordered]@{
    linea          = $i
    codigo         = $codigo
    descripcion    = $descripcion
    cantidad       = $cantidad
    unidad         = $unidad
    valor_unitario = $valorUnitario
    subtotal_linea = $subtotalLinea
    impuesto_linea = $impuestoLinea
  	total_linea    = $totalLinea
    }
  }

  return $result
}




function Get-InvoiceRootNode($doc) {
  if (-not $doc -or -not $doc.DocumentElement) {
    return $null
  }

  $rootName = $doc.DocumentElement.LocalName

  if ($rootName -in @("Invoice", "CreditNote", "DebitNote")) {
    return $doc.DocumentElement
  }

  try {
    return $doc.SelectSingleNode("//*[local-name()='Invoice' or local-name()='CreditNote' or local-name()='DebitNote']")
  } catch {
    return $null
  }
}

function Extract-InvoiceLike($doc) {
  $root = Get-InvoiceRootNode $doc

  if (-not $root) {
    return New-EmptyResult
  }

  $ret = Extract-Withholdings $doc

  return [ordered]@{
    numero_factura  = GetNodeText $root @(
      "./*[local-name()='ID']"
    )

    fecha_factura   = GetNodeText $root @(
      "./*[local-name()='IssueDate']"
    )

    hora_factura    = GetNodeText $root @(
      "./*[local-name()='IssueTime']"
    )

    moneda          = GetNodeText $root @(
      "./*[local-name()='DocumentCurrencyCode']"
    )

    emisor          = GetNodeText $root @(
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyLegalEntity']/*[local-name()='RegistrationName']",
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyTaxScheme']/*[local-name()='RegistrationName']",
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyName']/*[local-name()='Name']"
    )

    nit_emisor      = GetNodeText $root @(
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyTaxScheme']/*[local-name()='CompanyID']",
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyLegalEntity']/*[local-name()='CompanyID']",
      "./*[local-name()='AccountingSupplierParty']//*[local-name()='PartyIdentification']/*[local-name()='ID']"
    )

    cliente         = GetNodeText $root @(
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyLegalEntity']/*[local-name()='RegistrationName']",
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyTaxScheme']/*[local-name()='RegistrationName']",
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyName']/*[local-name()='Name']"
    )

    nit_cliente     = GetNodeText $root @(
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyTaxScheme']/*[local-name()='CompanyID']",
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyLegalEntity']/*[local-name()='CompanyID']",
      "./*[local-name()='AccountingCustomerParty']//*[local-name()='PartyIdentification']/*[local-name()='ID']"
    )

    subtotal        = GetNodeText $root @(
      "./*[local-name()='LegalMonetaryTotal']/*[local-name()='LineExtensionAmount']",
      "./*[local-name()='RequestedMonetaryTotal']/*[local-name()='LineExtensionAmount']"
    )

    total_sin_iva   = GetNodeText $root @(
      "./*[local-name()='LegalMonetaryTotal']/*[local-name()='TaxExclusiveAmount']",
      "./*[local-name()='RequestedMonetaryTotal']/*[local-name()='TaxExclusiveAmount']"
    )

    iva             = Obtener-IvaExactoXml -FacturaNode $root

    total_con_iva   = GetNodeText $root @(
      "./*[local-name()='LegalMonetaryTotal']/*[local-name()='TaxInclusiveAmount']",
      "./*[local-name()='RequestedMonetaryTotal']/*[local-name()='TaxInclusiveAmount']"
    )

    total           = GetNodeText $root @(
      "./*[local-name()='LegalMonetaryTotal']/*[local-name()='PayableAmount']",
      "./*[local-name()='RequestedMonetaryTotal']/*[local-name()='PayableAmount']"
    )

    cufe            = GetNodeText $root @(
      "./*[local-name()='UUID']"
    )

    productos         = @(Extract-InvoiceLines $doc)

    tiene_reteiva     = if ($ret.tiene_reteiva) { $ret.tiene_reteiva } else { "NO" }
    valor_reteiva     = $ret.valor_reteiva

    tiene_retefuente  = if ($ret.tiene_retefuente) { $ret.tiene_retefuente } else { "NO" }
    valor_retefuente  = $ret.valor_retefuente

    tiene_reteica     = if ($ret.tiene_reteica) { $ret.tiene_reteica } else { "NO" }
    valor_reteica     = $ret.valor_reteica
  }
}

function Extract-AttachedDocument($doc) {
  return [ordered]@{
    numero_factura  = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']/*[local-name()='ParentDocumentID']",
      "/*[local-name()='AttachedDocument']//*[local-name()='DocumentReference']/*[local-name()='ID']"
    )

    fecha_factura   = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']/*[local-name()='IssueDate']"
    )

    hora_factura    = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']/*[local-name()='IssueTime']"
    )

    moneda          = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='DocumentCurrencyCode']"
    )

    emisor          = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='SenderParty']//*[local-name()='RegistrationName']",
      "/*[local-name()='AttachedDocument']//*[local-name()='SenderParty']//*[local-name()='Name']"
    )

    nit_emisor      = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='SenderParty']//*[local-name()='CompanyID']"
    )

    cliente         = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='ReceiverParty']//*[local-name()='RegistrationName']",
      "/*[local-name()='AttachedDocument']//*[local-name()='ReceiverParty']//*[local-name()='Name']"
    )

    nit_cliente     = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='ReceiverParty']//*[local-name()='CompanyID']"
    )

    subtotal        = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='LineExtensionAmount']"
    )

    total_sin_iva   = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='TaxExclusiveAmount']"
    )

    iva             = ""

    total_con_iva   = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='TaxInclusiveAmount']"
    )

    total           = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='PayableAmount']"
    )

    productos         = @()

    tiene_reteiva     = "NO"
    valor_reteiva     = ""

    tiene_retefuente  = "NO"
    valor_retefuente  = ""

    tiene_reteica     = "NO"
    valor_reteica     = ""

    cufe            = GetFirstFromDoc $doc @(
      "/*[local-name()='AttachedDocument']//*[local-name()='UUID' and (@schemeName='CUFE-CUDE' or @schemeName='CUFE')]",
      "/*[local-name()='AttachedDocument']//*[local-name()='UUID']"
    )
  }
}

try {
  [xml]$x = Get-Content -LiteralPath $xmlPath -Raw -ErrorAction Stop
} catch {
  $result = [ordered]@{
    zip_name            = $zipName
    xml_path            = $xmlPath
    pdf_path            = $pdfPath
    tipo_documento      = ""
    numero_factura      = ""
    fecha_factura       = ""
    hora_factura        = ""
    moneda              = ""
    emisor              = ""
    nit_emisor          = ""
    cliente             = ""
    nit_cliente         = ""
    subtotal            = ""
    total_sin_iva       = ""
    iva                 = ""
    total_con_iva       = ""
    total               = ""
    cufe                = ""
    productos           = @()

    tiene_reteiva       = "NO"
    valor_reteiva       = ""

    tiene_retefuente    = "NO"
    valor_retefuente    = ""

    tiene_reteica       = "NO"
    valor_reteica       = ""

    estado_extraccion   = "ERROR_XML"
    error               = "No se pudo leer el XML: $($_.Exception.Message)"
  }

  $result | ConvertTo-Json -Compress -Depth 10
  exit 0
}

$rootName = $x.DocumentElement.LocalName
$estado = "OK"
$errorMsg = ""
$tipoDocumentoSalida = $rootName
$data = New-EmptyResult

if ($rootName -in @("Invoice", "CreditNote", "DebitNote")) {
  $data = Extract-InvoiceLike $x
}
elseif ($rootName -eq "AttachedDocument") {
  $embeddedDoc = $null
  $embeddedTipo = ""

  try {
    $descNodes = $x.SelectNodes(
      "/*[local-name()='AttachedDocument']//*[local-name()='Attachment']//*[local-name()='ExternalReference']/*[local-name()='Description']"
    )
  } catch {
    $descNodes = $null
  }

  if ($descNodes) {
    foreach ($desc in $descNodes) {
      $raw = [string]$desc.InnerText

      if ([string]::IsNullOrWhiteSpace($raw)) {
        continue
      }

      $contieneFactura =
        ($raw -match '<\s*(?:\w+:)?(Invoice|CreditNote|DebitNote)\b') -or
        ($raw -match '&lt;\s*(?:\w+:)?(Invoice|CreditNote|DebitNote)\b')

      if (-not $contieneFactura) {
        continue
      }

      $tmpDoc = TryParseXmlString $raw

      if (
        $tmpDoc -and
        $tmpDoc.DocumentElement -and
        ($tmpDoc.DocumentElement.LocalName -in @("Invoice", "CreditNote", "DebitNote"))
      ) {
        $embeddedDoc = $tmpDoc
        $embeddedTipo = $tmpDoc.DocumentElement.LocalName
        break
      }
    }
  }

  if ($embeddedDoc) {
    $data = Extract-InvoiceLike $embeddedDoc
    $tipoDocumentoSalida = "AttachedDocument->$embeddedTipo"

    if (
      [string]::IsNullOrWhiteSpace($data.numero_factura) -and
      [string]::IsNullOrWhiteSpace($data.cufe) -and
      [string]::IsNullOrWhiteSpace($data.total)
    ) {
      $estado = "OK_EMBEDDED_SIN_DATOS"
      $errorMsg = "Se encontró XML embebido tipo $embeddedTipo, pero no se pudieron extraer campos principales"
    } else {
      $estado = "OK_EMBEDDED"
    }
  }
  else {
    $data = Extract-AttachedDocument $x
    $estado = "ATTACHEDDOCUMENT"
    $errorMsg = "El XML encontrado es AttachedDocument y no se pudo extraer una Invoice/CreditNote/DebitNote embebida"
  }
}
else {
  $estado = "TIPO_NO_SOPORTADO"
  $errorMsg = "Tipo de documento no soportado: $rootName"
}

$result = [ordered]@{
  zip_name            = $zipName
  xml_path            = $xmlPath
  pdf_path            = $pdfPath
  tipo_documento      = $tipoDocumentoSalida
  numero_factura      = $data.numero_factura
  fecha_factura       = $data.fecha_factura
  hora_factura        = $data.hora_factura
  moneda              = $data.moneda
  emisor              = $data.emisor
  nit_emisor          = $data.nit_emisor
  cliente             = $data.cliente
  nit_cliente         = $data.nit_cliente
  subtotal            = $data.subtotal
  total_sin_iva       = $data.total_sin_iva
  iva                 = $data.iva
  total_con_iva       = $data.total_con_iva
  total               = $data.total
  cufe                = $data.cufe
  productos           = @($data.productos)

  tiene_reteiva       = $data.tiene_reteiva
  valor_reteiva       = $data.valor_reteiva

  tiene_retefuente    = $data.tiene_retefuente
  valor_retefuente    = $data.valor_retefuente

  tiene_reteica       = $data.tiene_reteica
  valor_reteica       = $data.valor_reteica

  estado_extraccion   = $estado
  error               = $errorMsg
}


$result | ConvertTo-Json -Compress -Depth 10