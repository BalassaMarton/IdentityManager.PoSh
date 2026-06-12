<#
.SYNOPSIS
  Creates a new IT Shop structure for testing.

.DESCRIPTION
  Builds an IT Shop test fixture containing:
    - A service category hierarchy (AccProductGroup tree).
    - Service items (AccProduct) randomly assigned to categories. Each service item is bound to the
      preconfigured "Recipient's manager" approval policy (UID_PWODecisionMethod) so the products
      are enabled in the IT Shop. The approval policy is only referenced, never created or modified.
    - One shop (ITShopOrg, ITShopInfo='SH'): 'Shop'.
    - One shelf (ITShopInfo='BO') under the shop: 'Shelf'.
    - One customer node (ITShopInfo='CU') under the shop: 'Customer'.
    - Optionally (when -ResourceTypes is supplied) wrapper entities and ITShopOrgHas... links so
      each product is bound to exactly one shelf. The wrapper kind is picked randomly per product
      from the supplied set:
        - 'QERResource'  — standard requestable resource. The identity holds the assignment until
          they (or an approver) cancel it.
        - 'QERReuse'     — multi-request resource. The identity can request it multiple times;
          requests are auto-canceled after approval and the resource is NOT explicitly assigned.
        - 'QERReuseUS'   — multi-request/unsubscribable resource. The identity can request it
          multiple times and the assignment is held until explicitly returned.
    - Direct PersonInITShopOrg assignments so the provided identities become customers of
      'Customer' only. When -PersonUID is not supplied, a single Person is generated (tagged
      with TestId on CustomProperty01) and used as the customer.

  All created entities have a naming scheme that reflects their position in the parent category. This
  can be used to verify that the correct category structure is displayed on the portal.

  All created entities are tagged on CustomProperty01 with TestId for isolated cleanup.
  Display names get TestLabel appended (when supplied).

  To delete the data after testing, run below script with the same TestId that was used for creation.

  ```sql
  DECLARE @TestId VARCHAR(255) = '<TestId>';
  UPDATE ITShopOrgHasQERReuse SET XOrigin = 0
    WHERE UID_QERReuse IN (SELECT UID_QERReuse FROM QERReuse WHERE CustomProperty01 = @TestId);
  UPDATE ITShopOrgHasQERReuseUS SET XOrigin = 0
    WHERE UID_QERReuseUS IN (SELECT UID_QERReuseUS FROM QERReuseUS WHERE CustomProperty01 = @TestId);
  UPDATE ITShopOrgHasQERResource SET XOrigin = 0
    WHERE UID_QERResource IN (SELECT UID_QERResource FROM QERResource WHERE CustomProperty01 = @TestId);
  DELETE FROM ITShopOrgHasQERReuse
    WHERE UID_QERReuse IN (SELECT UID_QERReuse FROM QERReuse WHERE CustomProperty01 = @TestId);
  DELETE FROM ITShopOrgHasQERReuseUS
    WHERE UID_QERReuseUS IN (SELECT UID_QERReuseUS FROM QERReuseUS WHERE CustomProperty01 = @TestId);
  DELETE FROM ITShopOrgHasQERResource
    WHERE UID_QERResource IN (SELECT UID_QERResource FROM QERResource WHERE CustomProperty01 = @TestId);
  DELETE FROM QERReuse     WHERE CustomProperty01 = @TestId;
  DELETE FROM QERReuseUS   WHERE CustomProperty01 = @TestId;
  DELETE FROM QERResource  WHERE CustomProperty01 = @TestId;
  DELETE FROM ITShopOrg WHERE CustomProperty01 = @TestId;
  DELETE FROM BaseTree WHERE UID_AccProduct IN (SELECT UID_AccProduct FROM AccProduct WHERE CustomProperty01 = @TestId);
  DELETE FROM AccProduct WHERE CustomProperty01 = @TestId;
  DELETE FROM AccProductGroup WHERE CustomProperty01 = @TestId;
  DELETE FROM Person WHERE CustomProperty01 = @TestId;
  ```

.PARAMETER SqlServer
  The SQL server to connect to.

.PARAMETER Sqluser
  The SQL user to connect to the SQL server.

.PARAMETER SqluserPwd
  The password for the SQL user.

.PARAMETER DbName
  The Identity Manager database to use.

.PARAMETER AuthenticationString
  Identity Manager authentication string (e.g. 'Module=DialogUser;User=viadmin;Password=***')

.PARAMETER PersonUID
  The UIDs of Person entities who must be able to access the shop. When omitted, a new Person
  is generated and tagged with TestId on CustomProperty01.

.PARAMETER TestId
  Value written to CustomProperty01 on every generated entity. Defaults to a new GUID.

.PARAMETER TestLabel
  Optional label appended to the display name of generated entities.

.PARAMETER ProductCategories
  Number of service categories (AccProductGroup) to generate. Defaults to 100.

.PARAMETER Products
  Number of service items (AccProduct) to generate. Defaults to 100.

.PARAMETER MinProductsPerCategory
  Minimum number of service items each generated category must receive before any category can
  receive an additional one. Defaults to 0 (purely random distribution). When supplied,
  MinProductsPerCategory * ProductCategories must be <= Products.

.PARAMETER HieararchyLevel
  Depth of the service category hierarchy. Defaults to 3. When -RootCategoryUID is supplied,
  this is the depth of the generated subtree underneath that root category.

.PARAMETER RootCategoryUID
  UID of an existing AccProductGroup to use as the root for the generated category hierarchy.
  When supplied, all level-1 categories created by this script become children of that root
  category instead of being top-level.

.PARAMETER BatchSize
  Maximum number of entities queued into a single unit of work before it is committed.
  Larger values trade memory and SQL transaction size for fewer round-trips. Defaults to 1000.

.PARAMETER ProductFilePath
  Base path of an Identity Manager client install used to load the product DLLs.

.PARAMETER ResourceTypes
  Resource wrapper kinds to create on top of each product. Accepts any combination of
  'QERResource', 'QERReuse', 'QERReuseUS'. For each product a kind is chosen randomly from the
  supplied set, and the matching wrapper plus its ITShopOrgHas... shelf assignment is created.
  When omitted (the default) no wrappers and no shelf assignments are created.
#>
Param (
  [parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string] $SqlServer,

  [parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string] $Sqluser,

  [parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string] $SqluserPwd,

  [parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string] $DbName,

  [parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string] $AuthenticationString,

  [parameter(Mandatory = $false)]
  [string[]] $PersonUID,

  [parameter(Mandatory = $false)]
  [string] $TestId = [Guid]::NewGuid().ToString(),

  [parameter(Mandatory = $false)]
  [string] $TestLabel = '',

  [parameter(Mandatory = $false)]
  [int] $ProductCategories = 100,

  [parameter(Mandatory = $false)]
  [int] $Products = 100,

  [parameter(Mandatory = $false)]
  [ValidateRange(0, [int]::MaxValue)]
  [int] $MinProductsPerCategory = 0,

  [parameter(Mandatory = $false)]
  [int] $HieararchyLevel = 3,

  [parameter(Mandatory = $false)]
  [string] $RootCategoryUID = '',

  [parameter(Mandatory = $false)]
  [ValidateRange(1, 100000)]
  [int] $BatchSize = 1000,

  [parameter(Mandatory = $false)]
  [ValidateNotNullOrEmpty()]
  [string] $ProductFilePath = 'D:\ClientTools',

  [parameter(Mandatory = $false)]
  [ValidateSet('QERResource', 'QERReuse', 'QERReuseUS')]
  [string[]] $ResourceTypes = @('QERResource', 'QERReuse', 'QERReuseUS')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'
$DebugPreference = 'SilentlyContinue'
$ProgressPreference = 'Continue'

$reportingGranularity = 100

Import-Module $(Join-Path "$PSScriptRoot" -ChildPath ".." | Join-Path -ChildPath 'PSIdentityManagerUtils' | Join-Path -ChildPath 'PSIdentityManagerUtils.psm1')

trap {
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

    Write-Host ''
    Write-Host "[$ts] ERROR: $_"
    Write-Host ''

    if ($_.ScriptStackTrace) {
        Write-Host "[$ts] --- Stack Trace ---"
        ($_.ScriptStackTrace -split '\r?\n') | Where-Object { $_.Trim() } | ForEach-Object {
            Write-Host "[$ts] $_"
        }
        Write-Host ''
    }

    Write-Host "[$ts] Exception Type: $($_.Exception.GetType().FullName)"
    Write-Host "[$ts] Exception Message: $($_.Exception.Message)"

    $inner = $_.Exception.InnerException
    $level = 1
    while ($inner) {
        Write-Host ''
        Write-Host "[$ts] Inner Exception [$level]:"
        Write-Host "[$ts]   Type: $($inner.GetType().FullName)"
        Write-Host "[$ts]   Message: $($inner.Message)"
        $inner = $inner.InnerException
        $level++
    }

    Write-Host ''
    Exit 1
}

function Format-DisplayName {
  param (
    [parameter(Mandatory = $true)]
    [string] $Name
  )
  if ([string]::IsNullOrWhiteSpace($TestLabel)) {
    return $Name
  }
  return "$Name $TestLabel"
}

$connectionString = "Data Source=$SqlServer;Initial Catalog=$DbName;User ID=$Sqluser;Password=$SqluserPwd;Pooling=False"

$modulesToAdd = 'QER'

$session = New-IdentityManagerSession `
  -ConnectionString $connectionString `
  -AuthenticationString $AuthenticationString `
  -ProductFilePath $ProductFilePath `
  -ModulesToAdd $modulesToAdd

$startTimeTotal = $(Get-Date)

Write-Information "Session for $($session.Display)"
Write-Information "[*] TestId = '$TestId'"
if (-not [string]::IsNullOrWhiteSpace($TestLabel)) {
  Write-Information "[*] TestLabel = '$TestLabel'"
}

# Look up the preconfigured approval policy assigned to every generated service item. Without an
# approval policy (UID_PWODecisionMethod) the products are disabled in the IT Shop. This policy is
# only read here - it is never created, changed or removed.
$approvalPolicyName = "Recipient's manager"
$approvalPolicyFilter = "Ident_PWODecisionMethod = '{0}'" -f ($approvalPolicyName -replace "'", "''")
$approvalPolicy = @(Get-Entity -Session $session -Type 'PWODecisionMethod' -Filter $approvalPolicyFilter -ResultSize 2)
if ($approvalPolicy.Count -eq 0) {
  throw "Approval policy '$approvalPolicyName' was not found in the database. This preconfigured policy is required to enable the generated service items in the IT Shop."
}
$approvalPolicyUid = $approvalPolicy[0].UID_PWODecisionMethod
Write-Information "[*] Using approval policy '$approvalPolicyName' (UID = $approvalPolicyUid) for all service items"

if ($MinProductsPerCategory -gt 0 -and ($MinProductsPerCategory * $ProductCategories) -gt $Products) {
  throw "MinProductsPerCategory ($MinProductsPerCategory) * ProductCategories ($ProductCategories) = $($MinProductsPerCategory * $ProductCategories) exceeds Products ($Products). Increase -Products or decrease -MinProductsPerCategory / -ProductCategories."
}

# Holds the currently open unit of work plus the number of entities queued into it. Entities are
# flushed to the database whenever the queued count reaches $BatchSize so that we keep the working
# set bounded regardless of how many rows are being generated.
$script:BatchState = [pscustomobject]@{
  Uow         = $null
  Count       = 0
  BatchNumber = 0
  TotalSaved  = 0
}

function Initialize-Batch {
  if ($null -eq $script:BatchState.Uow) {
    $script:BatchState.Uow = New-UnitOfWork -Session $session
    $script:BatchState.Count = 0
    $script:BatchState.BatchNumber++
  }
}

function Add-EntityToBatch {
  param (
    [parameter(Mandatory = $true)] $Entity
  )
  Initialize-Batch
  $Entity | Add-UnitOfWorkEntity -UnitOfWork $script:BatchState.Uow
  $script:BatchState.Count++
}

# Flush the currently open unit of work. Pass -OnlyIfFull to flush only when the threshold has
# been reached - this is what the per-entity producer loops call after every entity to keep
# related rows (e.g. product + wrapper + shelf assignment) together in the same transaction.
function Save-Batch {
  param (
    [switch] $OnlyIfFull
  )
  if ($null -eq $script:BatchState.Uow) {
    return
  }
  if ($OnlyIfFull -and $script:BatchState.Count -lt $BatchSize) {
    return
  }
  if ($script:BatchState.Count -gt 0) {
    Save-UnitOfWork $script:BatchState.Uow
    $script:BatchState.TotalSaved += $script:BatchState.Count
  } else {
    $script:BatchState.Uow.Dispose()
  }
  $script:BatchState.Uow = $null
  $script:BatchState.Count = 0
}

$rnd = [System.Random]::new()

#
# 1. Build the service category (AccProductGroup) tree.
#    Categories are persisted in $BatchSize chunks; only lightweight metadata (UID, level, path,
#    running product count) is kept in memory so that subsequent batches can still pick random
#    parents and product naming can stay unique per category.
#
Write-Information "[*] Creating $ProductCategories service categories with up to $HieararchyLevel levels (batch size $BatchSize)"

$categoriesByLevel = @{}
for ($lvl = 1; $lvl -le $HieararchyLevel; $lvl++) {
  $categoriesByLevel[$lvl] = New-Object 'System.Collections.Generic.List[object]'
}
$allCategories = New-Object 'System.Collections.Generic.List[object]'
# Tracks how many direct children each parent already has. The root bucket is keyed by ''.
$childCounts = @{ '' = 0 }

Write-Progress -Id 1 -Activity 'Creating service categories' -Status "0 / $ProductCategories" -PercentComplete 0

for ($i = 1; $i -le $ProductCategories; $i++) {
  if ($i -le $HieararchyLevel) {
    $level = $i
  } else {
    $level = $rnd.Next(2, $HieararchyLevel + 1)
  }

  $parentUid = $null
  $parentPath = ''
  if ($level -gt 1) {
    $parentCandidates = $categoriesByLevel[$level - 1]
    if ($parentCandidates.Count -gt 0) {
      $parent = $parentCandidates[$rnd.Next(0, $parentCandidates.Count)]
      $parentUid = $parent.UID_AccProductGroup
      $parentPath = $parent.CategoryPath
    }
  } elseif (-not [string]::IsNullOrWhiteSpace($RootCategoryUID)) {
    $parentUid = $RootCategoryUID
  }

  $parentKey = if ($null -eq $parentUid) { '' } else { $parentUid }
  if (-not $childCounts.ContainsKey($parentKey)) {
    $childCounts[$parentKey] = 0
  }
  $childCounts[$parentKey]++
  $indexWithinParent = $childCounts[$parentKey]

  $categoryPath = if ([string]::IsNullOrEmpty($parentPath)) {
    "$indexWithinParent"
  } else {
    "$parentPath/$indexWithinParent"
  }
  $categoryName = Format-DisplayName -Name "Category $categoryPath"

  $category = New-AccProductGroup `
    -Ident_AccProductGroup $categoryName `
    -Description "Test service category $categoryPath" `
    -CustomProperty01 $TestId `
    -Unsaved

  if ($null -ne $parentUid) {
    $category.UID_AccProductGroupParent = $parentUid
  }

  Add-EntityToBatch -Entity $category

  # Keep only lightweight metadata - the full entity object is no longer needed once it has been
  # queued (and very soon committed) to the database.
  $meta = [pscustomobject]@{
    UID_AccProductGroup = $category.UID_AccProductGroup
    Level               = $level
    CategoryPath        = $categoryPath
    ProductCount        = 0
  }
  $categoriesByLevel[$level].Add($meta) | Out-Null
  $allCategories.Add($meta) | Out-Null

  if ($i % $reportingGranularity -eq 0) {
    Write-Progress -Id 1 -Activity 'Creating service categories' -Status "$i / $ProductCategories" -PercentComplete (($i / $ProductCategories) * 100)
  }

  Save-Batch -OnlyIfFull
}
Save-Batch
Write-Progress -Id 1 -Activity 'Creating service categories' -Completed

#
# 2. Create the two shops, two shelves and two customer nodes. These have to exist in the database
#    before products and person assignments can reference them, so we commit them right away in
#    their own small unit of work.
#

Write-Information '[*] Creating shops, shelves and customer nodes'

$shop = New-ITShopOrg `
  -Ident_Org (Format-DisplayName -Name 'Shop') `
  -ITShopInfo 'SH' `
  -InternalName (Format-DisplayName -Name 'Shop') `
  -Description 'Test IT Shop the supplied identities can access.' `
  -CustomProperty01 $TestId `
  -Unsaved

$shelf = New-ITShopOrg `
  -Ident_Org (Format-DisplayName -Name 'Shelf') `
  -ITShopInfo 'BO' `
  -InternalName (Format-DisplayName -Name 'Shelf') `
  -Description 'Shelf of the shop.' `
  -CustomProperty01 $TestId `
  -Unsaved
$shelf.UID_ParentITShopOrg = $shop.UID_ITShopOrg

  $customer = New-ITShopOrg `
  -Ident_Org (Format-DisplayName -Name 'Customer') `
  -ITShopInfo 'CU' `
  -InternalName (Format-DisplayName -Name 'Customer') `
  -Description 'Customer node of the shop.' `
  -CustomProperty01 $TestId `
  -Unsaved
$customer.UID_ParentITShopOrg = $shop.UID_ITShopOrg

Add-EntityToBatch -Entity $shop
Add-EntityToBatch -Entity $shelf
Add-EntityToBatch -Entity $customer
Save-Batch

#
# 3. Create the products together with their resource wrappers and shelf assignments. Each
#    product (plus wrapper plus assignment when -ResourceTypes is supplied) is generated, added
#    to the current batch, and flushed once the batch reaches $BatchSize entities. Nothing about
#    the previous products is kept in memory.
#

if ($ResourceTypes.Count -gt 0) {
  Write-Information "[*] Creating $Products service items + resource wrappers + shelf assignments (types: $($ResourceTypes -join ', '), batch size $BatchSize)"
} else {
  Write-Information "[*] Creating $Products service items (batch size $BatchSize, no resource wrappers - use -ResourceTypes to enable)"
}

function Add-ProductOnShelf {
  param (
    [parameter(Mandatory = $true)] $Product,
    [parameter(Mandatory = $true)] [string] $UID_ITShopOrg,
    [parameter(Mandatory = $true)] [ValidateSet('QERResource', 'QERReuse', 'QERReuseUS')]
    [string] $ResourceType
  )

  switch ($ResourceType) {
    'QERResource' {
      $wrapper = New-QERResource `
        -Ident_QERResource $Product.Ident_AccProduct `
        -Description "Resource wrapper for $($Product.Ident_AccProduct)" `
        -IsForITShop 1 `
        -IsITShopOnly 1 `
        -UID_AccProduct $Product.UID_AccProduct `
        -CustomProperty01 $TestId `
        -Unsaved
      Add-EntityToBatch -Entity $wrapper

      $assignment = New-ITShopOrgHasQERResource `
        -UID_QERResource $wrapper.UID_QERResource `
        -UID_ITShopOrg $UID_ITShopOrg `
        -Unsaved
      Add-EntityToBatch -Entity $assignment
    }
    'QERReuse' {
      $wrapper = New-QERReuse `
        -Ident_QERReuse $Product.Ident_AccProduct `
        -Description "Reuse wrapper for $($Product.Ident_AccProduct)" `
        -IsForITShop 1 `
        -IsITShopOnly 1 `
        -UID_AccProduct $Product.UID_AccProduct `
        -CustomProperty01 $TestId `
        -Unsaved
      Add-EntityToBatch -Entity $wrapper

      $assignment = New-ITShopOrgHasQERReuse `
        -UID_QERReuse $wrapper.UID_QERReuse `
        -UID_ITShopOrg $UID_ITShopOrg `
        -Unsaved
      Add-EntityToBatch -Entity $assignment
    }
    'QERReuseUS' {
      $wrapper = New-QERReuseUS `
        -Ident_QERReuseUS $Product.Ident_AccProduct `
        -Description "ReuseUS wrapper for $($Product.Ident_AccProduct)" `
        -IsForITShop 1 `
        -IsITShopOnly 1 `
        -UID_AccProduct $Product.UID_AccProduct `
        -CustomProperty01 $TestId `
        -Unsaved
      Add-EntityToBatch -Entity $wrapper

      $assignment = New-ITShopOrgHasQERReuseUS `
        -UID_QERReuseUS $wrapper.UID_QERReuseUS `
        -UID_ITShopOrg $UID_ITShopOrg `
        -Unsaved
      Add-EntityToBatch -Entity $assignment
    }
  }
}

Write-Progress -Id 2 -Activity 'Creating service items' -Status "0 / $Products" -PercentComplete 0

# Categories that have not yet reached MinProductsPerCategory. While non-empty, products are
# assigned exclusively to entries from this list so every category hits the floor before any
# extra product is distributed. Once empty (or when MinProductsPerCategory is 0) we fall back
# to picking from the full $AllCategories pool.
$underfilledCategories = New-Object 'System.Collections.Generic.List[object]'
if ($MinProductsPerCategory -gt 0) {
  foreach ($cat in $allCategories) {
    $underfilledCategories.Add($cat) | Out-Null
  }
}

for ($i = 1; $i -le $Products; $i++) {
  # Distribute roughly half / half but deterministically per index.
  if ($underfilledCategories.Count -gt 0) {
    $idx = $rnd.Next(0, $underfilledCategories.Count)
    $category = $underfilledCategories[$idx]
    $category.ProductCount++
    if ($category.ProductCount -ge $MinProductsPerCategory) {
      $underfilledCategories.RemoveAt($idx)
    }
  } else {
    $category = $allCategories[$rnd.Next(0, $allCategories.Count)]
    $category.ProductCount++
  }
  $productPath = "$($category.CategoryPath)/$($category.ProductCount)"

  $baseName = "Product $productPath"
  $name = Format-DisplayName -Name $baseName

  $product = New-AccProduct `
    -Ident_AccProduct $name `
    -Description "Test service item $productPath" `
    -ArticleCode $name `
    -UID_AccProductGroup $category.UID_AccProductGroup `
    -UID_PWODecisionMethod $approvalPolicyUid `
    -CustomProperty01 $TestId `
    -Unsaved
  Add-EntityToBatch -Entity $product

  if ($ResourceTypes.Count -gt 0) {
    $shelfUid = $shelf.UID_ITShopOrg
    $kind = $ResourceTypes[$rnd.Next(0, $ResourceTypes.Count)]
    Add-ProductOnShelf -Product $product -UID_ITShopOrg $shelfUid -ResourceType $kind
  }

  # Flush only after all rows for the current product have been queued so the product, its wrapper
  # and the shelf assignment always end up in the same transaction.
  Save-Batch -OnlyIfFull

  if ($i % $reportingGranularity -eq 0) {
    Write-Progress -Id 2 -Activity 'Creating service items' -Status "$i / $Products" -PercentComplete (($i / $Products) * 100)
  }
}
Save-Batch
Write-Progress -Id 2 -Activity 'Creating service items' -Completed

#
# 4. Persons -> Customer (direct assignment).
#    Batched as well so very large -PersonUID inputs do not blow up the transaction.
#    When -PersonUID was not supplied, a single Person is generated here and tagged with
#    TestId on CustomProperty01 so that RemoveFakeITShop can clean it up.
#

if ($null -eq $PersonUID -or $PersonUID.Count -eq 0) {
  $generatedPersonName = Format-DisplayName -Name 'Person'
  Write-Information "[*] No -PersonUID supplied; generating a Person tagged with TestId"

  $generatedPerson = New-Person `
    -FirstName 'Fake' `
    -LastName $generatedPersonName `
    -Description 'Test identity for fake IT Shop.' `
    -CustomProperty01 $TestId `
    -Unsaved

  Add-EntityToBatch -Entity $generatedPerson
  $PersonUID = @($generatedPerson.UID_Person)
}

Write-Information "[*] Assigning $($PersonUID.Count) identities to the customer node (batch size $BatchSize)"

$personIndex = 0
Write-Progress -Id 4 -Activity 'Assigning identities to the customer node' -Status "0 / $($PersonUID.Count)" -PercentComplete 0

foreach ($uid in $PersonUID) {
  $personIndex++

  $assignment = New-PersonInITShopOrg `
    -UID_Person $uid `
    -UID_ITShopOrg $customer.UID_ITShopOrg `
    -Unsaved

  Add-EntityToBatch -Entity $assignment
  Save-Batch -OnlyIfFull
  
  if ($personIndex % $reportingGranularity -eq 0) {
    Write-Progress -Id 4 -Activity 'Assigning identities to the customer node' -Status "$personIndex / $($PersonUID.Count)" -PercentComplete (($personIndex / $PersonUID.Count) * 100)
  }
}
Save-Batch
Write-Progress -Id 4 -Activity 'Assigning identities to the customer node' -Completed

Write-Information "[*] Persisted $($script:BatchState.TotalSaved) entities across $($script:BatchState.BatchNumber) batch(es)"

Write-Information 'Closing connection'
Remove-IdentityManagerSession -Session $session

$elapsedTimeTotal = New-TimeSpan $startTimeTotal $(Get-Date)
Write-Information "[*] Total runtime: $elapsedTimeTotal"
Write-Information "[*] TestId for cleanup: '$TestId'"

