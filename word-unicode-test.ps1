param(
  [string]$BaseText = "こんにちは",
  [int]$Repeat = 10
)

$ErrorActionPreference = "Stop"

function ConvertFrom-CodePoint {
  param([int]$CodePoint)

  if ($CodePoint -le 0xFFFF) {
    return [string][char]$CodePoint
  }

  $value = $CodePoint - 0x10000
  $high = 0xD800 + ($value -shr 10)
  $low = 0xDC00 + ($value -band 0x3FF)
  return [string]([char]$high) + [string]([char]$low)
}

$candidateCodePoints = @(
  0x00AD,
  0x034F,
  0x061C,
  0x115F,
  0x1160,
  0x17B4,
  0x17B5,
  0x180E
)
$candidateCodePoints += 0x2000..0x200F
$candidateCodePoints += 0x2028..0x202F
$candidateCodePoints += 0x205F..0x206F
$candidateCodePoints += 0x2800, 0x3000, 0x3164, 0xFFA0, 0xFEFF
$candidateCodePoints += 0xFE00..0xFE0F
$candidateCodePoints += 0xE0100..0xE011F

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$document = $word.Documents.Add()

try {
  function Get-WordStats {
    param([string]$Text)

    $document.Content.Text = $Text
    [pscustomobject]@{
      Words = $document.ComputeStatistics(0)
      CharactersWithSpaces = $document.ComputeStatistics(5)
    }
  }

  $baseStats = Get-WordStats $BaseText

  $candidateCodePoints |
    ForEach-Object {
      $char = ConvertFrom-CodePoint $_
      $stats = Get-WordStats ($BaseText + ($char * $Repeat))

      [pscustomobject]@{
        CodePoint = ("U+{0:X4}" -f $_)
        WordDelta = $stats.Words - $baseStats.Words
        CharacterDelta = $stats.CharactersWithSpaces - $baseStats.CharactersWithSpaces
        Words = $stats.Words
        CharactersWithSpaces = $stats.CharactersWithSpaces
      }
    } |
    Sort-Object @{ Expression = "WordDelta"; Descending = $true }, @{ Expression = "CharacterDelta"; Descending = $true } |
    Format-Table -AutoSize
}
finally {
  $document.Close([ref]$false)
  $word.Quit()
}
