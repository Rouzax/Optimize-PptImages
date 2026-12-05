BeforeAll { Import-Module "$PSScriptRoot/../../Optimize-PptImages.psd1" -Force }

Describe 'Relative paths' {
    BeforeEach {
        $src = Join-Path $PSScriptRoot '../fixtures/content-id-sample.pptx'
        $dir = Join-Path ([System.IO.Path]::GetTempPath()) "relpath-$([guid]::NewGuid())"
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        Copy-Item -LiteralPath $src -Destination (Join-Path $dir 'deck.pptx')
        Push-Location -LiteralPath $dir
    }
    AfterEach {
        Pop-Location
        Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'writes the output and its default report next to a bare output file name' {
        Invoke-PptImageOptimization -InputPath 'deck.pptx' -OutputPath 'out.pptx' -OptimizeSlides
        Test-Path -LiteralPath (Join-Path $dir 'out.pptx') | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $dir 'out.opt-report.csv') | Should -BeTrue
    }

    It 'writes a relative report path into the current location' {
        Invoke-PptImageOptimization -InputPath 'deck.pptx' -OutputPath 'out.pptx' -CsvReportPath 'report.csv' -OptimizeSlides
        Test-Path -LiteralPath (Join-Path $dir 'report.csv') | Should -BeTrue
    }
}
