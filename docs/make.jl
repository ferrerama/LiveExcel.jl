using Documenter
using LiveExcel

makedocs(;
    modules = [LiveExcel],
    sitename = "LiveExcel.jl",
    authors = "Miguel Ferrera",
    format = Documenter.HTML(;
        canonical = "https://ferrerama.github.io/LiveExcel.jl/stable/",
        prettyurls = get(ENV, "CI", "false") == "true",
    ),
    checkdocs = :exports,
    pages = [
        "Home" => "index.md",
        "User manual" => "manual.md",
        "Examples" => "examples.md",
        "Coming from VBA" => "vba.md",
        "Reference" => "reference.md",
    ],
)

deploydocs(;
    repo = "github.com/ferrerama/LiveExcel.jl",
    devbranch = "main",
)
