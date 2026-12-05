module ListAutomatization
    using XLSX, DataFrames, JSON3

    include("main.jl")

    export main, main_withParameterPruning, Parameter, Data, Block, NameTable
end
