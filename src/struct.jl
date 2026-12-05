using DataFrames, XLSX

const LETTER_BLOCK = append!([[elt] for elt in collect('A':'H')], [['I', 'J']], [[elt] for elt in collect('K':'T')], [['U', 'V']], [['W', 'X', 'Y', 'Z']])

mutable struct ParameterValue{T} # Only for optimizable parameter
    value::T

    canChange::Bool
    canPrune::Bool
end

function ParameterValue(value::T; canChange::Bool = true, canPrune::Bool = false) where {T}
    return ParameterValue{T}(value, true, canPrun)
end

mutable struct Parameter
    cellHeight::ParameterValue{Float64}         # Can be pruned (linked with cellHeight)
    cellNameLength::ParameterValue{Float64}     
    cellColLength::ParameterValue{Float64}      
    cellMarginLength::ParameterValue{Float64}   
    cellTrashLength::ParameterValue{Float64}    
    withTrash::ParameterValue{Bool}             

    rowNameNumber::ParameterValue{Int}          # Can be pruned (linked with cellHeight)

    marginRow::ParameterValue{Int}              # Can be pruned

    letterBlock::Vector{Vector{Char}}           

    page::Int
end

function Parameter(cellHeight::Float64, cellNameLength::Float64, cellColLength::Float64, cellMarginLength::Float64, cellTrashLength::Float64, withTrash::Bool, rowNameNumber::Int, marginRow::Int, letterBlock::Vector{Vector{Char}} = LETTER_BLOCK, page::Int = 1)
    return Parameter(ParameterValue(cellHeight, canPrune = true), ParameterValue(cellNameLength), ParameterValue(cellColLength), ParameterValue(cellMarginLength), ParameterValue(cellTrashLength), ParameterValue(withTrash), ParameterValue(rowNameNumber, canPrune = true), ParameterValue(marginRow, canPrune = true), letterBlock, page)
end

function Parameter()
    return Parameter(
        15.,
        22.,
        4.,
        2.,
        21.,
        true,

        52,

        1,

        LETTER_BLOCK,

        1,
    )
end

struct Data
    nameList::Vector{Tuple{String, Union{String, Int}}}
    letterCount::Dict{Char, Int}
    adress::String
end

"""
    Format for the entry file:
        Nom      | Colonne              | Adresse
        _________________________________________
        (String) | (Union{Int, String}) | String
"""
function Data(file::String, parameter::Parameter)
    """
        For now, we assume that there is only one sheet in excel file, if not, only the first one will be considered

        TODO: Make it so that, the algorithm creates as much data as there is sheets, and therefore run optimization for each one of them
    """

    sheets = XLSX.sheetnames(XLSX.readxlsx(file))
    df = DataFrame(XLSX.readtable(file, sheets[parameter.page]))
    adress = df.Adresse[1]
    for row in eachrow(df)
        row.Nom = uppercase(row.Nom)
    end
    sort!(df, :Nom)

    nameList = Tuple{String, Union{String, Int}}[]
    letterCount = Dict{Char, Int}()
 
    for row in eachrow(df)
        push!(nameList, (row.Nom, row.Colonne))
        if haskey(letterCount, row.Nom[1])
            letterCount[row.Nom[1]] += 1
        else
            letterCount[row.Nom[1]] = 1
        end
    end

    return Data(nameList, letterCount, adress)
end

mutable struct Block
    letters::Vector{Char}
    elements::Vector{Tuple{String, Union{String, Int}}}
    rowNumber::Int
    name::String
end

function Block(letters::Vector{Char}, data::Data, parameter::Parameter)
    names = filter((tuple) -> tuple[1][1] in letters, data.nameList)
    name = length(letters)>1 ? "$(letters[1]) - $(letters[end])" : "$(letters[1])"
    return Block(letters, names, length(names) + parameter.marginRow.value + 1, name)
end


mutable struct NameTable
    columns::Vector{Vector{Block}}
    columnNumber::Int
    remainingRows::Vector{Int}
end

function NameTable(parameter::Parameter)
    return NameTable(Vector{Block}[Block[]], 1, Int[parameter.rowNameNumber.value])
end
