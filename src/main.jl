include("table_creation.jl")
include("xlsx_output.jl")

function main(file::String, parameter::Parameter)
    data = Data(file, parameter)
    table = create_table(data, parameter)

    xlsx_output(table, parameter, data)

    return table
end

function main_withParameterPruning(file::String)
    
end