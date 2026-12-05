include("struct.jl")

function addBlock!(table::NameTable, block::Block, parameter::Parameter)
    if block.rowNumber > table.remainingRows[table.columnNumber]
        table.columnNumber += 1
        push!(table.remainingRows, parameter.rowNameNumber.value)
        push!(table.columns, Vector{Block}())
    end

    push!(table.columns[table.columnNumber], block)
    table.remainingRows[table.columnNumber] -= block.rowNumber
end

function balance_columns!(table::NameTable)
    for itCol = 1:table.columnNumber
        freeCol = div(table.remainingRows[itCol], length(table.columns[itCol]))
        for block in table.columns[itCol]
            block.rowNumber += freeCol
            table.remainingRows[itCol] -= freeCol
        end
    end
end

function create_table(data::Data, parameter::Parameter)
    table = NameTable(parameter)
    for letters in parameter.letterBlock
        block = Block(letters, data, parameter)
        addBlock!(table, block, parameter)
    end

    balance_columns!(table)

    return table
end
