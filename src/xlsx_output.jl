const _alpha = collect('A':'Z')

function getcell(row::Int, col::Int)
    return "$(_alpha[col])$row"
end

function xlsx_output(table::NameTable, parameter::Parameter, data::Data, name_exitFile::String = "")
    if name_exitFile == ""
        name_exitFile = data.adress*"_Tabled.xlsx"
    end

    if isfile(name_exitFile)
        rm(name_exitFile, force = true)
    end

    cp(joinpath(
        @__DIR__,
        "data",
        "TemplateNoMarge.xlsx",
    ), name_exitFile)
    chmod(name_exitFile, 0o777)

    XLSX.openxlsx(name_exitFile, mode = "rw") do exit_file
        exit_file = exit_file[1]

        for i = 1:(parameter.rowNameNumber.value+3)
            for j = 1:8
                exit_file[getcell(i, j)] = ""
            end
        end

        XLSX.setRowHeight(exit_file, "A1:A$(parameter.rowNameNumber.value+3)"; height=parameter.cellHeight.value-0.25)
        XLSX.setColumnWidth(exit_file, getcell(1, 1); width=parameter.cellNameLength.value)
        XLSX.setColumnWidth(exit_file, getcell(1, 3); width=parameter.cellNameLength.value)
        XLSX.setColumnWidth(exit_file, getcell(1, 5); width=parameter.cellNameLength.value)
        XLSX.setColumnWidth(exit_file, 8; width=parameter.cellTrashLength.value)
        XLSX.setColumnWidth(exit_file, 7; width=parameter.cellMarginLength.value)
        XLSX.setColumnWidth(exit_file, getcell(1, 2); width=parameter.cellColLength.value)
        XLSX.setColumnWidth(exit_file, getcell(1, 4); width=parameter.cellColLength.value)
        XLSX.setColumnWidth(exit_file, getcell(1, 6); width=parameter.cellColLength.value)

        #TODO: Tricky part, this code is template exclusive (Use of Hard cell reference), change that automaticaly would be a pain in the ass
        row, col = 4, 1
        XLSX.mergeCells(exit_file, "$(getcell(1, 1)):$(getcell(1+1, 1+7))")
        XLSX.setAlignment(exit_file, getcell(1, 1); horizontal="center", vertical = "center")
        exit_file[getcell(1, 1)] = data.adress
        XLSX.setFont(exit_file, getcell(1, 1); bold = true, color = "orange", size = 18)
        
        for colu in table.columns
            for block in colu

                exit_file[getcell(row, col)] = block.name

                XLSX.setAlignment(exit_file, getcell(row, col); horizontal="center", vertical = "center")

                XLSX.setFill(exit_file, getcell(row, col); pattern = "solid", fgColor = "orange")

                XLSX.setFont(exit_file, getcell(row, col); bold = true)

                exit_file[getcell(row, col+1)] = "Col"

                XLSX.setAlignment(exit_file, getcell(row, col+1); horizontal="center", vertical = "center")

                XLSX.setFill(exit_file, getcell(row, col+1); pattern = "solid", fgColor = "lightgrey")

                row += 1
                for (name, colum) in block.elements

                    exit_file[getcell(row, col)] = name

                    XLSX.setAlignment(exit_file, getcell(row, col); vertical = "center")

                    exit_file[getcell(row, col+1)] = colum

                    XLSX.setAlignment(exit_file, getcell(row, col+1); horizontal="center", vertical = "center")
                    row += 1
                end
                row += block.rowNumber - length(block.elements) - 1
            end
            row = 4
            col += 2
        end
        

        XLSX.setBorder(exit_file, "A4:F$(parameter.rowNameNumber.value+3)"; allsides = ["style" => "thin"])
        XLSX.setBorder(exit_file, "A1:H2"; allsides = ["style" => "thin"])
        XLSX.setBorder(exit_file, "H4:H$(parameter.rowNameNumber.value+3)"; allsides = ["style" => "thin"])
        col, row = 8, 4
        exit_file[getcell(row, col)] = "REBUTS"
        XLSX.setAlignment(exit_file, getcell(row, col); horizontal="center", vertical = "center")
        XLSX.setFill(exit_file, getcell(row, col); pattern = "solid", fgColor = "orange")
        XLSX.setFont(exit_file, getcell(row, col); bold = true)
    end

end