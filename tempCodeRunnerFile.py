        # if highlight_green:
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['$D2="Совпадают"'], dxf=DifferentialStyle(fill=fill_green), stopIfTrue=False)
        #     )
        # if highlight_yellow:
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['$D2="Разные значения"'], dxf=DifferentialStyle(fill=fill_yellow), stopIfTrue=False)
        #     )
        # if highlight_red:
        #     # любое "Только в ..."
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['NOT(ISERROR(SEARCH("Только в ",$D2)))'], dxf=DifferentialStyle(fill=fill_red), stopIfTrue=False)
        #     )