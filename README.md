Line =
VAR n =
    SWITCH (
        TRUE (),
        CONTAINSSTRING ( HMS_Data[Item], "Net Cash" ), 1,
        CONTAINSSTRING ( HMS_Data[Item], "not eligible" ), 3,
        CONTAINSSTRING ( HMS_Data[Item], "AG HMS invoices" ), 2,
        CONTAINSSTRING ( HMS_Data[Item], "Other" ), 4,
        9
    )
RETURN n & ". " & HMS_Data[Item]
