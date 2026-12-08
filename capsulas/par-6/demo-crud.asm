; Demo CRUD: Z = X + Y, leyendo con [BX]
        MOV BX, 80h     ; BX apunta a X
        LOAD AX, [BX]   ; AX = X
        INC BX          ; BX apunta a Y
        LOAD DX, [BX]   ; DX = Y
        ADD AX, DX      ; AX = X + Y
        STORE [Z], AX   ; Z = AX
        HLT
        ORG 80h
X:      DB 7
Y:      DB 5
Z:      DB 0
