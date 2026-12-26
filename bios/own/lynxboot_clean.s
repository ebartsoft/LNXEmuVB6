; ============================================================================
; Clean-room Atari Lynx boot ROM replacement (512 bytes, $FE00-$FFFF)
; Copyright (c) 2026 EBArtSoft@ - MIT License
;
; Independent 65C02 implementation written for LNXEmuVB6. It contains no
; Atari boot-ROM code, tables, palette or artwork. It implements the functional
; boot entry points used by game loaders:
;   $FE00  select cartridge block A (8 bits, MSB first)
;   $FE4A  load/decrypt the next first-level frame to ($05), transition in $02,
;          then jump to $0200
;
; The 51-byte public modulus is the published Atari Lynx cartridge key
; (a required mathematical constant, as used by Handy's lynxdec and other
; independent implementations).
; ============================================================================

.MEMORYMAP
DEFAULTSLOT 0
SLOT 0 $FE00 $200
.ENDME
.ROMBANKSIZE $200
.ROMBANKS 1
.EMPTYFILL $00
.BANK 0 SLOT 0

; ---- hardware
.DEFINE RCART0   $FCB2
.DEFINE SYSCTL1  $FD87
.DEFINE IODIR    $FD8A
.DEFINE IODAT    $FD8B
.DEFINE MAPCTL   $FFF9

; ---- zero page variables (loader-compatible addresses)
.DEFINE PTRL     $00
.DEFINE PTRH     $01
.DEFINE TRANS    $02    ; running transition byte across frames
.DEFINE OUTL     $05    ; destination pointer low (used by game loaders)
.DEFINE OUTH     $06    ; destination pointer high
.DEFINE CNT      $07    ; block count complement
.DEFINE MPTRL    $08    ; multiplier pointer low
.DEFINE MPTRH    $09    ; multiplier pointer high
.DEFINE XBYTE    $0A    ; multiplier byte
.DEFINE BCNT     $0B    ; bit counter

; ---- 51-byte arrays, most significant byte first
.DEFINE ABUF     $11    ; result accumulator
.DEFINE BBUF     $44    ; saved square / second multiplier
.DEFINE MBUF     $77    ; multiplicand

.ORGA $FE00
.SECTION "SelectBlock" FORCE

; ----------------------------------------------------------------------------
; $FE00: select cartridge block A and reset the cartridge read counter.
; Entry point expected by the original boot ROM and by game loaders.
; ----------------------------------------------------------------------------
SelectBlock:
    PHY                   ; original entry preserves Y
    LDY #8
@bit:
    ASL A                 ; C = next block bit, MSB first
    LDX #$00
    BCC @zero
    LDX #$02              ; IODAT bit 1 = cartridge address data
@zero:
    STX IODAT
    LDX #$03              ; SYSCTL1: cart power on, strobe high
    STX SYSCTL1
    LDX #$02              ; strobe low; counter runs for cart reads
    STX SYSCTL1
    DEY
    BNE @bit
    PLY
    LDA #$00              ; match original exit state: A=0, C=1, Z=1, N=0
    SEC
    RTS

.ENDS

.ORGA $FE1F
.SECTION "ShiftAcc" FORCE

; ABUF = (ABUF << 1) mod modulus
; Unrolled by four to cut loop-overhead cycles (51 bytes = 3 + 12*4).
ShiftAcc:
    CLC
    LDX #50
    ROL ABUF,X
    DEX
    ROL ABUF,X
    DEX
    ROL ABUF,X
    DEX
@shift_loop:
    ROL ABUF,X
    DEX
    ROL ABUF,X
    DEX
    ROL ABUF,X
    DEX
    ROL ABUF,X
    DEX
    BPL @shift_loop
    JMP Reduce

.ENDS

.ORGA $FE4A
.SECTION "Loader" FORCE

; ----------------------------------------------------------------------------
; $FE4A: decrypt the next block group from the current cartridge position.
; First byte is 256 - block count; each block is 51 encrypted bytes producing
; 50 cumulative-sum bytes at ($05), starting with transition byte $02.
; Jumps to $0200 on completion, as the original loader ABI expects.
; ----------------------------------------------------------------------------
LoadFrame:
    LDA RCART0
    CMP #$FB
    BCC @bad
    STA CNT

@block:
    ; Read 51 encrypted bytes (first byte is LSB -> store at index 50).
    LDX #50
@read:
    LDA RCART0
    STA MBUF,X
    DEX
    BPL @read

    ; ABUF = MBUF^2 mod N
    LDA #<MBUF
    STA MPTRL
    LDA #>MBUF
    STA MPTRH
    JSR MulMod

    ; BBUF = ABUF
    LDX #50
@save:
    LDA ABUF,X
    STA BBUF,X
    DEX
    BPL @save

    ; ABUF = MBUF * BBUF mod N = MBUF^3 mod N
    LDA #<BBUF
    STA MPTRL
    LDA #>BBUF
    STA MPTRH
    JSR MulMod

    ; Output 50 bytes: cumulative sum, least-significant result byte first.
    LDA TRANS
    LDX #50
@out:
    CLC
    ADC ABUF,X
    STA TRANS
    STA (OUTL)
    INC OUTL
    DEX
    BNE @out

    INC CNT
    BNE @block

    ; Match the original post-boot cart interface and register state, then
    ; start the loader (A=0, X=0, Y=2, Z set).
    LDY #$02
    STY IODAT
    LDA #$00
    TAX
    JMP $0200

@bad:
    ; No usable cartridge / invalid block count.
    BRA @bad

; ----------------------------------------------------------------------------
; MulMod: ABUF = MBUF * (multiplier at MPTRL/MPTRH) mod modulus.
; Multiplier is 51-byte big-endian; bits are consumed MSB first.
; ----------------------------------------------------------------------------
MulMod:
    ; ABUF = 0
    LDA #$00
    LDX #50
@clear_acc:
    STA ABUF,X
    DEX
    BPL @clear_acc

    LDY #0
@mul_byte:
    LDA (MPTRL),Y
    STA XBYTE
    LDX #8
    STX BCNT
@mul_bit:
    ASL XBYTE             ; C = multiplier bit
    PHP
    JSR ShiftAcc
    PLP
    BCC @mul_no_add
    JSR AddM
@mul_no_add:
    DEC BCNT
    BNE @mul_bit
    INY
    CPY #51
    BNE @mul_byte
    RTS

; ABUF = (ABUF + MBUF) mod modulus
AddM:
    CLC
    LDX #50
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
@add_loop:
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    ADC MBUF,X
    STA ABUF,X
    DEX
    BPL @add_loop
    JMP Reduce

; If ABUF >= modulus, ABUF = ABUF - modulus.
Reduce:
    LDX #0
@cmp_loop:
    LDA ABUF,X
    CMP Modulus.w,X
    BNE @diff
    INX
    CPX #51
    BNE @cmp_loop
@diff:
    BCC @keep             ; ABUF < modulus: keep it
    SEC
    LDX #50
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
@sub_loop:
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    LDA ABUF,X
    SBC Modulus.w,X
    STA ABUF,X
    DEX
    BPL @sub_loop
@keep:
    RTS

; ----------------------------------------------------------------------------
; Public cartridge decryption modulus (51 bytes, most significant byte first).
; ----------------------------------------------------------------------------
Modulus:
    .DB $35,$B5,$A3,$94,$28,$06,$D8,$A2,$26,$95,$D7,$71,$B2,$3C,$FD,$56
    .DB $1C,$4A,$19,$B6,$A3,$B0,$26,$00,$36,$5A,$30,$6E,$3C,$4D,$63,$38
    .DB $1B,$D4,$1C,$13,$64,$89,$36,$4C,$F2,$BA,$2A,$58,$F4,$FE,$E1,$FD
    .DB $AC,$7E,$79

; ----------------------------------------------------------------------------
; Reset entry.
; ----------------------------------------------------------------------------
Reset:
    CLD
    LDX #$FF
    TXS

    ; Put cartridge interface into output mode with strobe low.
    LDY #$02
    STY IODAT
    INY                   ; Y = 3
    STY IODIR
    STY MAPCTL            ; hide Suzy/Mikey so their RAM underlay can be cleared

    ; Clear all 64 KiB of RAM. The write at $FFF9 clears MAPCTL back to 0 when
    ; the loop reaches page $FF, exposing hardware and ROM for the rest of boot.
    LDA #$00
    STA PTRL
    STA PTRH
    LDY #$00
    LDX #$00
@clear_page:
    STA (PTRL),Y
    INY
    BNE @clear_page
    INC PTRH
    INX
    BNE @clear_page

    ; Power-on Mikey display/timer state (same functional hardware setup as
    ; the reference boot: line/frame timers, 4bpp DMA at $2000, palette).
    LDA #$9E
    STA $FD00             ; TIM0 backup (line timer)
    LDA #$18
    STA $FD01             ; TIM0 control: enable + reload
    LDA #$68
    STA $FD08             ; TIM2 backup (frame timer)
    LDA #$1F
    STA $FD09             ; TIM2 control: enable + reload
    LDA #$29
    STA $FD93             ; PBCKUP
    LDA #$00
    STA $FDA0             ; GREEN0
    STA $FD94             ; DISPADRL
    STA $FDB0             ; BLUERED0
    LDA #$20
    STA $FD95             ; DISPADRH ($2000)
    LDA #$0D
    STA $FD92             ; DISPCTL: 4bpp colour + video DMA
    LDA #$0E
    STA $FDAF             ; GREEN15
    LDA #$3E
    STA $FDBF             ; BLUERED15
    STZ $FD90             ; SDONEACK

    ; Select cartridge block 0, destination $0200, transition byte 0.
    LDA #$00
    JSR SelectBlock
    LDA #$00
    STA OUTL
    STA TRANS
    LDA #$02
    STA OUTH
    JMP LoadFrame

; NMI/IRQ safe return.
Rti:
    RTI

.ENDS

.ORGA $FFFA
.SECTION "Vectors" FORCE
    .DW Rti, Reset, Rti
.ENDS
