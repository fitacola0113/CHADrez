This is a simple chess game implemented in Microsoft Excel using VBA macros. You can move all chess pieces according to standard chess rules, including castling (both king-side and queen-side), using a graphical board in Excel. The game uses Unicode chess characters for piece representation.

White pieces: ♔ ♕ ♖ ♗ ♘ ♙ (U+2654 to U+2659)

Black pieces: ♚ ♛ ♜ ♝ ♞ ♟ (U+265A to U+265F)

Setup Instructions

Open Excel and create a new workbook.

Create the chess board:

Use an 8x8 range (e.g., A1:H8) for the chessboard.

Fill the board with initial positions:

White back row (row 8): ♖ ♘ ♗ ♕ ♔ ♗ ♘ ♖

White pawns (row 7): ♙ ♙ ♙ ♙ ♙ ♙ ♙ ♙

Black pawns (row 2): ♟ ♟ ♟ ♟ ♟ ♟ ♟ ♟

Black back row (row 1): ♜ ♞ ♝ ♛ ♚ ♝ ♞ ♜

Empty squares are left blank.

Open the VBA Editor:

Press Alt + F11.

Insert a new Module (Insert → Module) and paste the main chess code.

Paste the double-click macro into the sheet code (e.g., Sheet1) for the chessboard.

Enable Macros in Excel if prompted.

How to Play
Moving Pieces:

Double-click a piece to select it.

An input box will appear asking you to select the destination square.

The macro will validate the move according to chess rules:

Pawn, Knight, Bishop, Rook, Queen, King.

Movement is blocked if pieces are in the way (except for Knight).

Cannot capture your own pieces.

A message box will confirm if the move is successful or invalid.

Castling:

Double-click the King in its starting position.

If castling conditions are met (no pieces between King and Rook):

A prompt will ask if you want to perform king-side (short) or queen-side (long) castling.

The King and the Rook will move automatically.

Notes:

The game does not currently enforce turns (white/black) or check/checkmate.

The macros allow you to move pieces freely as long as moves are legal.

Double-click anywhere else on the board triggers normal move input.

File Structure
CHADrez/
│
├─ doubleclickscript.txt            # double-click event
├─ module1.txt                      # main chess logic
├─ README.md                        # Instructions
└─ tabuleiro de xadrez3.ods         # Your Excel file       

you should create a new module where you will paste de module1.txt this is done under the programer tab in excel in macros(alt+F11)
the doubleclickscript.txt is pasted in the sheet1 also under the macros(alt+F11)


Unicode Reference
Piece	White	Black
King	♔	♚
Queen	♕	♛
Rook	♖	♜
Bishop	♗	♝
Knight	♘	♞
Pawn	♙	♟

