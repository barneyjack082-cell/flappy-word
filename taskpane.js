Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
        initGame();
    }
});

function initGame() {
    const screen = document.getElementById("game-screen");
    let birdY = 5;
    let score = 0;
    let gameActive = false;
    const width = 20;
    const height = 12;

    function render() {
        let frame = "";
        for (let y = 0; y < height; y++) {
            let row = "|";
            for (let x = 0; x < width; x++) {
                if (x === 4 && y === Math.floor(birdY)) {
                    row += "O"; // The Bird
                } else {
                    row += " ";
                }
            }
            frame += row + "|\n";
        }
        screen.textContent = frame + " Score: " + score;
    }

    function update() {
        if (!gameActive) return;
        birdY += 0.5; // Gravity
        if (birdY >= height || birdY < 0) {
            gameActive = false;
            screen.textContent += "\nGAME OVER! Press Space";
            insertScore(score); // Optional: writes to Word doc
            score = 0;
            birdY = 5;
        }
        render();
    }

    document.addEventListener("keydown", (e) => {
        if (e.code === "Space") {
            if (!gameActive) {
                gameActive = true;
            }
            birdY -= 2; // Flap up
        }
    });

    setInterval(update, 100);
}

// Example of interacting with the Word Document
async function insertScore(val) {
    await Word.run(async (context) => {
        const body = context.document.body;
        body.insertText(`\nFlappy Word High Score: ${val}`, "End");
        await context.sync();
    });
}
