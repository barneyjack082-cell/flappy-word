// This tells us if the script is even running
console.log("Flappy Word Script Loaded!");

Office.onReady((info) => {
    console.log("Office is ready!");
    initGame();
});

// Fallback in case you're testing directly in a browser without Word
if (!window.location.href.includes("taskpane.html")) {
    initGame();
}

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
                    row += "O"; 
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
        birdY += 0.3; // Gravity
        if (birdY >= height || birdY < 0) {
            gameActive = false;
            screen.textContent = "GAME OVER!\nScore: " + score + "\nPress Space to Restart";
            birdY = 5;
            score = 0;
            return;
        }
        render();
    }

    // This listener is more robust
    window.addEventListener("keydown", (e) => {
        console.log("Key pressed: " + e.code); // Check your console for this!
        if (e.code === "Space" || e.key === " ") {
            e.preventDefault(); 
            if (!gameActive) {
                gameActive = true;
                console.log("Game Started!");
            }
            birdY -= 1.5; // Flap
            render();
        }
    });

    setInterval(update, 100);
    render(); // Draw the first frame immediately
}
// This tells us if the script is even running
console.log("Flappy Word Script Loaded!");

Office.onReady((info) => {
    console.log("Office is ready!");
    initGame();
});

// Fallback in case you're testing directly in a browser without Word
if (!window.location.href.includes("taskpane.html")) {
    initGame();
}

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
                    row += "O"; 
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
        birdY += 0.3; // Gravity
        if (birdY >= height || birdY < 0) {
            gameActive = false;
            screen.textContent = "GAME OVER!\nScore: " + score + "\nPress Space to Restart";
            birdY = 5;
            score = 0;
            return;
        }
        render();
    }

    // This listener is more robust
    window.addEventListener("keydown", (e) => {
        console.log("Key pressed: " + e.code); // Check your console for this!
        if (e.code === "Space" || e.key === " ") {
            e.preventDefault(); 
            if (!gameActive) {
                gameActive = true;
                console.log("Game Started!");
            }
            birdY -= 1.5; // Flap
            render();
        }
    });

    setInterval(update, 100);
    render(); // Draw the first frame immediately
}
