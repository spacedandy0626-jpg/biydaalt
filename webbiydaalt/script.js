let count = 0;

const numberText = document.getElementById("number");
const minusBtn = document.getElementById("minus");
const resetBtn = document.getElementById("reset");
const plusBtn = document.getElementById("plus");

function showCount() {
  numberText.textContent = count;

  if (count > 0) {
    numberText.style.color = "green";
  } else if (count < 0) {
    numberText.style.color = "red";
  } else {
    numberText.style.color = "black";
  }
}

minusBtn.addEventListener("click", function () {
  count = count - 1;
  showCount();
});

resetBtn.addEventListener("click", function () {
  count = 0;
  showCount();
});

plusBtn.addEventListener("click", function () {
  count = count + 1;
  showCount();
});