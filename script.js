// Movie details used by the home page and booking pages.
var movies = {
  superman: { name: "Superman", image: "images/movie_posters/superman.jpg" },
  f1: { name: "F1", image: "images/movie_posters/f1.jpg" },
  "jurassic-world-rebirth": { name: "Jurassic World Rebirth", image: "images/movie_posters/jurassic-world-rebirth.jpg" },
  "mission-impossible": { name: "Mission: Impossible - The Final Reckoning", image: "images/movie_posters/mission-impossible.jpg" },
  "fantastic-four": { name: "The Fantastic Four: First Steps", image: "images/movie_posters/fantastic-four.jpg" },
  sinners: { name: "Sinners", image: "images/movie_posters/sinners.jpg" },
  minecraft: { name: "A Minecraft Movie", image: "images/movie_posters/minecraft.jpg" },
  "lilo-and-stitch": { name: "Lilo & Stitch", image: "images/movie_posters/lilo-and-stitch.jpg" },
  "how-to-train-your-dragon": { name: "How to Train Your Dragon", image: "images/movie_posters/how-to-train-your-dragon.jpg" },
  thunderbolts: { name: "Thunderbolts*", image: "images/movie_posters/thunderbolts.jpg" }
};

var ticketPrice = 150;
var seatRows = ["A", "B", "C", "D", "E"];
var seatsPerRow = 8;

document.addEventListener("DOMContentLoaded", function () {
  var page = document.body.getAttribute("data-page");
  console.log("Current page:", page, typeof page);

  if (page == "home") {
    setupHomePage();
  } else if (page == "seats") {
    setupSeatPage();
  } else if (page == "payment") {
    setupPaymentPage();
  } else if (page == "confirmation") {
    setupConfirmationPage();
  }
});

function setupHomePage() {
  var buttons = document.querySelectorAll(".book-button");

  buttons.forEach(function (button) {
    button.addEventListener("click", function () {
      var movieId = button.getAttribute("data-movie");
      localStorage.setItem("cinebookMovieId", movieId);
      window.location.href = "seat.html";
    });
  });

  setupMoviePagination();
  setupHeroSlider();
}

function setupHeroSlider() {
  var slides = Array.prototype.slice.call(document.querySelectorAll(".hero-slide"));
  var dots = Array.prototype.slice.call(document.querySelectorAll(".hero-dot"));
  var currentSlide = 0;

  if (!slides.length) {
    return;
  }

  function showSlide(index) {
    currentSlide = (index + slides.length) % slides.length;

    slides.forEach(function (slide, slideIndex) {
      slide.classList.toggle("active", slideIndex === currentSlide);
    });

    dots.forEach(function (dot, dotIndex) {
      var isActive = dotIndex === currentSlide;
      dot.classList.toggle("active", isActive);
      dot.setAttribute("aria-selected", isActive ? "true" : "false");
    });
  }

  dots.forEach(function (dot) {
    dot.addEventListener("click", function () {
      showSlide(Number(dot.getAttribute("data-hero-slide")));
    });
  });

  window.setInterval(function () {
    showSlide(currentSlide + 1);
  }, 5000);
}

function setupMoviePagination() {
  var cards = Array.prototype.slice.call(document.querySelectorAll(".movie-card"));
  var pageButtons = document.getElementById("movie-pagination-pages");
  var directionButtons = document.querySelectorAll("[data-movie-page-direction]");
  var moviesPerPage = 8;
  var totalPages = Math.ceil(cards.length / moviesPerPage);
  var currentPage = 1;

  if (!cards.length || !pageButtons) {
    return;
  }

  function showPage(pageNumber) {
    currentPage = Math.max(1, Math.min(pageNumber, totalPages));

    cards.forEach(function (card, index) {
      var cardPage = Math.floor(index / moviesPerPage) + 1;
      card.hidden = cardPage !== currentPage;
    });

    pageButtons.querySelectorAll("button").forEach(function (button) {
      var isCurrent = Number(button.getAttribute("data-movie-page")) === currentPage;
      button.classList.toggle("active", isCurrent);
      button.setAttribute("aria-current", isCurrent ? "page" : "false");
    });

    directionButtons.forEach(function (button) {
      var direction = Number(button.getAttribute("data-movie-page-direction"));
      button.disabled = direction < 0 ? currentPage === 1 : currentPage === totalPages;
    });
  }

  for (var page = 1; page <= totalPages; page++) {
    var button = document.createElement("button");
    button.type = "button";
    button.className = "pagination-page";
    button.textContent = page;
    button.setAttribute("data-movie-page", page);
    button.setAttribute("aria-label", "Go to movie page " + page);
    button.addEventListener("click", function () {
      showPage(Number(this.getAttribute("data-movie-page")));
    });
    pageButtons.appendChild(button);
  }

  directionButtons.forEach(function (button) {
    button.addEventListener("click", function () {
      showPage(currentPage + Number(button.getAttribute("data-movie-page-direction")));
    });
  });

  showPage(1);
}

function setupSeatPage() {
  var movieId = localStorage.getItem("cinebookMovieId");

  if (!movies[movieId]) {
    alert("Please choose a movie first.");
    window.location.href = "index.html";
    return;
  }

  var movie = movies[movieId];
  var dateInput = document.getElementById("show-date");
  var timeInput = document.getElementById("show-time");
  var today = new Date();
  var todayText = today.getFullYear() + "-" + padNumber(today.getMonth() + 1) + "-" + padNumber(today.getDate());
  dateInput.min = todayText;
  dateInput.value = todayText;

  document.getElementById("seat-movie-name").textContent = movie.name;
  document.getElementById("summary-movie").textContent = movie.name;

  function drawSeats() {
    var bookedSeats = getBookedSeats(movieId, dateInput.value, timeInput.value);
    var grid = document.getElementById("seat-grid");
    grid.innerHTML = "";

    seatRows.forEach(function (row) {
      var rowLabel = document.createElement("span");
      rowLabel.className = "seat-row-label";
      rowLabel.textContent = row;
      grid.appendChild(rowLabel);

      for (var number = 1; number <= seatsPerRow; number++) {
        var seatName = row + number;
        var seatButton = document.createElement("button");
        seatButton.type = "button";
        seatButton.className = "seat";
        seatButton.textContent = number;
        seatButton.setAttribute("data-seat", seatName);
        seatButton.setAttribute("aria-label", "Seat " + seatName);

        if (bookedSeats.indexOf(seatName) !== -1) {
          seatButton.classList.add("booked");
          seatButton.disabled = true;
        } else {
          seatButton.addEventListener("click", function (event) {
            event.currentTarget.classList.toggle("selected");
            updateSeatSummary();
          });
        }

        grid.appendChild(seatButton);
      }
    });

    updateSeatSummary();
  }

  function updateSeatSummary() {
    var selectedSeats = [];
    document.querySelectorAll(".seat.selected").forEach(function (seat) {
      selectedSeats.push(seat.getAttribute("data-seat"));
    });

    document.getElementById("selected-seats").textContent = selectedSeats.length ? selectedSeats.join(", ") : "None";
    document.getElementById("seat-total").textContent = "₹" + (selectedSeats.length * ticketPrice);
  }

  dateInput.addEventListener("change", drawSeats);
  timeInput.addEventListener("change", drawSeats);
  drawSeats();

  document.getElementById("continue-button").addEventListener("click", function () {
    var selectedSeats = [];
    document.querySelectorAll(".seat.selected").forEach(function (seat) {
      selectedSeats.push(seat.getAttribute("data-seat"));
    });

    if (selectedSeats.length === 0) {
      alert("Please select at least one seat.");
      return;
    }

    var booking = {
      movieId: movieId,
      movieName: movie.name,
      date: dateInput.value,
      time: timeInput.value,
      seats: selectedSeats,
      total: selectedSeats.length * ticketPrice
    };
    localStorage.setItem("cinebookBooking", JSON.stringify(booking));
    window.location.href = "payment.html";
  });
}

function setupPaymentPage() {
  var booking = getCurrentBooking();
  if (!booking) {
    return;
  }

  document.getElementById("payment-movie").textContent = booking.movieName;
  document.getElementById("payment-date").textContent = formatDate(booking.date);
  document.getElementById("payment-time").textContent = booking.time;
  document.getElementById("payment-seats").textContent = booking.seats.join(", ");
  document.getElementById("payment-total").textContent = "₹" + booking.total;

  document.getElementById("confirm-button").addEventListener("click", function () {
    var selectedOption = document.querySelector('input[name="payment-method"]:checked');
    booking.paymentMethod = selectedOption.value;
    booking.bookingId = createBookingId();

    var bookedSeats = getBookedSeats(booking.movieId, booking.date, booking.time);
    booking.seats.forEach(function (seat) {
      if (bookedSeats.indexOf(seat) === -1) {
        bookedSeats.push(seat);
      }
    });
    saveBookedSeats(booking.movieId, booking.date, booking.time, bookedSeats);
    localStorage.setItem("cinebookLastBooking", JSON.stringify(booking));
    localStorage.removeItem("cinebookBooking");
    window.location.href = "confirmation.html";
  });
}

function setupConfirmationPage() {
  var bookingText = localStorage.getItem("cinebookLastBooking");
  if (!bookingText) {
    alert("There is no confirmed ticket to show.");
    window.location.href = "index.html";
    return;
  }

  var booking = JSON.parse(bookingText);
  document.getElementById("ticket-movie").textContent = booking.movieName;
  document.getElementById("booking-id").textContent = booking.bookingId;
  document.getElementById("ticket-date").textContent = formatDate(booking.date);
  document.getElementById("ticket-time").textContent = booking.time;
  document.getElementById("ticket-seats").textContent = booking.seats.join(", ");
  document.getElementById("ticket-payment").textContent = booking.paymentMethod;
  document.getElementById("ticket-total").textContent = "₹" + booking.total;

  document.getElementById("print-button").addEventListener("click", function () {
    window.print();
  });
}

function getCurrentBooking() {
  var bookingText = localStorage.getItem("cinebookBooking");
  if (!bookingText) {
    alert("Your booking details are missing. Please select a movie and seats.");
    window.location.href = "index.html";
    return null;
  }
  return JSON.parse(bookingText);
}

function getBookedSeats(movieId, date, time) {
  var key = getSeatStorageKey(movieId, date, time);
  var bookedText = localStorage.getItem(key);
  return bookedText ? JSON.parse(bookedText) : [];
}

function saveBookedSeats(movieId, date, time, seats) {
  localStorage.setItem(getSeatStorageKey(movieId, date, time), JSON.stringify(seats));
}

function getSeatStorageKey(movieId, date, time) {
  return "cinebookBooked_" + movieId + "_" + date + "_" + time;
}

function createBookingId() {
  return "CB-" + Date.now().toString().slice(-8);
}

function padNumber(number) {
  return number < 10 ? "0" + number : String(number);
}

function formatDate(dateText) {
  var parts = dateText.split("-");
  var date = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  return date.toLocaleDateString("en-IN", { day: "numeric", month: "short", year: "numeric" });
}
