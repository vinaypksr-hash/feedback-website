document.addEventListener("DOMContentLoaded", () => {
  const form = document.getElementById("feedbackForm");
  if (!form) {
    return;
  }

  const message = document.getElementById("message");
  const submitButton = document.getElementById("submitButton");

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    message.textContent = "";
    message.classList.remove("error");

    const formData = new FormData(form);
    const payload = {
      faculty: formData.get("faculty"),
      teachingRating: formData.get("teachingRating"),
      behaviourRating: formData.get("behaviourRating"),
      recommendation: formData.get("recommendation"),
      comments: formData.get("comments")
    };

    submitButton.disabled = true;
    submitButton.textContent = "Submitting...";

    try {
      const response = await fetch("/submit", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });

      const result = await response.json().catch(() => ({}));

      if (!response.ok) {
        throw new Error(result.error || "Unable to submit feedback.");
      }

      message.textContent = "Feedback submitted successfully.";
      form.reset();
    } catch (error) {
      message.textContent = error.message;
      message.classList.add("error");
    } finally {
      submitButton.disabled = false;
      submitButton.textContent = "Submit feedback";
    }
  });
});
