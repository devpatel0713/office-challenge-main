import { redactDocument } from "./redaction";

const button = document.getElementById("redactBtn") as HTMLButtonElement;
const status = document.getElementById("status") as HTMLDivElement;

button.onclick = async () => {
  status.textContent = "Processing document...";
  button.disabled = true;

  try {
    await redactDocument();
    status.textContent = "Redaction completed successfully.";
  } catch (err) {
    console.error(err);
    status.textContent = "An error occurred during redaction.";
  } finally {
    button.disabled = false;
  }
};
