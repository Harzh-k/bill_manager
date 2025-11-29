// Wait for the page to be fully loaded before running the script
document.addEventListener('DOMContentLoaded', () => {

    // Get all the HTML elements we need
    const startCameraButton = document.getElementById('start-camera');
    const cameraContainer = document.getElementById('camera-container');
    const video = document.getElementById('camera-stream');
    const takePhotoButton = document.getElementById('take-photo');
    const canvas = document.getElementById('photo-canvas');

    // This is the file input from your *existing* upload form
    const billFileInput = document.getElementById('bill_file');

    const imagePreview = document.getElementById('image-preview');

    billFileInput.addEventListener('change', () => {
        const file = billFileInput.files[0];

        if (file) {
            const reader = new FileReader();
            reader.onload = (e) => {
                imagePreview.src = e.target.result;
                imagePreview.style.display = 'block';
            };
            reader.readAsDataURL(file);
        } else {
            imagePreview.src = '#';
            imagePreview.style.display = 'none';
        }
    });

    let stream = null; // Variable to store the camera stream

    // 1. When the "Start Camera" button is clicked
    startCameraButton.addEventListener('click', async () => {
        try {
            // Ask the user for permission to use the camera
            stream = await navigator.mediaDevices.getUserMedia({ video: true });

            // Show the camera container and the "Take Photo" button
            cameraContainer.style.display = 'block';

            // Connect the camera stream to the <video> element
            video.srcObject = stream;
        } catch (err) {
            console.error("Error accessing the camera: ", err);
            alert("Could not access the camera. Please check permissions.");
        }
    });

    // 2. When the "Take Photo" button is clicked
    takePhotoButton.addEventListener('click', () => {
        // Set the canvas size to match the video
        canvas.width = video.videoWidth;
        canvas.height = video.videoHeight;

        // Draw the current video frame onto the canvas
        const context = canvas.getContext('2d');
        context.drawImage(video, 0, 0, canvas.width, canvas.height);

        // Convert the canvas image to a file (as a "blob")
        canvas.toBlob((blob) => {
            // Create a new File object from the blob
            const file = new File([blob], "captured_bill.jpg", { type: "image/jpeg" });

            // This is the magic part:
            // We create a DataTransfer object to hold the file
            // and then set the file input's 'files' property to it.
            const dataTransfer = new DataTransfer();
            dataTransfer.items.add(file);
            billFileInput.files = dataTransfer.files;

            billFileInput.dispatchEvent(new Event('change'));

            // Hide the camera container
            cameraContainer.style.display = 'none';

            // Stop the camera stream (turns off the camera light)
            if (stream) {
                stream.getTracks().forEach(track => track.stop());
            }

            alert('Photo captured! It is now ready to be uploaded.');

        }, 'image/jpeg');
    });

});