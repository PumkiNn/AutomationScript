import os
import requests

# Example list (we'll replace this with Excel later)
links = [
    "https://picsum.photos/300",
    "https://picsum.photos/400",
    "https://picsum.photos/500"
]


# Create main folder
if not os.path.exists("images"):
    os.makedirs("images")

for i, url in enumerate(links, start=1):
    try:
        # Create folder for each image
        folder_path = f"images/{i}"
        os.makedirs(folder_path, exist_ok=True)

        # Download image
        headers = {
    "User-Agent": "Mozilla/5.0"
        }
        response = requests.get(url, headers=headers, timeout=10)
        if response.status_code == 200:
            file_path = f"{folder_path}/image.jpg"
            with open(file_path, "wb") as f:
                f.write(response.content)

            print(f"Downloaded image {i}")
        else:
            print(f"Failed to download {url}")

    except Exception as e:
        print(f"Error with {url}: {e}")