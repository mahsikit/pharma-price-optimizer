FROM python:3.11-slim

# Set working directory
WORKDIR /app

# Install dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy source code
COPY . .

# Expose Streamlit port
EXPOSE 8504

# Run the application
CMD ["streamlit", "run", "app.py", "--server.headless", "true", "--server.port", "8504", "--server.address", "0.0.0.0"]
