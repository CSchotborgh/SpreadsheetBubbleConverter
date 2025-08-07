# Deployment Guide

This guide provides step-by-step instructions for deploying the Excel Master Bubble Format Transformer to various platforms.

## Table of Contents

1. [Local Development](#local-development)
2. [Replit Deployment](#replit-deployment)
3. [Heroku Deployment](#heroku-deployment)
4. [Docker Deployment](#docker-deployment)
5. [AWS Deployment](#aws-deployment)
6. [Production Configuration](#production-configuration)
7. [Monitoring and Maintenance](#monitoring-and-maintenance)

## Local Development

### Prerequisites

- Python 3.11 or higher
- pip package manager
- Git

### Setup Steps

1. **Clone Repository**
   ```bash
   git clone https://github.com/yourusername/excel-master-bubble-transformer.git
   cd excel-master-bubble-transformer
   ```

2. **Create Virtual Environment**
   ```bash
   python -m venv venv
   
   # Windows
   venv\Scripts\activate
   
   # macOS/Linux
   source venv/bin/activate
   ```

3. **Install Dependencies**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure Streamlit**
   ```bash
   mkdir .streamlit
   ```
   
   Create `.streamlit/config.toml`:
   ```toml
   [server]
   headless = true
   address = "0.0.0.0"
   port = 8501
   
   [theme]
   primaryColor = "#FF6B6B"
   backgroundColor = "#FFFFFF"
   secondaryBackgroundColor = "#F0F2F6"
   textColor = "#262730"
   ```

5. **Run Application**
   ```bash
   streamlit run app.py
   ```

6. **Access Application**
   Open browser to `http://localhost:8501`

## Replit Deployment

The application is optimized for Replit deployment with automatic configuration.

### Quick Deploy to Replit

1. **Import to Replit**
   - Go to [Replit](https://replit.com)
   - Click "Create Repl"
   - Choose "Import from GitHub"
   - Enter repository URL

2. **Automatic Setup**
   Replit automatically detects and configures:
   - Python environment
   - Dependencies from `pyproject.toml`
   - Run command from `.replit`

3. **Configuration Files**
   
   **.replit**
   ```toml
   modules = ["python-3.11"]
   
   [nix]
   channel = "stable-22_11"
   
   [deployment]
   run = ["sh", "-c", "streamlit run app.py --server.port 5000"]
   deploymentTarget = "cloudrun"
   
   [[ports]]
   localPort = 5000
   externalPort = 80
   ```

4. **Deploy**
   - Click "Deploy" button
   - Choose deployment type: "Autoscale" for production
   - Application deploys automatically

### Replit Environment Variables

Set in Replit's "Secrets" tab:
```
STREAMLIT_SERVER_HEADLESS=true
STREAMLIT_SERVER_ADDRESS=0.0.0.0
STREAMLIT_SERVER_PORT=5000
```

## Heroku Deployment

### Prerequisites

- Heroku CLI installed
- Heroku account

### Setup Steps

1. **Prepare Application**
   
   Create `Procfile`:
   ```
   web: streamlit run app.py --server.port=$PORT --server.address=0.0.0.0
   ```
   
   Create `runtime.txt`:
   ```
   python-3.11.6
   ```
   
   Update `requirements.txt`:
   ```
   streamlit==1.28.0
   pandas==2.1.0
   numpy==1.24.3
   openpyxl==3.1.2
   ```

2. **Create Heroku App**
   ```bash
   heroku create your-app-name
   ```

3. **Configure Environment**
   ```bash
   heroku config:set STREAMLIT_SERVER_HEADLESS=true
   heroku config:set STREAMLIT_SERVER_ADDRESS=0.0.0.0
   ```

4. **Deploy**
   ```bash
   git add .
   git commit -m "Deploy to Heroku"
   git push heroku main
   ```

5. **Scale Application**
   ```bash
   heroku ps:scale web=1
   ```

### Heroku Configuration

Create `.streamlit/config.toml`:
```toml
[server]
headless = true
address = "0.0.0.0"
port = 8501
enableCORS = false
enableXsrfProtection = false

[browser]
gatherUsageStats = false
```

## Docker Deployment

### Dockerfile

```dockerfile
FROM python:3.11-slim

WORKDIR /app

# Install system dependencies
RUN apt-get update && apt-get install -y \
    gcc \
    g++ \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements first for better caching
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy application code
COPY . .

# Create non-root user
RUN useradd --create-home --shell /bin/bash streamlit
USER streamlit

# Expose port
EXPOSE 8501

# Health check
HEALTHCHECK CMD curl --fail http://localhost:8501/_stcore/health

# Run application
CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]
```

### Docker Compose

Create `docker-compose.yml`:
```yaml
version: '3.8'

services:
  app:
    build: .
    ports:
      - "8501:8501"
    environment:
      - STREAMLIT_SERVER_HEADLESS=true
      - STREAMLIT_SERVER_ADDRESS=0.0.0.0
      - STREAMLIT_SERVER_PORT=8501
    volumes:
      - ./data:/app/data
    restart: unless-stopped
    
  nginx:
    image: nginx:alpine
    ports:
      - "80:80"
    volumes:
      - ./nginx.conf:/etc/nginx/nginx.conf
    depends_on:
      - app
    restart: unless-stopped
```

### Nginx Configuration

Create `nginx.conf`:
```nginx
events {
    worker_connections 1024;
}

http {
    upstream streamlit {
        server app:8501;
    }
    
    server {
        listen 80;
        
        location / {
            proxy_pass http://streamlit;
            proxy_set_header Host $host;
            proxy_set_header X-Real-IP $remote_addr;
            proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
            proxy_set_header X-Forwarded-Proto $scheme;
            
            # WebSocket support
            proxy_http_version 1.1;
            proxy_set_header Upgrade $http_upgrade;
            proxy_set_header Connection "upgrade";
        }
    }
}
```

### Deploy with Docker

```bash
# Build and run
docker-compose up -d

# View logs
docker-compose logs -f

# Scale application
docker-compose up -d --scale app=3
```

## AWS Deployment

### EC2 Deployment

1. **Launch EC2 Instance**
   - AMI: Ubuntu 22.04 LTS
   - Instance Type: t3.medium (minimum)
   - Security Group: Allow HTTP (80), HTTPS (443), SSH (22)

2. **Connect and Setup**
   ```bash
   ssh -i your-key.pem ubuntu@your-instance-ip
   
   # Update system
   sudo apt update && sudo apt upgrade -y
   
   # Install Docker
   sudo apt install docker.io docker-compose -y
   sudo usermod -aG docker ubuntu
   ```

3. **Deploy Application**
   ```bash
   git clone https://github.com/yourusername/excel-master-bubble-transformer.git
   cd excel-master-bubble-transformer
   
   # Build and run
   docker-compose up -d
   ```

4. **Setup SSL (Optional)**
   ```bash
   sudo apt install certbot python3-certbot-nginx -y
   sudo certbot --nginx -d your-domain.com
   ```

### ECS Deployment

1. **Create Task Definition**
   ```json
   {
     "family": "excel-transformer",
     "networkMode": "bridge",
     "containerDefinitions": [
       {
         "name": "app",
         "image": "your-registry/excel-transformer:latest",
         "memory": 2048,
         "portMappings": [
           {
             "containerPort": 8501,
             "hostPort": 8501,
             "protocol": "tcp"
           }
         ],
         "environment": [
           {
             "name": "STREAMLIT_SERVER_HEADLESS",
             "value": "true"
           }
         ]
       }
     ]
   }
   ```

2. **Create ECS Service**
   ```bash
   aws ecs create-service \
     --cluster your-cluster \
     --service-name excel-transformer \
     --task-definition excel-transformer:1 \
     --desired-count 2
   ```

## Production Configuration

### Environment Variables

```bash
# Server Configuration
STREAMLIT_SERVER_HEADLESS=true
STREAMLIT_SERVER_ADDRESS=0.0.0.0
STREAMLIT_SERVER_PORT=8501
STREAMLIT_SERVER_ENABLE_CORS=false

# Performance Settings
STREAMLIT_SERVER_MAX_UPLOAD_SIZE=200
STREAMLIT_SERVER_MAX_MESSAGE_SIZE=200

# Security Settings  
STREAMLIT_SERVER_ENABLE_XSRF_PROTECTION=true
STREAMLIT_SERVER_COOKIE_SECRET=your-secret-key

# Application Settings
MAX_FILE_SIZE_MB=200
CHUNK_SIZE_THRESHOLD=10000
MEMORY_LIMIT_MB=2048
```

### Production Streamlit Config

`.streamlit/config.toml`:
```toml
[server]
headless = true
address = "0.0.0.0" 
port = 8501
maxUploadSize = 200
maxMessageSize = 200
enableCORS = false
enableXsrfProtection = true
cookieSecret = "your-production-secret"

[browser]
gatherUsageStats = false
showErrorDetails = false

[logger]
level = "warning"

[client]
caching = true
showErrorDetails = false
```

### Performance Optimization

```python
# production_config.py
import streamlit as st

# Configure for production
st.set_page_config(
    page_title="Excel Master Bubble Format Transformer",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
    menu_items={
        'Get Help': None,
        'Report a bug': None,
        'About': None
    }
)

# Optimize caching
@st.cache_data(ttl=3600, max_entries=100)
def load_patterns():
    return compile_receptacle_patterns()

@st.cache_data(ttl=1800, max_entries=50) 
def process_file_cached(file_hash):
    return process_excel_file(file_hash)
```

## Monitoring and Maintenance

### Health Check Endpoint

Add to `app.py`:
```python
import streamlit as st
from datetime import datetime

# Health check endpoint
if st.query_params.get("health") == "check":
    st.json({
        "status": "healthy",
        "timestamp": datetime.now().isoformat(),
        "version": "2.0.0"
    })
    st.stop()
```

### Logging Configuration

```python
import logging
import sys

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('app.log'),
        logging.StreamHandler(sys.stdout)
    ]
)

logger = logging.getLogger(__name__)

# Log application events
logger.info("Application started")
logger.info(f"Processing file: {filename}")
logger.error(f"Error processing file: {error}")
```

### Monitoring Script

Create `monitor.py`:
```python
import requests
import time
import smtplib
from email.mime.text import MIMEText

def check_health(url):
    try:
        response = requests.get(f"{url}?health=check", timeout=10)
        return response.status_code == 200
    except:
        return False

def send_alert(message):
    # Configure email alerts
    msg = MIMEText(message)
    msg['Subject'] = 'Excel Transformer Alert'
    msg['From'] = 'alerts@yourcompany.com'
    msg['To'] = 'admin@yourcompany.com'
    
    # Send email (configure SMTP)
    # smtp_server.send_message(msg)

def monitor():
    url = "https://your-app-url.com"
    
    while True:
        if not check_health(url):
            send_alert(f"Application down: {url}")
            
        time.sleep(300)  # Check every 5 minutes

if __name__ == "__main__":
    monitor()
```

### Backup Strategy

```bash
#!/bin/bash
# backup.sh

DATE=$(date +%Y%m%d_%H%M%S)
BACKUP_DIR="/backups"

# Backup application code
tar -czf "$BACKUP_DIR/app_backup_$DATE.tar.gz" /app

# Backup uploaded files (if persistent)
tar -czf "$BACKUP_DIR/files_backup_$DATE.tar.gz" /app/uploads

# Cleanup old backups (keep 7 days)
find "$BACKUP_DIR" -name "*.tar.gz" -mtime +7 -delete

# Upload to S3 (optional)
aws s3 cp "$BACKUP_DIR/" s3://your-backup-bucket/ --recursive
```

### Security Checklist

- [ ] Enable HTTPS/SSL certificates
- [ ] Configure proper CORS settings
- [ ] Set up file upload restrictions
- [ ] Enable request rate limiting
- [ ] Configure secure headers
- [ ] Set up WAF (Web Application Firewall)
- [ ] Enable audit logging
- [ ] Regular security updates

### Performance Monitoring

```python
# performance_monitor.py
import psutil
import streamlit as st
from datetime import datetime

class PerformanceMonitor:
    @staticmethod
    def get_system_metrics():
        return {
            'cpu_percent': psutil.cpu_percent(),
            'memory_percent': psutil.virtual_memory().percent,
            'disk_percent': psutil.disk_usage('/').percent,
            'timestamp': datetime.now()
        }
    
    @staticmethod
    def display_metrics():
        metrics = PerformanceMonitor.get_system_metrics()
        
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("CPU Usage", f"{metrics['cpu_percent']:.1f}%")
        with col2:
            st.metric("Memory Usage", f"{metrics['memory_percent']:.1f}%")  
        with col3:
            st.metric("Disk Usage", f"{metrics['disk_percent']:.1f}%")
```

## Troubleshooting

### Common Deployment Issues

1. **Port Already in Use**
   ```bash
   # Find process using port
   lsof -i :8501
   
   # Kill process
   kill -9 <PID>
   ```

2. **Memory Issues**
   ```bash
   # Increase memory limits
   docker run --memory=4g your-app
   
   # Monitor memory usage
   docker stats
   ```

3. **Permission Issues**
   ```bash
   # Fix file permissions
   chmod +x run.sh
   chown -R streamlit:streamlit /app
   ```

### Logs Analysis

```bash
# Docker logs
docker logs -f container-name

# System logs
journalctl -u your-service -f

# Application logs
tail -f /app/app.log | grep ERROR
```

This deployment guide provides comprehensive instructions for deploying the Excel Master Bubble Format Transformer to various platforms with production-ready configurations.