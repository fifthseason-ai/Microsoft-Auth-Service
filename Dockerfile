# Use Alpine Node base (lightweight)
FROM node:20-alpine

# Set working directory
WORKDIR /app

# Copy package metadata first to leverage Docker layer caching
COPY package*.json ./

# Install dependencies
RUN npm install

# Copy the rest of your application files
COPY . .

# Expose the authentication service port
EXPOSE 3333

# Default start command
CMD ["node", "auth-server.js"]



