FROM node:22-alpine

WORKDIR /app

COPY frontend/package*.json ./frontend/
RUN cd frontend && npm install --include=dev
COPY frontend ./frontend
RUN cd frontend && npm run build

COPY backend/package*.json ./backend/
RUN cd backend && npm install --include=dev
COPY backend ./backend
RUN cd backend && npm run build

WORKDIR /app/backend
EXPOSE 4000
CMD ["node", "dist/server.js"]
