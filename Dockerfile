FROM node:22-alpine
WORKDIR /app
COPY package.json server.js xlsx.js ./
COPY public ./public
ENV NODE_ENV=production PORT=3000 DATA_DIR=/data NODE_NO_WARNINGS=1
RUN mkdir -p /data && chown node:node /data
USER node
EXPOSE 3000
VOLUME /data
CMD ["node", "server.js"]
