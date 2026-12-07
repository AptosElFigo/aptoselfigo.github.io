// Web de Apartamentos El Figo en Cloudflare.
// Lleva www.elfigo.es (y la dirección de prueba *.workers.dev) a https://elfigo.es con una redirección permanente,
// y sirve todo lo demás tal cual desde la carpeta web/.
export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.hostname === 'www.elfigo.es' || url.hostname.endsWith('.workers.dev')) {
      url.protocol = 'https:';
      url.hostname = 'elfigo.es';
      url.port = '';
      return Response.redirect(url.toString(), 301);
    }
    return env.ASSETS.fetch(request);
  },
};
