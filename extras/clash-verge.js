function main(config, profileName) {
  const host = 'portal.nwafu.edu.cn';
  const rule = 'DOMAIN,' + host + ',DIRECT';
  config.rules = [rule].concat((config.rules || []).filter(r => r !== rule));
  const dns = config.dns || (config.dns = {});
  const policy = dns['nameserver-policy'] || {};
  policy[host] = ['system'];
  dns['nameserver-policy'] = policy;
  const mode = dns['fake-ip-filter-mode'] || 'blacklist';
  const list = dns['fake-ip-filter'] || [];
  if (mode === 'blacklist' && !list.includes(host)) list.unshift(host);
  if (mode === 'rule') {
    const real = 'DOMAIN,' + host + ',real-ip';
    if (!list.includes(real)) list.unshift(real);
  }
  dns['fake-ip-filter'] = list;
  return config;
}