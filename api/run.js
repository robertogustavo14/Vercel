// api/run.js
const axios = require('axios');
const XLSX = require('xlsx');

// O cookie vem das variáveis de ambiente do provedor (não do browser!)
const COOKIE =
  process.env.COOKIE_HEADER ||
  process.env.COOKIE ||
  (process.env.JSESSIONID ? `JSESSIONID=${process.env.JSESSIONID}` : '');

async function getEcrIdByExternalId(extId) {
  const url = 'https://controlcenter.staradm.com/bo/ecr/getAdvECRData';
  const referer = 'https://controlcenter.staradm.com/ecr/advanceSearch.html';

  const body = {
    likeSearch: true,
    firstPartOfEmailId: "",
    ecrId: "",
    partnerExternalId: "",
    screenName: "",
    lastName: "",
    extId: String(extId),
    partners: [],
    labels: [],
    phone: "",
    mobile: "",
    firstName: "",
    affiliateId: "",
    nationalId: "",
    postalCode: "",
    ip: "",
    limit: 500,
    offset: 0
  };

  const res = await axios.post(url, body, {
    headers: {
      'Cookie': COOKIE,
      'Accept': 'application/json; charset=utf-8',
      'Content-Type': 'application/json; charset=UTF-8',
      'Referer': referer,
      'X-Requested-With': 'XMLHttpRequest',
      'Origin': 'https://controlcenter.staradm.com',
    },
    validateStatus: () => true,
  });

  const arr =
    (Array.isArray(res.data) ? res.data : null) ||
    res.data?.data ||
    res.data?.results ||
    res.data?.list ||
    [];

  const item = arr.find(it =>
    String(it?.ecrExternalID || it?.extId || it?.partnerExternalId) === String(extId)
  ) || arr[0];

  const ecrId = item?.ecrID || item?.ecrId || res.data?.ecrID || res.data?.ecrId || null;
  const nationalIdFromSearch =
    item?.nationalId || item?.profileInfo?.nationalId || null;

  return { ecrId, nationalIdFromSearch };
}

async function getEcrData(ecrId) {
  const url = 'https://controlcenter.staradm.com/bo/ecr/ecrSession';
  const referer = `https://controlcenter.staradm.com/ecrInfo.html?userEcrId=${encodeURIComponent(ecrId)}`;

  const res = await axios.post(url, String(ecrId), {
    headers: {
      'Cookie': COOKIE,
      'Content-Type': 'application/json; charset=UTF-8',
      'Referer': referer,
      'X-Requested-With': 'XMLHttpRequest',
      'Origin': 'https://controlcenter.staradm.com',
    },
    validateStatus: () => true,
  });

  const d = res.data && res.data.ecrData;
  if (!d) {
    return {
      ecrID: String(ecrId),
      ecrExternalID: '',
      partnerID: '',
      affiliationID: '',
      emailID: '',
      screenName: '',
      balance: '',
      lifeTimeDeposit: '',
      lifeTimeCashOut: '',
      rgClosed: '',
      ecrCategory: '',
      nationalId: '',
      errorMsg: res.data?.errorMsg || 'sem ecrData',
    };
  }

  return {
    ecrID: d.ecrID,
    ecrExternalID: d.ecrExternalID,
    partnerID: d.partnerID,
    affiliationID: d.affiliationID,
    emailID: d.emailID,
    screenName: d.screenName,
    balance: d.balance,
    lifeTimeDeposit: d.lifeTimeDeposit,
    lifeTimeCashOut: d.lifeTimeCashOut,
    rgClosed: d.rgClosed,
    ecrCategory: d.ecrCategory,
    nationalId: d.profileInfo?.nationalId || d.nationalId || '',
    errorMsg: '',
  };
}

// Handler HTTP (Vercel/Netlify estilo)
module.exports = async (req, res) => {
  try {
    // Permite POST/GET simples
    if (req.method === 'OPTIONS') {
      res.status(204).end();
      return;
    }

    // CORS (libera sua página estática chamar este endpoint de onde estiver)
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET,POST,OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

    // Pega lista de External IDs
    // - via body JSON: { extIds: ['123', '456'] }
    // - ou via query:  /api/run?extIds=123,456
    let extIds = [];
    if (req.method === 'POST' && req.headers['content-type']?.includes('application/json')) {
      const chunks = [];
      for await (const c of req) chunks.push(c);
      const body = JSON.parse(Buffer.concat(chunks).toString() || '{}');
      extIds = Array.isArray(body.extIds) && body.extIds.length ? body.extIds : [];
    } else if (req.method === 'GET' && req.query.extIds) {
      extIds = String(req.query.extIds).split(',').map(s => s.trim()).filter(Boolean);
    }

    if (!extIds.length) {
      // default só pra teste rápido
      extIds = ['876221758116864'];
    }

    const rows = [];
    for (const ext of extIds) {
      try {
        const { ecrId, nationalIdFromSearch } = await getEcrIdByExternalId(ext);

        if (!ecrId) {
          rows.push({
            extID: String(ext),
            ecrID: '',
            ecrExternalID: '',
            partnerID: '',
            affiliationID: '',
            emailID: '',
            screenName: '',
            balance: '',
            lifeTimeDeposit: '',
            lifeTimeCashOut: '',
            rgClosed: '',
            ecrCategory: '',
            nationalId: nationalIdFromSearch || '',
            errorMsg: 'não encontrado pelo getAdvECRData',
          });
          continue;
        }

        const row = await getEcrData(ecrId);
        if (!row.nationalId && nationalIdFromSearch) {
          row.nationalId = nationalIdFromSearch;
        }

        rows.push({ extID: String(ext), ...row });
      } catch (err) {
        rows.push({
          extID: String(ext),
          ecrID: '',
          ecrExternalID: '',
          partnerID: '',
          affiliationID: '',
          emailID: '',
          screenName: '',
          balance: '',
          lifeTimeDeposit: '',
          lifeTimeCashOut: '',
          rgClosed: '',
          ecrCategory: '',
          nationalId: '',
          errorMsg: err?.response?.status ? `HTTP ${err.response.status}` : err.message,
        });
      }
    }

    // Quer voltar como XLSX? basta trocar para enviar arquivo:
    if (req.query.format === 'xlsx') {
      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.json_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, 'ECR');
      const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
      res.setHeader('Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.setHeader('Content-Disposition', 'attachment; filename="ecr_por_external_id.xlsx"');
      res.status(200).send(buf);
      return;
    }

    // Padrão: JSON
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.status(200).json({ ok: true, rows });
  } catch (e) {
    res.status(500).json({ ok: false, error: e.message });
  }
};
