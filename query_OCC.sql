SELECT
    A.*,
    B.CUSTOMER_ID CUSTOMER_ID_BASE,
    B.CO_ID,
    B.CH_SEQNO,
    B.CH_STATUS,
    B.CH_REASON,
    B.RS_DESC,
    B.CH_VALIDFROM,
    CASE
        WHEN B.CH_STATUS IS NOT NULL THEN 'I' || ',' || A.CUSTOMER_ID || ',' || '' || ',' || REPLACE(TO_CHAR(A.IMPORTE * -1, '999999990.90', 'NLS_NUMERIC_CHARACTERS='',.'), ' ', '') || ',' || '51' || A.TELEFONO || ' ' || TO_CHAR(A.FECHA_CREACION_CASO, 'DD/MM/YYYY') || ' ' || A.NUMERO_INTERACCION || ',' || '' || ',' || 1 || ',' || TO_CHAR(A.FECHA_CREACION_CASO, 'YYYYMMDD') || ',' || B.CO_ID || ',' || 31
    END TRAMA
FROM
    USRVALCBIO.TBL_BASE_RECLAMOS_CALIDAD A
    LEFT JOIN (
        SELECT
            CA.CUSTOMER_ID,
            CA.CO_ID,
            USRVALCBIO.TFUN001_GET_DNNUM_FROM_COID(CA.CO_ID, TRUNC(SYSDATE)) LINEA,
            CO.CH_SEQNO,
            CO.CH_STATUS,
            CO.CH_REASON,
            RA.RS_DESC,
            CO.CH_VALIDFROM
        FROM
            CONTRACT_ALL @dbl_bscsp2db CA,
            USRVALCBIO.CURR_CO_STATUS CO,
            ODSCLARO.REASONSTATUS_ALL RA
        WHERE 1=1
            AND CA.CO_ID = CO.CO_ID
            AND CO.CH_REASON = RA.RS_ID
            AND CA.CUSTOMER_ID IN (SELECT T.CUSTOMER_ID FROM USRVALCBIO.TBL_BASE_RECLAMOS_CALIDAD T)
            AND CO.CH_STATUS IN ('a', 's')
    ) B ON A.CUSTOMER_ID = B.CUSTOMER_ID
    AND A.TELEFONO = B.LINEA
ORDER BY
    2