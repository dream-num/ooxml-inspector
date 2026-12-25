export const THREADED_COMMENTS_NS =
    'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';

/** Excel Online 会在人员目录和线程批注中写出小写十六进制字母。 */
export const THREADED_COMMENT_GUID =
    /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/i;
