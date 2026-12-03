package com.example.export;

import java.io.IOException;

/**
 * 업로드된 xlsx가 보안 검증을 통과하지 못했을 때 발생합니다.
 * 메시지는 사용자에게 그대로 보여 줘도 되는 내용으로만 구성됩니다.
 */
public class XlsxSecurityException extends IOException {

    private static final long serialVersionUID = 1L;

    public XlsxSecurityException(String message) {
        super(message);
    }

    public XlsxSecurityException(String message, Throwable cause) {
        super(message, cause);
    }
}
