"""
Custom template filters cho reports.

Cac filter format so lieu tai chinh theo chuan quoc te (US format):
- Phay (,) phan hang nghin
- Cham (.) phan thap phan
- Dau tru (-) dung truoc so am

Cach dung trong template:
    {% load report_filters %}
    {{ value|money:2 }}                        -> 4,597,911.10
    {{ value|money:0 }}                        -> 4,597,911
    {{ value|money_abs:5 }}                    -> 26.26900  (luon positive, cho ty gia)
    {{ value|money_by_curr:'VND' }}            -> 79,563,455 (0 decimal cho VND/JPY)
    {{ value|money_by_curr:'USD' }}            -> 1,147,931.11 (2 decimal cho USD)
"""
from decimal import Decimal, InvalidOperation
from django import template

register = template.Library()


# =============================================================================
# CURRENCY DECIMALS MAP
# =============================================================================
# Chi support 3 currency: USD (2 decimals), VND/JPY (0 decimals)
# Default 2 decimals cho cac currency khac

CURRENCY_DECIMALS = {
    'USD': 2,
    'VND': 0,
    'JPY': 0,
}
DEFAULT_CURRENCY_DECIMALS = 2


def get_currency_decimals(waers: str) -> int:
    """Tra ve so decimal places theo currency code."""
    waers = (waers or '').upper().strip()
    return CURRENCY_DECIMALS.get(waers, DEFAULT_CURRENCY_DECIMALS)


# =============================================================================
# FILTERS
# =============================================================================

@register.filter(name='money')
def money(value, decimals=2):
    """
    Format so tien voi dau tru dung truoc: 4,597,911.10 hoac -4,597,911.10
    
    Args:
        value: So can format (Decimal/float/int/str)
        decimals: So chu so thap phan (default 2)
    
    Returns:
        - '4,597,911.10' cho so duong
        - '-4,597,911.10' cho so am (leading minus, kieu thong thuong)
        - '' cho 0/None/invalid
    
    Examples:
        {{ 4597911.10|money:2 }}    -> 4,597,911.10
        {{ -4597911.10|money:2 }}   -> -4,597,911.10
        {{ 0|money:2 }}             -> '' (rong)
    """
    if value is None or value == '':
        return ''
    
    try:
        if isinstance(value, str):
            value = Decimal(value)
        elif not isinstance(value, Decimal):
            value = Decimal(str(value))
        
        if value == 0:
            return ''
        
        decimals = int(decimals)
        
        # Dau tru dung truoc (kieu thong thuong)
        return f'{value:,.{decimals}f}'
    
    except (InvalidOperation, ValueError, TypeError):
        return str(value)


@register.filter(name='money_force')
def money_force(value, decimals=2):
    """
    Nhu `money` nhung van hien thi 0 (khong return rong).
    Dung cho total row.
    """
    if value is None or value == '':
        return '0.00' if int(decimals) > 0 else '0'
    
    try:
        if isinstance(value, str):
            value = Decimal(value)
        elif not isinstance(value, Decimal):
            value = Decimal(str(value))
        
        decimals = int(decimals)
        
        # Dau tru dung truoc (kieu thong thuong)
        return f'{value:,.{decimals}f}'
    
    except (InvalidOperation, ValueError, TypeError):
        return str(value)


@register.filter(name='money_abs')
def money_abs(value, decimals=2):
    """
    Format so tien LUON positive (absolute value).
    
    Use case: ty gia hoi doai (KURSF) trong SAP co the negative
    (indirect quotation) nhung khi HIEN THI thi luon show absolute.
    
    Args:
        value: So can format
        decimals: So chu so thap phan
    
    Returns:
        - '26.26900' (luon positive)
        - '' cho 0/None/invalid
    
    Examples:
        {{ -26.26900|money_abs:5 }}  -> 26.26900
        {{ 26.26900|money_abs:5 }}   -> 26.26900
        {{ 0|money_abs:5 }}          -> '' (rong)
    """
    if value is None or value == '':
        return ''
    
    try:
        if isinstance(value, str):
            value = Decimal(value)
        elif not isinstance(value, Decimal):
            value = Decimal(str(value))
        
        if value == 0:
            return ''
        
        # ABS - luon positive
        value = abs(value)
        
        decimals = int(decimals)
        return f'{value:,.{decimals}f}'
    
    except (InvalidOperation, ValueError, TypeError):
        return str(value)


@register.filter(name='money_by_curr')
def money_by_curr(value, currency):
    """
    Format so tien theo currency code (auto-detect decimals).
    
    Decimals mapping:
        - USD: 2 decimals
        - VND, JPY: 0 decimals
        - Default (currency khac): 2 decimals
    
    Args:
        value: So can format
        currency: Currency code (vd 'VND', 'USD', 'JPY')
    
    Returns:
        - '79,563,455' cho VND/JPY (0 decimal)
        - '1,147,931.11' cho USD (2 decimal)
        - '' cho 0/None/invalid
    
    Examples:
        {{ 79563455|money_by_curr:'VND' }}   -> 79,563,455
        {{ 1147931.11|money_by_curr:'USD' }} -> 1,147,931.11
        {{ value|money_by_curr:doc.header.waers }}  -> auto theo currency cua doc
    """
    decimals = get_currency_decimals(currency)
    return money(value, decimals)


@register.filter(name='money_by_curr_force')
def money_by_curr_force(value, currency):
    """
    Nhu `money_by_curr` nhung van hien thi 0 (khong return rong).
    Dung cho total row.
    
    Examples:
        {{ 0|money_by_curr_force:'VND' }}    -> 0
        {{ 0|money_by_curr_force:'USD' }}    -> 0.00
    """
    decimals = get_currency_decimals(currency)
    return money_force(value, decimals)
