# Security Policy

## Supported Versions

We release patches for security vulnerabilities in the following versions:

| Version | Supported          |
| ------- | ------------------ |
| 1.0.x   | :white_check_mark: |
| < 1.0   | :x:                |

## Reporting a Vulnerability

We take the security of the Alternative Investment Fund Accounting System seriously. If you discover a security vulnerability, please report it responsibly.

### How to Report

**Please DO NOT create a public GitHub issue for security vulnerabilities.**

Instead, report security issues by:

1. **Email:** Send details to [your-email@example.com]
2. **GitHub Security:** Use GitHub's private vulnerability reporting feature
   - Go to repository → Security tab → Report a vulnerability

### What to Include

Please include the following information:
- Description of the vulnerability
- Steps to reproduce
- Potential impact
- Suggested fix (if you have one)
- Your contact information

### What to Expect

- **Acknowledgment:** We'll acknowledge receipt within 48 hours
- **Assessment:** We'll assess the vulnerability and determine severity
- **Timeline:** We'll provide an estimated timeline for a fix
- **Updates:** We'll keep you informed of our progress
- **Credit:** We'll credit you in the security advisory (if you wish)

## Security Considerations

### Data Security

This system handles sensitive financial data. Users should:

1. **Password Protection**
   - Always password-protect workbooks in production
   - Use strong passwords (12+ characters)
   - Don't share passwords via email

2. **Access Control**
   - Limit access to authorized personnel only
   - Implement role-based access controls
   - Regular access reviews

3. **Backups**
   - Maintain regular backups
   - Store backups securely
   - Test restoration procedures
   - Keep backups off-site

4. **Audit Trail**
   - Enable file versioning
   - Log all changes
   - Track who made changes and when
   - Maintain change documentation

### VBA Macro Security

The system includes VBA macros that:
- Do NOT connect to external systems
- Do NOT send data outside the workbook
- Do NOT modify system files
- Only manipulate data within the workbook

**Macro Security Best Practices:**
- Review macro code before enabling
- Only run macros from trusted sources
- Keep macros signed with digital certificate
- Use macro security settings:
  - Development: "Disable all macros with notification"
  - Production: "Disable all except digitally signed macros"

### Formula Integrity

To prevent formula tampering:
- Lock cells containing formulas
- Protect sheets with passwords
- Use data validation on input cells
- Regular formula audits
- Compare to prior periods

### File Distribution

When sharing files:
- Remove sensitive data before sharing templates
- Use secure file transfer methods
- Encrypt files if emailing
- Consider using secure portals
- Watermark documents if needed

## Known Security Limitations

### Excel-Specific Risks

1. **Macro Viruses:** Excel VBA can contain malware
   - **Mitigation:** Only open files from trusted sources
   
2. **Password Protection:** Excel passwords can be cracked
   - **Mitigation:** Use OS-level encryption for sensitive files
   
3. **Formula Injection:** Malicious formulas can execute commands
   - **Mitigation:** Validate all inputs, especially from external sources

4. **DDE Attacks:** Dynamic Data Exchange can be exploited
   - **Mitigation:** Disable DDE in Excel settings

### Recommended Additional Security

For production use, consider:
- Storing data in secure database
- Implementing application-level encryption
- Using version control systems
- Deploying on secured file servers
- Implementing multi-factor authentication
- Regular security audits

## Compliance Considerations

### Data Privacy

This system may contain:
- Personal Identifiable Information (PII)
- Financial account information
- Investment details

Users must comply with:
- GDPR (if applicable)
- CCPA (if applicable)
- SOX requirements
- SEC regulations
- Internal privacy policies

### Record Retention

Maintain appropriate records per:
- SEC record-keeping requirements
- IRS tax documentation rules
- Audit requirements
- Partnership agreement terms

## Security Updates

We will:
- Publish security advisories for confirmed vulnerabilities
- Release patches promptly
- Notify users via GitHub releases
- Update this policy as needed

## Responsible Disclosure

We ask security researchers to:
- Give us reasonable time to fix issues before public disclosure
- Not exploit the vulnerability beyond what's needed to demonstrate it
- Not access or modify data belonging to others
- Not perform attacks that could harm service availability

We commit to:
- Respond promptly to vulnerability reports
- Keep reporters informed of our progress
- Recognize researchers who report responsibly
- Not pursue legal action against researchers who follow these guidelines

## Security Checklist for Users

Before deploying in production:

### Pre-Deployment
- [ ] Review all VBA macro code
- [ ] Test with non-production data
- [ ] Validate all formulas
- [ ] Set up access controls
- [ ] Configure backup procedures
- [ ] Document security policies

### Ongoing Security
- [ ] Regular backups (daily/weekly)
- [ ] Monthly security reviews
- [ ] Quarterly access audits
- [ ] Annual penetration testing
- [ ] Keep Excel updated with latest patches
- [ ] Monitor for suspicious activity

### Incident Response
- [ ] Define incident response plan
- [ ] Identify security team contacts
- [ ] Establish escalation procedures
- [ ] Document breach notification process
- [ ] Regular incident response drills

## Additional Resources

- [Microsoft Excel Security Best Practices](https://support.microsoft.com/en-us/office/excel-security)
- [NIST Cybersecurity Framework](https://www.nist.gov/cyberframework)
- [SEC Cybersecurity Guidelines](https://www.sec.gov/spotlight/cybersecurity)

## Questions?

For security-related questions:
- Review this policy
- Check our [documentation](docs/)
- Contact us privately (don't create public issues)

---

**Last Updated:** November 2, 2025  
**Version:** 1.0

Thank you for helping keep this project and its users secure!
