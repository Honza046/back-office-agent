import { Resend } from 'resend';
import { NextResponse } from 'next/server';

const resend = new Resend(process.env.RESEND_API_KEY);

export async function POST(req: Request) {
  try {
    const { to, subject, text } = await req.json();

    const data = await resend.emails.send({
      from: 'BO Agent <onboarding@resend.dev>', // Pro testování používáme výchozí doménu Resendu
      to: [to],
      subject: subject,
      text: text,
    });

    return NextResponse.json({ success: true, data });
  } catch (error: any) {
    return NextResponse.json({ success: false, error: error.message }, { status: 500 });
  }
}